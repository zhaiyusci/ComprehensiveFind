using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using WordInterop = Microsoft.Office.Interop.Word;

namespace ComprehensiveFind.Word
{
    internal sealed class ComprehensiveSearchService
    {
        private readonly WordInterop.Application application;
        private string lastQuery;
        private int lastResultIndex = -1;

        public ComprehensiveSearchService(WordInterop.Application application)
        {
            this.application = application ?? throw new ArgumentNullException(nameof(application));
        }

        internal string FindNext(string query)
        {
            return Navigate(query, 1);
        }

        internal string FindPrevious(string query)
        {
            return Navigate(query, -1);
        }

        internal IReadOnlyList<SearchResult> FindAll(string query, int maximumResults = 100)
        {
            EnsureDocumentAvailable();
            query = (query ?? string.Empty).Trim();
            if (query.Length == 0)
            {
                return Array.Empty<SearchResult>();
            }

            maximumResults = Math.Max(1, Math.Min(maximumResults, 500));
            var matches = CollectMatches(application.ActiveDocument, query, maximumResults);
            matches.Sort((left, right) => left.Order.CompareTo(right.Order));
            if (matches.Count > maximumResults)
            {
                matches.RemoveRange(maximumResults, matches.Count - maximumResults);
            }
            return matches;
        }

        internal void Select(SearchResult result)
        {
            if (result == null) throw new ArgumentNullException(nameof(result));
            result.Select(application);
        }

        private string Navigate(string query, int direction)
        {
            EnsureDocumentAvailable();
            query = (query ?? string.Empty).Trim();
            if (query.Length == 0)
            {
                return "Enter a search term.";
            }

            var matches = new List<SearchResult>(FindAll(query));
            if (matches.Count == 0)
            {
                lastQuery = query;
                lastResultIndex = -1;
                return "No match for \"" + query + "\".";
            }

            var sameQuery = string.Equals(lastQuery, query, StringComparison.CurrentCultureIgnoreCase);
            var wrapped = false;
            if (!sameQuery || lastResultIndex < 0 || lastResultIndex >= matches.Count)
            {
                lastResultIndex = direction > 0 ? 0 : matches.Count - 1;
            }
            else
            {
                lastResultIndex += direction;
                if (lastResultIndex >= matches.Count)
                {
                    lastResultIndex = 0;
                    wrapped = true;
                }
                else if (lastResultIndex < 0)
                {
                    lastResultIndex = matches.Count - 1;
                    wrapped = true;
                }
            }

            lastQuery = query;
            matches[lastResultIndex].Select(application);
            return "Selected match " + (lastResultIndex + 1) + " of " + matches.Count +
                   (wrapped ? " (wrapped to the beginning)." : ".");
        }

        private static List<SearchResult> CollectMatches(WordInterop.Document document, string query, int maximumResults)
        {
            var matches = new List<SearchResult>();
            var sequence = 0;

            CollectLiteralRangeMatches(document.Content.Duplicate, query, null, 0, matches, ref sequence, maximumResults);
            CollectTextBoxes(document, query, matches, ref sequence, matches.Count + maximumResults);
            CollectInlineAlternativeText(document, query, matches, ref sequence, matches.Count + maximumResults);
            CollectFloatingAlternativeText(document, query, matches, ref sequence, matches.Count + maximumResults);
            CollectFootnotes(document, query, matches, ref sequence, matches.Count + maximumResults);
            CollectEndnotes(document, query, matches, ref sequence, matches.Count + maximumResults);

            return matches;
        }

        private static void CollectRangeMatches(
            WordInterop.Range source,
            string query,
            int? anchorPosition,
            int categoryOffset,
            ICollection<SearchResult> matches,
            ref int sequence,
            int resultLimit)
        {
            var searchEnd = source.End;
            var searchRange = source.Duplicate;
            while (searchRange.Start < searchRange.End && matches.Count < resultLimit)
            {
                var find = searchRange.Find;
                find.ClearFormatting();
                find.Text = query;
                find.Forward = true;
                find.Wrap = WordInterop.WdFindWrap.wdFindStop;
                find.Format = false;
                find.MatchCase = false;
                find.MatchWholeWord = false;
                find.MatchWildcards = false;
                find.MatchPrefix = false;
                find.MatchSuffix = false;
                find.MatchSoundsLike = false;
                find.MatchAllWordForms = false;
                if (!find.Execute())
                {
                    break;
                }

                var match = searchRange.Duplicate;
                var position = anchorPosition ?? match.Start;
                matches.Add(SearchResult.ForText(
                    CreateOrder(position, categoryOffset, sequence++),
                    match,
                    CreateRangePreview(source, match)));
                var nextStart = Math.Max(match.End, match.Start + 1);
                searchRange.SetRange(nextStart, searchEnd);
            }
        }

        private static void CollectTextBoxes(
            WordInterop.Document document,
            string query,
            ICollection<SearchResult> matches,
            ref int sequence,
            int resultLimit)
        {
            foreach (WordInterop.Shape shape in document.Shapes)
            {
                if (matches.Count >= resultLimit) break;
                if (shape.Anchor.StoryType != WordInterop.WdStoryType.wdMainTextStory ||
                    shape.TextFrame == null || shape.TextFrame.HasText == 0)
                {
                    continue;
                }

                CollectLiteralRangeMatches(shape.TextFrame.TextRange.Duplicate, query, shape.Anchor.Start, 100, matches, ref sequence, resultLimit);
            }
        }

        private static void CollectInlineAlternativeText(
            WordInterop.Document document,
            string query,
            ICollection<SearchResult> matches,
            ref int sequence,
            int resultLimit)
        {
            foreach (WordInterop.InlineShape shape in document.InlineShapes)
            {
                if (matches.Count >= resultLimit) break;
                if (shape.Range.StoryType == WordInterop.WdStoryType.wdMainTextStory && Contains(shape.AlternativeText, query))
                {
                    matches.Add(SearchResult.ForInlineShape(
                        CreateOrder(shape.Range.Start, 200, sequence++),
                        shape,
                        CreateStringPreview(shape.AlternativeText, query)));
                }
            }
        }

        private static void CollectFloatingAlternativeText(
            WordInterop.Document document,
            string query,
            ICollection<SearchResult> matches,
            ref int sequence,
            int resultLimit)
        {
            foreach (WordInterop.Shape shape in document.Shapes)
            {
                if (matches.Count >= resultLimit) break;
                if (shape.Anchor.StoryType == WordInterop.WdStoryType.wdMainTextStory && Contains(shape.AlternativeText, query))
                {
                    matches.Add(SearchResult.ForShape(
                        CreateOrder(shape.Anchor.Start, 300, sequence++),
                        shape,
                        CreateStringPreview(shape.AlternativeText, query)));
                }
            }
        }

        private static void CollectFootnotes(
            WordInterop.Document document,
            string query,
            ICollection<SearchResult> matches,
            ref int sequence,
            int resultLimit)
        {
            foreach (WordInterop.Footnote note in document.Footnotes)
            {
                if (matches.Count >= resultLimit) break;
                CollectLiteralRangeMatches(note.Range.Duplicate, query, note.Reference.Start, 500, matches, ref sequence, resultLimit);
            }
        }

        private static void CollectEndnotes(
            WordInterop.Document document,
            string query,
            ICollection<SearchResult> matches,
            ref int sequence,
            int resultLimit)
        {
            foreach (WordInterop.Endnote note in document.Endnotes)
            {
                if (matches.Count >= resultLimit) break;
                CollectLiteralRangeMatches(note.Range.Duplicate, query, note.Reference.Start, 600, matches, ref sequence, resultLimit);
            }
        }

        private static void CollectLiteralRangeMatches(
            WordInterop.Range source,
            string query,
            int? anchorPosition,
            int categoryOffset,
            ICollection<SearchResult> matches,
            ref int sequence,
            int resultLimit)
        {
            var text = source.Text ?? string.Empty;
            var searchStart = 0;
            while (searchStart <= text.Length - query.Length && matches.Count < resultLimit)
            {
                var index = text.IndexOf(query, searchStart, StringComparison.CurrentCultureIgnoreCase);
                if (index < 0)
                {
                    break;
                }

                matches.Add(SearchResult.ForDeferredText(
                    CreateOrder(anchorPosition ?? source.Start + index, categoryOffset, sequence++),
                    source,
                    index,
                    query,
                    CreateStringPreview(text, query, index)));
                searchStart = index + Math.Max(query.Length, 1);
            }
        }

        private static long CreateOrder(int position, int categoryOffset, int sequence)
        {
            return (long)position * 1000000L + categoryOffset * 1000L + sequence;
        }

        private static bool Contains(string value, string query)
        {
            return !string.IsNullOrEmpty(value) && value.IndexOf(query, StringComparison.CurrentCultureIgnoreCase) >= 0;
        }

        private static string CreateRangePreview(WordInterop.Range source, WordInterop.Range match)
        {
            var context = source.Duplicate;
            context.SetRange(Math.Max(source.Start, match.Start - 45), Math.Min(source.End, match.End + 70));
            return AddEllipses(
                NormalizePreview(context.Text),
                context.Start > source.Start,
                context.End < source.End);
        }

        private static string CreateStringPreview(string value, string query, int knownIndex = -1)
        {
            value = value ?? string.Empty;
            var index = knownIndex >= 0
                ? knownIndex
                : value.IndexOf(query, StringComparison.CurrentCultureIgnoreCase);
            if (index < 0) index = 0;
            var start = Math.Max(0, index - 45);
            var end = Math.Min(value.Length, index + query.Length + 70);
            return AddEllipses(NormalizePreview(value.Substring(start, end - start)), start > 0, end < value.Length);
        }

        private static string NormalizePreview(string value)
        {
            var normalized = Regex.Replace(value ?? string.Empty, @"[\s\u0000-\u001F]+", " ").Trim();
            return normalized.Length == 0 ? "(empty content)" : normalized;
        }

        private static string AddEllipses(string value, bool before, bool after)
        {
            return (before ? "…" : string.Empty) + value + (after ? "…" : string.Empty);
        }

        private void EnsureDocumentAvailable()
        {
            if (application.Documents.Count == 0 || application.ActiveDocument == null)
            {
                throw new InvalidOperationException("Open a Word document before searching.");
            }
        }

        internal sealed class SearchResult
        {
            private readonly WordInterop.Range range;
            private readonly WordInterop.InlineShape inlineShape;
            private readonly WordInterop.Shape shape;
            private readonly int textIndex;
            private readonly string textQuery;

            private SearchResult(long order, string preview, WordInterop.Range range, WordInterop.InlineShape inlineShape, WordInterop.Shape shape, int textIndex, string textQuery)
            {
                Order = order;
                Preview = preview;
                this.range = range;
                this.inlineShape = inlineShape;
                this.shape = shape;
                this.textIndex = textIndex;
                this.textQuery = textQuery;
            }

            public long Order { get; }
            public string Preview { get; }
            public bool IsVisualObject => inlineShape != null || shape != null;
            public static SearchResult ForText(long order, WordInterop.Range range, string preview) => new SearchResult(order, preview, range, null, null, -1, null);
            public static SearchResult ForDeferredText(long order, WordInterop.Range source, int index, string query, string preview) => new SearchResult(order, preview, source, null, null, index, query);
            public static SearchResult ForInlineShape(long order, WordInterop.InlineShape shape, string preview) => new SearchResult(order, preview, shape.Range.Duplicate, shape, null, -1, null);
            public static SearchResult ForShape(long order, WordInterop.Shape shape, string preview) => new SearchResult(order, preview, shape.Anchor.Duplicate, null, shape, -1, null);

            public override string ToString() => Preview;

            public void Select(WordInterop.Application application)
            {
                var targetRange = range;
                if (textIndex >= 0)
                {
                    targetRange = ResolveExactTextRange();
                }
                application.ActiveWindow.ScrollIntoView(targetRange, true);
                if (shape != null) shape.Select();
                else if (inlineShape != null) inlineShape.Range.Select();
                else targetRange.Select();
            }

            private WordInterop.Range ResolveExactTextRange()
            {
                var exact = range.Duplicate;
                exact.SetRange(
                    MapTextOffsetToWordPosition(range, textIndex),
                    MapTextOffsetToWordPosition(range, textIndex + textQuery.Length));
                return exact;
            }

            private static int MapTextOffsetToWordPosition(WordInterop.Range source, int textOffset)
            {
                textOffset = Math.Max(0, Math.Min(textOffset, (source.Text ?? string.Empty).Length));
                var low = source.Start;
                var high = source.End;
                var prefix = source.Duplicate;

                // Find the last Word position whose textual prefix is no longer than the
                // requested Range.Text offset. Choosing the upper edge of a zero-width
                // structural plateau places the caret after content-control/field markers.
                while (low < high)
                {
                    var middle = low + (high - low + 1) / 2;
                    prefix.SetRange(source.Start, middle);
                    var length = (prefix.Text ?? string.Empty).Length;
                    if (length <= textOffset) low = middle;
                    else high = middle - 1;
                }
                return low;
            }
        }
    }
}
