using System;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using ComprehensiveFind.Word;
using Office = Microsoft.Office.Core;
using WordInterop = Microsoft.Office.Interop.Word;

namespace ComprehensiveFind.WordSmoke
{
    internal static class Program
    {
        private const string SharedTerm = "COMPREHENSIVE_SHARED_7F3A";

        [STAThread]
        private static int Main()
        {
            WordInterop.Application word = null;
            WordInterop.Document document = null;
            var root = Path.GetFullPath(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, @"..\..\..\.."));
            var fixture = Path.Combine(root, @"artifacts\Word-Hidden-Text-Search-Demo.docx");
            var copy = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "ComprehensiveFind-Smoke.docx");
            try
            {
                Assert(File.Exists(fixture), "Search fixture missing.");
                File.Copy(fixture, copy, true);
                word = new WordInterop.Application { Visible = false, DisplayAlerts = WordInterop.WdAlertLevel.wdAlertsNone };
                document = word.Documents.Open(copy, ReadOnly: false);

                document.Range(0, 0).InsertBefore(SharedTerm + " in body.\r");
                document.InlineShapes[1].AlternativeText += " " + SharedTerm + " in alternative text.";

                var textBox = document.Shapes.AddTextbox(
                    Office.MsoTextOrientation.msoTextOrientationHorizontal,
                    72, 72, 180, 40,
                    document.Range(20, 20));
                textBox.TextFrame.TextRange.Text = "TEXTBOX_MEANINGFUL_7F3A";
                textBox.AlternativeText = "FLOATING_ALT_MEANINGFUL_7F3A";

                var footnoteAnchor = document.Range(document.Content.End - 1, document.Content.End - 1);
                document.Footnotes.Add(footnoteAnchor, Text: "FOOTNOTE_MEANINGFUL_7F3A");
                document.Sections[1].Footers[WordInterop.WdHeaderFooterIndex.wdHeaderFooterPrimary].Range.Text =
                    "FOOTER_FURNITURE_7F3A";

                var search = new ComprehensiveSearchService(word);
                var all = search.FindAll(SharedTerm);
                Assert(all.Count == 2, "Unified live result count is wrong.");
                Assert(!string.IsNullOrWhiteSpace(all[0].Preview), "Body result preview is empty.");
                Assert(all[1].Preview.IndexOf(SharedTerm, StringComparison.Ordinal) >= 0, "Alternative Text preview does not contain the query.");
                var first = search.FindNext(SharedTerm);
                Assert(word.Selection.Text.IndexOf(SharedTerm, StringComparison.Ordinal) >= 0, "Body result was not first. Selected: " + word.Selection.Text);
                Assert(first.Contains("1 of 2"), "Unified result count is wrong.");
                var second = search.FindNext(SharedTerm);
                Assert(word.Selection.InlineShapes.Count == 1, "Alternative Text result did not select its object.");
                Assert(second.Contains("2 of 2"), "Alternative Text result order is wrong.");
                Assert(search.FindNext(SharedTerm).IndexOf("wrapped", StringComparison.OrdinalIgnoreCase) >= 0, "Search did not wrap.");
                var previous = search.FindPrevious(SharedTerm);
                Assert(word.Selection.InlineShapes.Count == 1, "Previous did not select the preceding Alternative Text result.");
                Assert(previous.IndexOf("wrapped", StringComparison.OrdinalIgnoreCase) >= 0, "Previous did not report reverse wrap.");

                search.FindNext("Gaussian integral");
                Assert(word.Selection.InlineShapes.Count == 1, "Alternative-Text-only term was not found.");

                search.FindNext("TEXTBOX_MEANINGFUL_7F3A");
                Assert(word.Selection.Text.Contains("TEXTBOX_MEANINGFUL_7F3A"), "Meaningful text-box text was not found.");

                var normalResults = search.FindAll("normal");
                Assert(normalResults.Count > 1, "The fixture no longer exercises repeated normal-text matches.");
                var previousNormalPosition = -1;
                foreach (var normalResult in normalResults)
                {
                    search.Select(normalResult);
                    if (normalResult.IsVisualObject)
                    {
                        Assert(word.Selection.InlineShapes.Count > 0 || word.Selection.ShapeRange.Count > 0,
                            "An Alternative Text result did not leave its visual object selected.");
                    }
                    else
                    {
                        Assert(string.Equals(word.Selection.Text, "normal", StringComparison.OrdinalIgnoreCase),
                            "A deferred result selected adjacent text instead of the exact query: " + word.Selection.Text);
                        if (word.Selection.Range.StoryType == WordInterop.WdStoryType.wdMainTextStory)
                        {
                            Assert(word.Selection.Start > previousNormalPosition,
                                "Repeated main-text results did not follow their actual document positions.");
                            previousNormalPosition = word.Selection.Start;
                        }
                    }
                }

                search.FindNext("FLOATING_ALT_MEANINGFUL_7F3A");
                Assert(word.Selection.ShapeRange.Count == 1,
                    "A floating-shape Alternative Text result did not leave its object selected.");

                var footnoteResult = search.FindNext("FOOTNOTE_MEANINGFUL_7F3A");
                Assert(footnoteResult.Contains("1 of 1"), "Footnote search returned an unexpected result count.");
                Assert(word.Selection.Range.StoryType == WordInterop.WdStoryType.wdFootnotesStory, "Footnote content was not found.");

                var footer = search.FindNext("FOOTER_FURNITURE_7F3A");
                Assert(footer.StartsWith("No match", StringComparison.Ordinal), "Repeated footer furniture entered the result space.");

                document.Range(document.Content.End - 1, document.Content.End - 1).InsertBefore(new string('q', 5000));
                var stressTimer = Stopwatch.StartNew();
                var bounded = search.FindAll("q");
                stressTimer.Stop();
                Assert(bounded.Count == 100, "Live search did not enforce its initial result bound.");

                Console.WriteLine("Comprehensive Find smoke test passed.");
                Console.WriteLine("Body, text boxes, footnotes, and Alternative Text are included; footers are excluded.");
                Console.WriteLine("Bounded 5,000-hit search: " + stressTimer.ElapsedMilliseconds + " ms.");
                return 0;
            }
            catch (Exception exception)
            {
                Console.Error.WriteLine(exception);
                return 1;
            }
            finally
            {
                if (document != null) { document.Close(WordInterop.WdSaveOptions.wdDoNotSaveChanges); Release(document); }
                if (word != null) { word.Quit(WordInterop.WdSaveOptions.wdDoNotSaveChanges); Release(word); }
                try { if (File.Exists(copy)) File.Delete(copy); } catch (IOException) { }
            }
        }

        private static void Assert(bool condition, string message)
        {
            if (!condition) throw new InvalidOperationException(message);
        }

        private static void Release(object value)
        {
            if (value != null && Marshal.IsComObject(value)) Marshal.FinalReleaseComObject(value);
        }
    }
}
