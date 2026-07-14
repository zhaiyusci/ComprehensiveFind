using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;

namespace ComprehensiveFind.Word
{
    internal sealed class SearchPaneControl : UserControl
    {
        private readonly ComprehensiveSearchService searchService;
        private readonly TextBox queryTextBox;
        private readonly Label statusLabel;
        private readonly ListBox resultsList;
        private readonly Button moreButton;
        private IReadOnlyList<ComprehensiveSearchService.SearchResult> results = Array.Empty<ComprehensiveSearchService.SearchResult>();
        private bool updatingResults;
        private int resultLimit = 100;
        private string searchedQuery = string.Empty;

        public SearchPaneControl(ComprehensiveSearchService searchService)
        {
            this.searchService = searchService ?? throw new ArgumentNullException(nameof(searchService));
            Dock = DockStyle.Fill;
            BackColor = SystemColors.Window;
            Font = SystemFonts.MessageBoxFont;

            var title = new Label
            {
                Text = "Find meaningful content",
                AutoSize = true,
                Font = new Font(Font, FontStyle.Bold),
                ForeColor = SystemColors.ControlText,
                Margin = new Padding(0, 0, 0, 4)
            };
            var explanation = new Label
            {
                Text = "Search document text and text attached to visual objects together.",
                AutoSize = true,
                MaximumSize = new Size(330, 0),
                ForeColor = SystemColors.GrayText,
                Margin = new Padding(0, 0, 0, 12)
            };

            queryTextBox = new TextBox
            {
                Dock = DockStyle.Fill,
                Font = new Font(Font.FontFamily, 10.5F),
                Margin = new Padding(0, 0, 0, 8),
                AccessibleName = "Search term"
            };
            queryTextBox.KeyDown += QueryTextBox_KeyDown;
            queryTextBox.TextChanged += QueryTextBox_TextChanged;

            var searchButton = new Button
            {
                Text = "Search",
                AutoSize = true,
                AccessibleDescription = "Search meaningful document content"
            };
            searchButton.Click += (_, __) => RefreshResults();

            var previousButton = new Button
            {
                Text = "Previous",
                AutoSize = true,
                AccessibleDescription = "Select the previous matching text or object"
            };
            previousButton.Click += (_, __) => NavigateResults(false);
            var nextButton = new Button
            {
                Text = "Next",
                AutoSize = true,
                AccessibleDescription = "Select the next matching text or object"
            };
            nextButton.Click += (_, __) => NavigateResults(true);
            moreButton = new Button
            {
                Text = "More",
                AutoSize = true,
                Enabled = false,
                AccessibleDescription = "Load more matching results"
            };
            moreButton.Click += (_, __) =>
            {
                resultLimit = Math.Min(resultLimit + 100, 500);
                RefreshResults();
            };

            var navigation = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = false,
                AutoSize = true,
                Margin = new Padding(0, 0, 0, 10)
            };
            navigation.Controls.Add(searchButton);
            navigation.Controls.Add(previousButton);
            navigation.Controls.Add(nextButton);
            navigation.Controls.Add(moreButton);

            statusLabel = new Label
            {
                Text = "Enter a word or source fragment.",
                AutoSize = true,
                MaximumSize = new Size(330, 0),
                ForeColor = SystemColors.GrayText,
                AccessibleName = "Search status"
            };

            resultsList = new ListBox
            {
                Dock = DockStyle.Fill,
                BorderStyle = BorderStyle.None,
                DrawMode = DrawMode.OwnerDrawFixed,
                ItemHeight = 44,
                IntegralHeight = false,
                HorizontalScrollbar = false,
                AccessibleName = "Search results",
                Margin = new Padding(0, 8, 0, 8)
            };
            resultsList.DrawItem += ResultsList_DrawItem;
            resultsList.SelectedIndexChanged += ResultsList_SelectedIndexChanged;

            var scope = new Label
            {
                Text = "Includes body text, tables, text boxes, object descriptions, footnotes, and endnotes. Headers and footers are excluded.",
                AutoSize = true,
                MaximumSize = new Size(330, 0),
                ForeColor = SystemColors.GrayText,
                Margin = new Padding(0, 18, 0, 0)
            };

            var layout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 7,
                Padding = new Padding(16)
            };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.Controls.Add(title, 0, 0);
            layout.Controls.Add(explanation, 0, 1);
            layout.Controls.Add(queryTextBox, 0, 2);
            layout.Controls.Add(navigation, 0, 3);
            layout.Controls.Add(statusLabel, 0, 4);
            layout.Controls.Add(resultsList, 0, 5);
            layout.Controls.Add(scope, 0, 6);
            Controls.Add(layout);
        }

        public void FocusSearch()
        {
            queryTextBox.Focus();
            queryTextBox.SelectAll();
        }

        private void QueryTextBox_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Enter)
            {
                return;
            }

            e.SuppressKeyPress = true;
            var queryChanged = !string.Equals(searchedQuery, queryTextBox.Text.Trim(), StringComparison.CurrentCulture);
            if (queryChanged) RefreshResults();
            else NavigateResults(!e.Shift);
        }

        private void QueryTextBox_TextChanged(object sender, EventArgs e)
        {
            resultLimit = 100;
            searchedQuery = string.Empty;
            ClearResults(string.IsNullOrWhiteSpace(queryTextBox.Text)
                ? "Enter a word or source fragment."
                : "Press Enter or Search.");
        }

        private void RefreshResults()
        {
            try
            {
                if (string.IsNullOrWhiteSpace(queryTextBox.Text))
                {
                    ClearResults("Enter a word or source fragment.");
                    return;
                }
                statusLabel.Text = "Searching…";
                results = searchService.FindAll(queryTextBox.Text, resultLimit);
                searchedQuery = queryTextBox.Text.Trim();
                updatingResults = true;
                resultsList.BeginUpdate();
                resultsList.Items.Clear();
                foreach (var result in results) resultsList.Items.Add(result);
                resultsList.EndUpdate();
                updatingResults = false;
                var mayHaveMore = results.Count == resultLimit && resultLimit < 500;
                moreButton.Enabled = mayHaveMore;
                statusLabel.Text = mayHaveMore
                    ? "First " + results.Count + " results — refine the query or load more."
                    : results.Count == 1 ? "1 result" : results.Count + " results";
            }
            catch (Exception exception)
            {
                ClearResults(exception.Message);
            }
        }

        private void ClearResults(string status)
        {
            updatingResults = true;
            results = Array.Empty<ComprehensiveSearchService.SearchResult>();
            resultsList.Items.Clear();
            moreButton.Enabled = false;
            updatingResults = false;
            statusLabel.Text = status;
        }

        private void NavigateResults(bool forward)
        {
            if (resultsList.Items.Count == 0)
            {
                RefreshResults();
                if (resultsList.Items.Count == 0) return;
            }

            var index = resultsList.SelectedIndex;
            if (index < 0) index = forward ? 0 : resultsList.Items.Count - 1;
            else index = (index + (forward ? 1 : -1) + resultsList.Items.Count) % resultsList.Items.Count;
            resultsList.SelectedIndex = index;
        }

        private void ResultsList_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (updatingResults || resultsList.SelectedIndex < 0) return;
            searchService.Select((ComprehensiveSearchService.SearchResult)resultsList.SelectedItem);
            statusLabel.Text = "Result " + (resultsList.SelectedIndex + 1) + " of " + resultsList.Items.Count;
        }

        private void ResultsList_DrawItem(object sender, DrawItemEventArgs e)
        {
            if (e.Index < 0 || e.Index >= resultsList.Items.Count) return;
            e.DrawBackground();
            var selected = (e.State & DrawItemState.Selected) != 0;
            var color = selected ? SystemColors.HighlightText : SystemColors.ControlText;
            var bounds = Rectangle.Inflate(e.Bounds, -8, -4);
            var preview = resultsList.Items[e.Index].ToString();
            var query = queryTextBox.Text.Trim();
            DrawPreview(e.Graphics, e.Font, preview, query, bounds, color, selected);
            e.DrawFocusRectangle();
        }

        private static void DrawPreview(
            Graphics graphics,
            Font font,
            string preview,
            string query,
            Rectangle bounds,
            Color textColor,
            bool selected)
        {
            var firstLength = FittingLineLength(graphics, font, preview, bounds.Width);
            var firstLine = preview.Substring(0, firstLength).TrimEnd();
            var secondStart = firstLength;
            while (secondStart < preview.Length && char.IsWhiteSpace(preview[secondStart])) secondStart++;

            var secondSource = secondStart < preview.Length ? preview.Substring(secondStart) : string.Empty;
            var secondLength = FittingLineLength(graphics, font, secondSource, bounds.Width);
            var secondLine = secondSource.Substring(0, secondLength).TrimEnd();
            if (secondLength < secondSource.Length)
            {
                secondLine = FitWithEllipsis(graphics, font, secondLine, bounds.Width);
            }

            var lineHeight = font.Height + 2;
            var totalHeight = string.IsNullOrEmpty(secondLine) ? lineHeight : lineHeight * 2;
            var top = bounds.Top + Math.Max(0, (bounds.Height - totalHeight) / 2);
            DrawHighlightedLine(graphics, font, firstLine, query, bounds.Left, top, bounds.Width, lineHeight, textColor, selected);
            if (!string.IsNullOrEmpty(secondLine))
            {
                DrawHighlightedLine(graphics, font, secondLine, query, bounds.Left, top + lineHeight, bounds.Width, lineHeight, textColor, selected);
            }
        }

        private static int FittingLineLength(Graphics graphics, Font font, string text, int width)
        {
            if (string.IsNullOrEmpty(text)) return 0;
            var low = 1;
            var high = text.Length;
            while (low < high)
            {
                var middle = (low + high + 1) / 2;
                if (MeasureWidth(graphics, font, text.Substring(0, middle)) <= width) low = middle;
                else high = middle - 1;
            }

            if (low < text.Length)
            {
                var breakAt = text.LastIndexOf(' ', low - 1, low);
                if (breakAt > low / 2) return breakAt + 1;
            }
            return low;
        }

        private static string FitWithEllipsis(Graphics graphics, Font font, string text, int width)
        {
            const string ellipsis = "…";
            while (text.Length > 0 && MeasureWidth(graphics, font, text + ellipsis) > width)
            {
                text = text.Substring(0, text.Length - 1).TrimEnd();
            }
            return text + ellipsis;
        }

        private static void DrawHighlightedLine(
            Graphics graphics,
            Font font,
            string line,
            string query,
            int left,
            int top,
            int maximumWidth,
            int lineHeight,
            Color textColor,
            bool selected)
        {
            var flags = TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine;
            var position = 0;
            var x = left;
            while (position < line.Length && x < left + maximumWidth)
            {
                var match = query.Length == 0
                    ? -1
                    : line.IndexOf(query, position, StringComparison.CurrentCultureIgnoreCase);
                var end = match < 0 ? line.Length : match;
                if (end > position)
                {
                    var ordinary = line.Substring(position, end - position);
                    TextRenderer.DrawText(graphics, ordinary, font, new Point(x, top), textColor, flags);
                    x += MeasureWidth(graphics, font, ordinary);
                }
                if (match < 0) break;

                var matched = line.Substring(match, query.Length);
                var matchWidth = MeasureWidth(graphics, font, matched);
                using (var brush = new SolidBrush(selected ? Color.FromArgb(190, 125, 42) : Color.FromArgb(255, 226, 112)))
                {
                    graphics.FillRectangle(brush, x, top, matchWidth, lineHeight);
                }
                TextRenderer.DrawText(graphics, matched, font, new Point(x, top), textColor, flags);
                x += matchWidth;
                position = match + query.Length;
            }
        }

        private static int MeasureWidth(Graphics graphics, Font font, string text)
        {
            if (string.IsNullOrEmpty(text)) return 0;
            return TextRenderer.MeasureText(graphics, text, font, Size.Empty,
                TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine).Width;
        }

    }
}
