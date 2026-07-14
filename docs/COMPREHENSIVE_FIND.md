# Comprehensive Find

> Status: Working Word prototype.

## Purpose

Comprehensive Find treats meaningful document text and object alternative text as one semantic document. It is general accessibility infrastructure, not a LaTeX-specific search command.

The user supplies one query. Results from ordinary Word text and `AlternativeText` are merged by document position and exposed as one result list. The UI does not ask the user whether a result is text, an image, a chart, or a LaTeX block.

## Current Word Contract

The Word prototype currently searches:

- ordinary text in the main Word document story, including tables;
- visible text in text boxes anchored in the main document;
- `InlineShape.AlternativeText` for inline images and embedded visual objects;
- `Shape.AlternativeText` for floating shapes;
- footnote and endnote content.

Matching is case-insensitive substring matching. Results are ordered by their position in the main document story. Selecting a text result selects the matching range; selecting an alternative-text result selects its object. **Find next** wraps to the beginning after the last result.

## Interaction

Comprehensive Find uses a docked Word task pane rather than a modal dialog. Searching is a navigation activity and must not cover the document or block editing.

- The Ribbon command opens or focuses a right-side task pane for the active Word window.
- The query remains visible while the user reads and edits the document.
- Enter or **Search** runs the query and fills the ordered result list; typing itself never queries or modifies the Word document.
- The first 100 results are shown immediately. **More** expands the snapshot in controlled batches, up to 500 results, so Word's UI thread is not monopolized by thousands of COM ranges.
- Every occurrence of the query is highlighted inside its result preview without changing document formatting.
- Clicking a result selects its text or visual object and scrolls it into view.
- **Next** and **Previous** navigate one ordered result sequence.
- Enter selects the next result; Shift+Enter selects the previous result.
- Word's own task-pane close button hides the pane without discarding the document.
- Each Word window receives its own pane and query state.

Headers and footers are deliberately excluded because they are normally repeated page furniture rather than reading content. Comments are an editorial review layer and are also excluded from the default scope. This is a semantic policy, not a limitation defined by which Word stories happen to be accessible through the object model.

## LaTeX Block Convention

For a LaTeX content block, the rendered SVG is the visible object and the exact LaTeX source is its `AlternativeText`:

```text
InlineShape.AlternativeText = exact LaTeX source
```

The prototype does not generate ASCII Math or another lossy search surrogate. The LaTeX source is already the appropriate textual alternative for a TeX-authored block.

Recovery metadata such as schema version, renderer profile, preamble, scale, and persistent block identity remains separate from `AlternativeText`. It is stored in the object's recovery capsule and is not part of the accessibility search surface.

## Verification

`ComprehensiveFind.WordSmoke` constructs a Word document in which the same token occurs first in ordinary text and then in an image's `AlternativeText`. It verifies the unified order and wrap behavior, searches meaningful text-box and footnote content, and verifies that footer furniture remains outside the default result space.
