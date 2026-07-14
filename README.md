# Comprehensive Find

Comprehensive Find is a Microsoft Word add-in that searches meaningful document text and Alternative Text through one unified result list.

Word's built-in Find does not search the Alternative Text attached to images and other visual objects. Comprehensive Find treats ordinary text and accessible object descriptions as one semantic document: enter one query, inspect one ordered list, and select either the matching text or its visual object.

## Current scope

The add-in searches:

- body text and tables;
- text boxes anchored in the main document;
- Alternative Text on inline and floating shapes;
- footnotes and endnotes.

Headers, footers, and comments are intentionally excluded from the default semantic scope.

The docked task pane shows contextual result previews, highlights the exact query, and navigates without modifying document content. Search runs only after pressing Enter or clicking **Search**. Results are loaded in bounded batches so large documents do not monopolize Word's UI thread.

## Requirements

- Windows and desktop Microsoft Word;
- .NET Framework 4.8;
- Visual Studio with Office/VSTO development tools;
- PowerShell 5.1 or later.

The included build script currently locates Visual Studio 18 Community at its default installation path.

## Build and install for development

Run these commands from PowerShell in the repository root:

```powershell
.\scripts\Initialize-ComprehensiveFind.ps1
.\scripts\Build-ComprehensiveFind.ps1 -Configuration Debug
.\scripts\Register-ComprehensiveFind.ps1 -Configuration Debug
```

Close every Word window and reopen Word after registering a new build. Use the **Comprehensive Find** Ribbon tab to open the right-side task pane.

To unregister the development add-in:

```powershell
.\scripts\Unregister-ComprehensiveFind.ps1
```

## Verification

After building, run:

```powershell
.\tests\ComprehensiveFind.WordSmoke\bin\Debug\ComprehensiveFind.WordSmoke.exe
```

The smoke test starts Word through COM and verifies unified ordering, repeated-text positioning, inline and floating Alternative Text selection, text boxes, footnotes, scope exclusions, and bounded high-hit-count search.

See [the behavior contract](docs/COMPREHENSIVE_FIND.md) for the current interaction and semantic policy.
