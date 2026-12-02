# LaTeX to Word Equations

Convert LaTeX-style math expressions in Microsoft Word documents into native, editable Word equations.

## Goal

A lightweight Word utility that works without a separate interface. The intended workflow is:

1. Install or load the add-in once.
2. Open a Word document containing delimited math.
3. Run the conversion command (ideally with a keyboard shortcut).
4. Word replaces supported expressions with native equations that can be edited using Word's equation editor.

## Intended input

The current prototype direction targets inline expressions using:

- `\\(...\\)`
- `\\\\(...\\\\)` (for text that contains doubled backslashes)

Example:

```latex
The answer is \\(\\frac{7}{3} + \\frac{3}{5}\\).
```

The desired result is a native Word equation with stacked fractions, not ordinary slash-separated text.

## Project status

This repository currently contains project documentation only. The finalized VBA source module and installable `.dotm` template have not yet been added, so this repository does **not** currently provide an installable or working release.

The prototype discussed so far uses Word's equation object model (`OMaths.Add` and `BuildUp`). This is a conversion prototype, not a complete LaTeX parser. Support for arbitrary LaTeX commands, display math, nested environments, and every possible expression has not been verified.

## Planned files

- `src/LatexToWord.bas` — VBA source module.
- `releases/LatexToWord.dotm` — macro-enabled Word template for installation.
- GitHub Releases — downloadable packaged versions, once tested.

## Intended installation (when a tested .dotm is available)

1. Download the `.dotm` file from the project's GitHub Releases.
2. Close Word.
3. Copy the file into Word's Startup folder:
   `%AppData%\\Microsoft\\Word\\STARTUP`
4. Reopen Word.
5. Assign the conversion macro a keyboard shortcut if one is not already configured.

A VBA `.dotm` template is for desktop Word. It is not an Office Add-ins Store (AppSource) package; publishing to the official Office Add-ins Store would require a separate Office.js implementation.

## Contributions

Please report examples that fail to convert, including the exact input expression and the Word version being used. Do not include private document content.

## License

MIT. See [LICENSE](LICENSE).
