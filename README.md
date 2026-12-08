# LaTeX to Word Equations

Convert common LaTeX-style math in Microsoft Word into native, editable Word equations using VBA and Word's built-in equation engine.

> **Compatibility:** Desktop Microsoft Word for Windows. This is a VBA macro/template, not an Office.js add-in. Word for the web and mobile Word do not run VBA macros.

## Files

- [src/LatexToWord.bas](src/LatexToWord.bas) — importable VBA source module.
- [releases/LatexToWord.dotm](releases/LatexToWord.dotm) — macro-enabled Word template. If it embeds an older module, import the current `.bas` file into it and save again.

## Supported input patterns

### Delimiters

- `\( ... \)` — inline math
- `\[ ... \]` — display math
- Doubled-backslash forms `\\( ... \\\)` and `\\[ ... \\\]` found in escaped text
- `$ ... $` — conservative, same-paragraph inline math
- `$$ ... $$` — display math

### Environments

Matching begin/end blocks for: `equation`, `equation*`, `align`, `align*`, `aligned`, `gather`, `gather*`, `gathered`, `multline`, `multline*`, `split`, `cases`, `array`, `matrix`, `pmatrix`, `bmatrix`, `Bmatrix`, `vmatrix`, and `Vmatrix`.

The expression body is passed to Word's equation object model. Common constructs often accepted by Word include fractions, roots, superscripts/subscripts, Greek letters, sums, integrals, operators, and relations. Exact support depends on Word version and its LaTeX equation-input implementation.

## Install by importing the VBA module

1. Open the document in desktop Word for Windows.
2. Press **Alt+F11** to open the Visual Basic Editor.
3. Select the document or template project in the Project pane.
4. Choose **File → Import File...** and select `src/LatexToWord.bas`.
5. Save the document as `.docm`, or store the module in `Normal.dotm` / another trusted template for reuse.
6. Return to Word, press **Alt+F8**, select `ConvertAllLatexToWordMath`, and click **Run**.

To convert only selected text, select it first and run `ConvertSelectedLatexToWordMath`.

## Install the .dotm template

1. Download `releases/LatexToWord.dotm` from this repository.
2. In Word, open **File → Options → Advanced → File Locations → Startup** to locate the Word Startup folder.
3. Close Word, copy the template into that folder, and reopen Word.
4. If Word blocks macros, review **Trust Center → Trust Center Settings**. Prefer a trusted location and only enable macros from sources you trust.
5. Run `ConvertAllLatexToWordMath` with **Alt+F8**.

The `.bas` file is the source of truth. If the template embeds an older module, import the current source into the template using the VBA Editor and save it as `.dotm`.

## Optional keyboard shortcut

1. Open **File → Options → Customize Ribbon → Keyboard shortcuts: Customize**.
2. Under Categories, choose **Macros**.
3. Select `ConvertAllLatexToWordMath`, click the shortcut field, press the desired key combination, then choose **Assign**.

## Behavior and limitations

- The macro scans Word story ranges, including the main text and available headers, footers, footnotes, endnotes, and linked text stories.
- Matches are processed right-to-left so replacing a later expression does not invalidate earlier character positions.
- Empty expressions are skipped. Conversion failures are counted and reported.
- Single-dollar matching is conservative, but currency or ordinary text that resembles `$math$` can still be matched. Prefer `\(...\)` for inline math.
- This is not a full TeX parser. Nested environments, custom macros, package-specific commands, verbatim/code blocks, and every LaTeX package are not guaranteed.
- Word supports only a subset of LaTeX. Some commands may remain linear, render differently, or fail to build. Review the document after conversion.
- VBA macros can modify documents, and Word's Undo behavior for macros can be limited. Work on a backup.
- This converts delimited math only; it does not import LaTeX document structure, citations, images, or page layout.

## Troubleshooting

**Macro missing from Alt+F8:** Confirm the module was imported into the active document/template, the file is saved as `.docm` or `.dotm`, and Word permits macros from that location.

**Expression not converted or looks wrong:** Test a simple expression such as `\(\frac{1}{2}\)`. Check that delimiters match and try the expression directly in Word's equation editor (**Alt+=**). Word's own parser determines which LaTeX commands can be built.

**Skipped/failed count is nonzero:** Word rejected an expression or a pattern could not be processed. Inspect the document; the count is not a guarantee that every malformed expression was detected.

## Testing and contributions

Runtime verification requires desktop Word for Windows because `OMaths.Add` and `OMath.BuildUp` are Word object-model operations. Test each delimiter and environment, unmatched delimiters, tables, headers/footers, and unsupported commands before treating a release as production-ready.

When reporting a problem, include a minimal non-private expression, Word version, and whether it works in Word's equation editor.

## Safety

Inspect VBA before enabling it. Do not enable macros from untrusted sources. This project does not transmit document contents.

## License

MIT. See [LICENSE](LICENSE).
