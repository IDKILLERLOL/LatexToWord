# Technical design

## User experience

The intended product has no dedicated UI. It should be installed once and invoked from Word, preferably using a keyboard shortcut.

## Conversion approach

The VBA prototype discussed for this project follows this general process:

1. Find a supported opening delimiter in the document.
2. Find its matching closing delimiter.
3. Isolate the expression between the delimiters.
4. Create a Word equation from the expression using Word's equation object model.
5. Build the equation up into Word's professional/2-D equation layout.
6. Repeat while supported delimited expressions remain, with a safety limit to prevent an endless loop.

The relevant Word VBA APIs are `OMaths.Add` and `OMath.BuildUp`.

## Target delimiters

- `\\(...\\)`
- `\\\\(...\\\\)` where the document literally contains doubled backslashes

## Important limitations

- This is not a full LaTeX parser.
- The exact set of accepted commands depends on Word's equation linear-input parser and the installed Word version.
- Complex LaTeX environments, custom macros, and arbitrary document markup are not guaranteed to work.
- A conversion should be tested on a copy of a document before bulk use.
- The source and packaged add-in are not yet included in this repository; no working release is being claimed.

## Packaging

The planned desktop distribution is a macro-enabled Word template (`.dotm`) with its VBA source module (`.bas`) retained in the repository for inspection. The template can be loaded through Word's Startup folder or Word's Add-ins settings.

A VBA template is distinct from an Office.js add-in and cannot be submitted directly as an AppSource Office Add-in.
