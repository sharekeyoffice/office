# Our changes to OnlyOffice `sdkjs`

We do not keep the OnlyOffice code in this repository. The `upstream` step downloads it and then
applies these patches in order of their number. A patch is a list of lines to remove (`-`) and to
add (`+`). If a patch does not apply, the build stops.

Most of our code does not need a patch, because it lives in [`src/`](../src/). A patch is only for a
change inside a function that we cannot replace from outside.

| Patch | Editor | What it does |
|---|---|---|
| `0001-externals-plainfonts` | All | Loads normal font files. OnlyOffice expects its own encoded fonts. |
| `0002-table-grid-borders` | Word | Writes the borders of new tables into the file. Without them, Apple Quick Look shows no borders. |
| `0003-cell-line-break-shaping` | Sheets | Fixes the drawing of accented letters next to line breaks and tabs. |
| `0004-cell-delete-selection` | Sheets | Clears all selected cells with Backspace. |
| `0005-cell-formula-bar-rich-text` | Sheets | Keeps the text formatting when a user types in the formula bar. |
| `0006-apple-ooxml-compatibility` | All | Changes saved shapes and tables so that Apple Quick Look shows them. |
| `0007-cell-formula-bar-scroll` | Sheets | Makes the formula bar scroll. |
| `0008-slide-zoom-render-state` | Slides | Fixes the drawing of slides after a zoom. |
| `0009-slide-keep-last-slide` | Slides | **Off.** Does not let a user delete or hide the last slide. The file lost three lines and does not apply. |
| `0010-cell-read-only-preview` | Sheets | Lets a viewer scroll long text inside a cell. |
| `0011-cell-scroll-sync` | Sheets | Keeps the cell and the formula bar at the same scroll position. |
| `0012-cell-clipboard-image-size` | Sheets | Keeps the proportions of a pasted image. |

The build skips a file whose name ends with `.disabled`.

## Add a patch

Do not write a patch by hand.

1. Run `npx task upstream`.
2. Change the code in `.cache/upstream/sdkjs`.
3. Run `npx task new-patch NAME=0013-short-name`. It saves your change as `patches/0013-short-name.patch`.
4. Run `npx task sdk`, and then `npx task sync` to see the change in the local editor.
5. Add a line to the table above and to [NOTICE](../NOTICE).

`npx task upstream` deletes changes that are not saved as a patch.

`web-apps-build/` is not a patch. It is an unused script that can make the grunt build smaller.
