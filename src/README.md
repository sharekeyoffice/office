# `src/`: our code that runs in the browser

This is our own code around the OnlyOffice editor. The build copies most files into the site as they
are. The list is in [`build/site-layout.json`](../build/site-layout.json).

The editor tab has two parts, and each file runs in one of them:

- **The page** is `page/edit.html`. It talks to the main app, converts files and shows our dialogs.
- **The editor** is OnlyOffice itself, in an iframe inside the page.

```
main app  ──postMessage──  page (edit.html)  ──direct calls──  editor (OnlyOffice iframe)
```

## Start and the main app

| File | Runs in | What it does |
|---|---|---|
| `wrapper-mount.js` | Page | The main file. It creates the editor, switches between viewing and editing, and adds our buttons to the header: Edit, Save, Print, Download and the link to the main app. |
| `wrapper-postmessage.js` | Page | The messages between the main app and the editor. It receives the file, opens it, sends it back on save and autosaves. All message types are described at the top of the file. |
| `wrapper-heartbeat.js` | Page | Checks the connection to the main app. It answers its pings and shows a dialog when the connection is lost. It is loaded separately, so it works even if the editor does not start. |
| `wrapper-customization.js` | Page | The settings of the OnlyOffice interface: our logo, the hidden features and the user name. |
| `wrapper-modal-manager.js` | Page | Decides which of our dialogs is on top when several are open, and closes it with Escape. |

## Changes inside OnlyOffice

| File | Runs in | What it does |
|---|---|---|
| `editor-stubs.js` | Editor | Does what the OnlyOffice server normally does, because we have no server. It sets the permissions, gives the document to save, inserts images and chooses fonts. It also prevents several crashes. The sections are called layers, and [`build/upstream-checks.json`](../build/upstream-checks.json) lists the OnlyOffice code that each layer relies on. |
| `wrapper-boot.js` | Editor | Allows our logo and interface settings. OnlyOffice ignores them without a license. |
| `editor-layout.js` | Editor | Prepares the look of the editor before OnlyOffice starts. It hides what a viewer may not use and keeps the loading screen until the document is ready. The build puts this code inside the editor pages, so it is not a separate file in the site. |
| `AllFonts.js` | Editor | The list of the fonts that we ship. It is also part of the Word, Sheet and Slide bundles. Change it together with [`fonts/`](../fonts/). |

A change that cannot be made from outside is a patch. See [`patches/README.md`](../patches/README.md).

## Files and images

| File | Runs in | What it does |
|---|---|---|
| `x2t-bridge.js` | Page | Converts docx, xlsx and pptx into the editor format and back. It runs the `x2t.wasm` converter from CryptPad. |
| `ooxml-preview.js` | Page | Adds pictures of shapes and charts to a saved file, so that Apple Quick Look can show them. |
| `image-rasterizer.js` | Page | Turns BMP and TIFF images into PNG. `x2t-bridge.js` loads it only when a file has such an image. |
| `tiff-decoder.js` | Page | Reads TIFF images. The build puts it inside `image-rasterizer.js`, so it is not a separate file in the site. |

## Features that we added

| File | Runs in | What it does |
|---|---|---|
| `printing.js` | Page | Prints a document. It draws every page at 300 DPI and opens the print window of the browser. |
| `sheet-view-filters.js` | Page | Lets a viewer filter a table in Sheets. The filter is not saved and is removed before editing starts. |
| `wrapper-repeat-last-action.js` | Page | Repeats the last action with Ctrl+Y or Cmd+Y when there is nothing to redo. |

## Add a file

1. Add the file to `build/site-layout.json`, or it will not get into the site.
2. Load it. A file for the page goes into the list in `page/edit.html`. A file for the editor goes
   into `build/site/editor-pages.mjs`.
3. Add it to the table above.
