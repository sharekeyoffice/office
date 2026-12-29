# `build/`: how the site is made

[`Taskfile.yml`](../Taskfile.yml) decides what runs and in which order. This folder has the scripts that
it runs and the lists that they use.

The build has two phases:

1. **Prepare the parts.** Each script in `steps/` downloads or compiles one part and writes it to its own
   folder in `.cache/`. This is slow, and most changes in our code do not need it again.
2. **Make the site.** The scripts in `site/` put the parts and our own code together in `dist/` or
   `public/`. This takes a few seconds. `npm run assemble` repeats only this phase after each change.

```
steps/upstream.mjs  ──►  .cache/upstream  ──┬─►  steps/sdk.mjs       ──►  .cache/sdk       ──┐
                                            └─►  steps/web-apps.mjs  ──►  .cache/web-apps  ──┤
steps/x2t.mjs       ─────────────────────────────────────────────────►  .cache/x2t       ──┼──►  site/  ──►  dist/
steps/fonts.mjs     ─────────────────────────────────────────────────►  .cache/fonts     ──┤
src/, page/, fonts/ ───────────────────────────────────────────────────────────────────────┘
```

## `steps/`: prepare the parts

One script is one step. Run a step alone with `npx task <step>`.

| Step | What it does |
|---|---|
| `upstream` | Downloads the OnlyOffice source at the versions from [`upstream-pins/`](../upstream-pins/) and applies our [patches](../patches/). |
| `sdk` | Joins about 400 OnlyOffice files into one bundle for each editor: Word, Sheets and Slides. |
| `web-apps` | Builds the OnlyOffice user interface with grunt. This is the slowest step. |
| `x2t` | Downloads the document converter and checks its checksum. |
| `fonts` | Downloads the Microsoft fonts, but only with `MS_FONTS=on`. |

## `site/`: make the site

These scripts are the parts of one step, `npx task site`. They run in this order and change the same
output folder.

| Script | What it does |
|---|---|
| `copy.mjs` | Deletes the old site and copies all files from the list in `site-layout.json`. |
| `image-rasterizer.js` | Bundles our code that turns BMP and TIFF images into PNG. |
| `editor-pages.mjs` | Adds our styles and scripts to the HTML page of each OnlyOffice editor, so that they run before OnlyOffice. |
| `settings.mjs` | Writes the allowed addresses of the main app, and turns the Microsoft fonts on if they are in the site. |
| `version-assets.js` | Adds a version to the addresses of large files. Browsers can then keep them in the cache for a long time and still get new files after a release. |
| `version-file.mjs` | Writes `version.json` with the version name, the commits and the build time. Open `/version.json` on a server to see which build it runs. |
| `compress.mjs` | Creates `.gz` files for nginx. It does not run for the local site. |

## Lists

| File | What it contains |
|---|---|
| `site-layout.json` | Every file or folder of the site and where it comes from. **To add a file to the site, add it here.** |
| `fonts.json` | The Microsoft fonts to download. |
| `upstream-checks.json` | OnlyOffice code that our changes rely on, and the reason for each check. |

`check-upstream.mjs` is not part of the build. It checks `upstream-checks.json` after an update of
OnlyOffice. Run it with `npx task check-upstream`.

## Rules

- One script does one thing. It gets its input and output folders as arguments.
- A step writes only to its own folder in `.cache/`.
- Lists belong in the JSON files, not in the scripts.
- There is no cache between builds. `npm run build` runs every step again.
