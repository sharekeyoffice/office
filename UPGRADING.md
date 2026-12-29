# How to move to a new OnlyOffice version

This document has two jobs. It describes an upgrade, and it records where each file that
we serve comes from. The AGPL license requires the second part.

Every file in the site has one of three origins:

- it comes from a pinned release of another project,
- a build step creates it from such a release,
- it is our own code.

[`build/site-layout.json`](build/site-layout.json) lists all files of the site with their origin.
See also [LICENSE](LICENSE), [NOTICE](NOTICE) and [THIRD-PARTY.md](THIRD-PARTY.md).

## Steps

1. Change the versions in [`upstream-pins/`](upstream-pins/). `sdkjs` and `web-apps` must have the
   same major and minor version. The major version of `x2t` must match too.
2. Run `npx task upstream`. It stops if one of our [patches](patches/README.md) no longer applies.
   Update that patch first.
3. Run `npx task check-upstream`. It shows whether OnlyOffice still has the code that
   `src/editor-stubs.js` relies on.
4. Run `npm run initialize`, and then `npm run assemble`. Open, change and save a docx, an xlsx
   and a pptx file.
5. Run `npm test` and the [Table Grid regression page](test/README.md#table-grid-sdk-regression).
6. Go through the compliance checklist below.

> **Version choice (9.3.x vs 9.4+):** 9.4 added AGPL §7 *additional terms*
> requiring prominent in-UI ONLYOFFICE credit (see [NOTICE](NOTICE) and
> the compliance section below). 9.3.x predates that contractual clause but
> is **still** bound by AGPL-3.0 §13 and the ONLYOFFICE Trademark Policy,
> and lacks 9.4's removal of the 20-connection limit. Default to **9.4+ and
> comply**; only stay ≤9.3.x on legal advice. **Get counsel** — ONLYOFFICE
> is actively enforcing this against debranded redeployments (the
> "Euro-Office" case).

## What each part is

| Part | Origin | Notes |
|---|---|---|
| Word, Sheet and Slide bundles | Created by the `sdk` step from `sdkjs` | OnlyOffice lists the files in `configs/<editor>.json`. The build reads that list, so a new version brings its own list. The same source gives the same bundle, byte for byte. |
| User interface | Created by the `web-apps` step with grunt | Two builds differ a little, because grunt adds a build number. |
| `patches/*.patch` | Our changes to `sdkjs` | They must also be named in [NOTICE](NOTICE). |
| `src/AllFonts.js` | Our own code | The list of the fonts that we ship. OnlyOffice creates such a file on its server. It goes into the bundles and into the site, so the `upstream` step also copies it into `sdkjs`. Change it only together with `fonts/`. |
| `fonts.wasm`, `zlib.wasm` | Copied from `sdkjs` | See [`upstream-pins/README.md`](upstream-pins/README.md#webassembly-files). |
| `x2t.wasm` | Downloaded by the `x2t` step from CryptPad | The build checks its checksum. |
| `fonts/` | Open fonts | Sources and licenses are in [THIRD-PARTY.md](THIRD-PARTY.md). |
| `src/`, `page/` | Our own code | `src/editor-stubs.js` replaces what the OnlyOffice server normally does. |

## Compliance checklist (run every release — see NOTICE / THIRD-PARTY.md)

- [ ] **§13 corresponding source** reachable from the served site (a `/source`
      link or in-editor "Source code" entry) → `upstream-pins/`, `src/`,
      `patches/`, `build/` and `Taskfile.yml`.
- [ ] **§7 attribution (9.4+)**: prominent in-UI "Powered by ONLYOFFICE
      (modified by Sharekey)" + "ONLYOFFICE is a trademark of Ascensio System
      SIA" + license link (baked into `page/edit.html`).
- [ ] **Modifications stated**: `NOTICE` lists our changes + dates +
      "based on ONLYOFFICE by Ascensio System SIA."
- [ ] **License notices preserved**: see the legal-comments caveat below.
- [ ] **Trademark**: product/brand is "Sharekey", not "ONLYOFFICE"; no
      ONLYOFFICE logo/trade-dress as our branding; nominative use only.
- [ ] **Fonts**: ship every family's license file (see `fonts/`).
- [ ] **Icons (CC BY-SA 4.0)**: attribute in THIRD-PARTY.md; any icon
      derivatives stay CC BY-SA 4.0.

### ⚠️ legal-comments caveat

`build/steps/sdk.mjs` runs esbuild with `legalComments: 'none'`,
which **strips ONLYOFFICE copyright/license headers from the shipped
bundles**. AGPL + the §7 terms require keeping legal notices. Resolve by
either (a) `legalComments:'inline'`/`'eof'` to retain them, or (b) serving a
`NOTICE`/`THIRD-PARTY` document alongside that reproduces the stripped
headers, with a header pointer in each bundle. Decide and record the choice
here before shipping.
