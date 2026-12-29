# `upstream-pins/`: what we take from other projects

The editor is made of three packages. Two are from OnlyOffice, and one is from CryptPad. Each JSON
file here fixes the exact version of one package, and the build downloads it.

| File | Package | What it does | Build step |
|---|---|---|---|
| `sdkjs.json` | **OnlyOffice** [`sdkjs`](https://github.com/ONLYOFFICE/sdkjs) | The core. It holds the document in memory, draws it and changes it. We apply our [patches](../patches/README.md) to it. | `upstream`, then `sdk` |
| `web-apps.json` | **OnlyOffice** [`web-apps`](https://github.com/ONLYOFFICE/web-apps) | The user interface: toolbars, menus and dialogs. | `upstream`, then `web-apps` |
| `x2t.json` | **CryptPad** [`onlyoffice-x2t-wasm`](https://github.com/cryptpad/onlyoffice-x2t-wasm) | The converter. It turns docx, xlsx and pptx into the format of the core, and back. OnlyOffice runs it on a server. CryptPad built it for the browser, so we need no server. | `x2t` |

## WebAssembly files

These files are compiled programs that run in the browser. They are not in this repository.

| File in the site | From | What it does |
|---|---|---|
| `x2t/x2t.wasm` (34 MB) | CryptPad `onlyoffice-x2t-wasm` | Converts documents when they are opened and saved. |
| `sdkjs/common/libfont/engine/fonts.wasm` (3.4 MB) | OnlyOffice `sdkjs` | The font engine (FreeType and HarfBuzz). It gives the editor the shapes and sizes of letters. |
| `sdkjs/common/zlib/engine/zlib.wasm` (1.5 MB) | OnlyOffice `sdkjs` | Reads and writes ZIP archives. We use it for previews of embedded objects. |

## Fields

- **`remote`** / **`ref`** (sdkjs, web-apps) — git remote + the exact ref to
  check out. `ref` should be a **commit SHA or your own tag**, not a moving
  branch/tag: AGPL §13 corresponding-source must correspond to the *exact*
  bytes served, and a pinned commit guarantees reproducibility (the build is
  byte-reproducible from a clean clone — see `../UPGRADING.md`).
- **`url`** / **`sha512`** / **`version`** (x2t) — the CryptPad release zip and
  its checksum. The build stops if the checksum is different. AGPL-3.0; see
  `../THIRD-PARTY.md`.
- **`comment`** — free-text notes (not read by the build).

## How a bump works

1. Edit the `ref` in `sdkjs.json` + `web-apps.json` (and `x2t.json` if x2t
   moved). **Match `sdkjs`↔`web-apps` on major.minor**; match the **x2t major**
   to the sdkjs major.
2. Rebuild and check. The full procedure is in
   [`../UPGRADING.md`](../UPGRADING.md).

> ⚠️ **Before bumping to OnlyOffice 9.4+:** that release adds AGPL §7
> attribution terms + a Trademark Policy. Review `../NOTICE` /
> `../THIRD-PARTY.md` and get legal sign-off on the branding posture.

## Current pins

- `sdkjs` — `ONLYOFFICE/sdkjs` @ `b2f0aa1d5c` (≈ v9.3.1.11+12) — the commit that
  our code is verified against.
- `web-apps` — `ONLYOFFICE/web-apps` @ `1c8ca998` (v9.3.1.1).
- `x2t` — CryptPad `v9.3.0+0`.
