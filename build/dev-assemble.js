#!/usr/bin/env node
// dev-assemble.js — fast dev loop for the EDITABLE layers only.
//
// Copies just the wrapper glue (`wrapper/v1/*.js`) + overlay assets
// (`overlay/`: edit.html, CSS, icons) into `public/`. The heavy trees
// (`web-apps/`, `sdkjs/`, `x2t/`, `fonts/`, the editor bundles) are produced
// by `npm run initialize` and are left untouched here — so a sync is a few KB,
// not ~200 MB.
//
//   node build/dev-assemble.js            # one-shot sync   (npm run sync)
//   node build/dev-assemble.js --watch    # sync + serve :8080 + re-sync on change   (npm run assemble)
//
// Env: ALLOWED_HOST_ORIGIN (default http://localhost:3000), PORT (8080).
// Prereq: run `npm run initialize` once first (builds public/ + the heavy trees).
//
// Note: re-sync does NOT auto-refresh the browser — hard-reload the editor tab.

'use strict';
const fs   = require('node:fs');
const path = require('node:path');
const cp   = require('node:child_process');

const REPO    = path.resolve(__dirname, '..');
const OVERLAY = path.join(REPO, 'overlay');
const V1      = path.join(REPO, 'wrapper', 'v1');
const PUBLIC  = path.join(REPO, 'public');
const WORKER  = path.resolve(REPO, '..', 'worker');
const WORKER_BUILD = path.join(WORKER, 'build.mjs');
const HAS_WORKER = fs.existsSync(WORKER_BUILD);
const SYNC_DELAY_MS = 150;
const ORIGIN  = process.env.ALLOWED_HOST_ORIGIN || 'http://localhost:3000';

// wrapper glue copied to the public/ root (NOT edit.html — overlay's wins;
// NOT bundle/fonts/x2t/sdk-runtime — those are heavy + built by initialize).
const GLUE = [
  'editor-stubs.js', 'wrapper-boot.js', 'wrapper-customization.js',
  'wrapper-mount.js', 'wrapper-editor-recovery.js', 'wrapper-postmessage.js', 'wrapper-heartbeat.js',
  'wrapper-modal-manager.js', 'x2t-bridge.js', 'edit-host-demo.html',
  'wrapper-repeat-last-action.js', 'ooxml-preview.js', 'printing.js',
  'sheet-view-filters.js',
];

function cpFile(src, dst) {
  fs.mkdirSync(path.dirname(dst), { recursive: true });
  fs.copyFileSync(src, dst);
}

function sync() {
  require('./build-image-rasterizer')(PUBLIC);

  for (const f of GLUE) {
    const s = path.join(V1, f);
    if (fs.existsSync(s)) cpFile(s, path.join(PUBLIC, f));
  }
  for (const f of ['confirmation-modal.css', 'fonts.css', 'edit.css', 'editor-ui.css', 'welcome-screen.css']) {
    const s = path.join(OVERLAY, f);
    if (fs.existsSync(s)) cpFile(s, path.join(PUBLIC, f));
  }
  const iconsSrc = path.join(OVERLAY, 'icons');
  if (fs.existsSync(iconsSrc))
    for (const f of fs.readdirSync(iconsSrc))
      cpFile(path.join(iconsSrc, f), path.join(PUBLIC, 'icons', f));
  const imagesSrc = path.join(OVERLAY, 'images');
  if (fs.existsSync(imagesSrc))
    for (const f of fs.readdirSync(imagesSrc))
      cpFile(path.join(imagesSrc, f), path.join(PUBLIC, 'images', f));
  // Stage the pinned ZIP engine on first sync; normal syncs leave it cached.
  for (const f of ['zlib.js', 'zlib.wasm', 'zlib_ie.js']) {
    const dst = path.join(PUBLIC, 'sdkjs/common/zlib/engine', f);
    if (!fs.existsSync(dst)) cpFile(path.join(REPO, 'vendor/sdkjs/common/zlib/engine', f), dst);
  }
  // edit.html with the dev origin baked in
  const html = fs.readFileSync(path.join(OVERLAY, 'edit.html'), 'utf8')
    .replace(/__ALLOWED_HOST_ORIGIN__/g, ORIGIN);
  fs.writeFileSync(path.join(PUBLIC, 'edit.html'), html);
  require('./inject-editor-layout')(PUBLIC);
  require('./version-editor-assets')(PUBLIC);
  console.log(`[assemble] synced glue+overlay → public/ (origin ${ORIGIN})  ${new Date().toLocaleTimeString()}`);
}

// ── prereq check ─────────────────────────────────────────────
if (!fs.existsSync(path.join(PUBLIC, 'web-apps'))) {
  console.error('public/ is not built yet — run `npm run initialize` first.');
  process.exit(1);
}

function buildWorker() {
  cp.execFileSync(process.execPath, [WORKER_BUILD, PUBLIC], { stdio: 'inherit' });
}

if (HAS_WORKER) buildWorker();
sync();

if (process.argv.includes('--watch')) {
  const server = cp.spawn(process.execPath, [path.join(REPO, 'server', 'index.js')], {
    stdio: 'inherit',
    env: { ...process.env, PORT: process.env.PORT || '8080' },
  });
  process.on('SIGINT', () => { server.kill(); process.exit(0); });
  process.on('exit', () => server.kill());

  let timer = null;
  const onChange = () => { clearTimeout(timer); timer = setTimeout(sync, SYNC_DELAY_MS); };
  fs.watch(OVERLAY, { recursive: true }, onChange);   // edit.html, css, icons/
  fs.watch(V1,      { recursive: false }, onChange);  // top-level glue only (skips fonts/x2t/bundle subdirs)

  if (HAS_WORKER) {
    let workerTimer;
    fs.watch(WORKER, { recursive: true }, () => {
      clearTimeout(workerTimer);
      workerTimer = setTimeout(buildWorker, SYNC_DELAY_MS);
    });
  }

  const workerLabel = HAS_WORKER ? ' + worker/' : '';
  console.log(`[assemble] watching overlay/ + wrapper/v1/ glue${workerLabel} — edit, then hard-reload the editor tab. Ctrl-C to stop.`);
}
