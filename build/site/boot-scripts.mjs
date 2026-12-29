// Load our scripts in each editor before OnlyOffice starts.
//   boot-scripts.mjs <site folder>
// Order matters: editor-stubs.js must patch the SDK before RequireJS loads app.js.
import fs from 'node:fs';
import path from 'node:path';

const [site] = process.argv.slice(2);
const ANCHOR = '<script src="../../../vendor/requirejs/require.js"></script>';
const SCRIPTS = `    <!-- wrapper-boot-injected -->
    <script src="/editor-stubs.js"></script>
    <script src="/wrapper-boot.js"></script>
`;

for (const editor of ['documenteditor', 'spreadsheeteditor', 'presentationeditor']) {
  const file = path.join(site, 'web-apps/apps', editor, 'main/index.html');
  const html = fs.readFileSync(file, 'utf8');

  if (!html.includes(ANCHOR)) throw new Error(`${file}: the RequireJS script tag was not found`);
  fs.writeFileSync(file, html.replace(ANCHOR, () => `${SCRIPTS}    ${ANCHOR}`));
}

console.log('✓ boot scripts added');
