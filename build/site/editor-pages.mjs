// Add our code to the HTML page of each OnlyOffice editor.
//   editor-pages.mjs <site folder>
import fs from 'node:fs';
import path from 'node:path';

const [site] = process.argv.slice(2);

const HEAD_END = '</head>';
const REQUIRE_JS = '<script src="../../../vendor/requirejs/require.js"></script>';

const styles = '<link id="sk-editor-ui-styles" rel="stylesheet" href="/editor-ui.css">';
// inside the page, so it runs before the page is drawn without waiting for one more file
const layout = `<script>\n${fs.readFileSync('src/editor-layout.js', 'utf8')}</script>`;
// editor-stubs.js changes the OnlyOffice code, so it must come before RequireJS loads it
const scripts = '<script src="/editor-stubs.js"></script>\n    <script src="/wrapper-boot.js"></script>';

function insertBefore(html, anchor, text) {
  if (!html.includes(anchor)) throw new Error(`"${anchor}" was not found`);

  return html.replace(anchor, () => `${text}\n    ${anchor}`);
}

for (const editor of ['documenteditor', 'spreadsheeteditor', 'presentationeditor']) {
  const file = path.join(site, 'web-apps/apps', editor, 'main/index.html');
  let html = fs.readFileSync(file, 'utf8');

  html = insertBefore(html, HEAD_END, `${styles}\n    ${layout}`);
  html = insertBefore(html, REQUIRE_JS, scripts);
  fs.writeFileSync(file, html);
}

console.log('✓ editor pages ready');
