// Join the OnlyOffice SDK files into one bundle per editor and minify it.
//   sdk.mjs <sdkjs source> <output folder>
// Writes word.js, cell.js and slide.js.
import fs from 'node:fs';
import path from 'node:path';
import esbuild from 'esbuild';

const [sdk, out] = process.argv.slice(2);

if (!sdk || !out) {
  console.error('Usage: sdk.mjs <sdkjs source> <output folder>');
  process.exit(1);
}

// OnlyOffice lists the files and their order in configs/<editor>.json. We start with three
// more files, and leave out its "desktop" list: it needs their server and license code.
function listFiles(editor) {
  const { min, common } = JSON.parse(fs.readFileSync(path.join(sdk, 'configs', `${editor}.json`), 'utf8')).sdk;
  const files = ['vendor/polyfill.js', 'common/AllFonts.js', 'common/applyDocumentChanges.js', ...min, ...common];

  // only the Word list has the ZIP code, but the other editors need it too
  if (!files.includes('common/zlib/zlib.js')) {
    const position = files.indexOf('word/apiCommon.js');
    if (position < 0) throw new Error(`${editor}: word/apiCommon.js is not in the OnlyOffice file list`);
    files.splice(position + 1, 0, 'common/zlib/zlib.js');
  }

  return files;
}

fs.rmSync(out, { recursive: true, force: true });
fs.mkdirSync(out, { recursive: true });

for (const editor of ['word', 'cell', 'slide']) {
  const files = listFiles(editor);
  const source = files.map(file => `${fs.readFileSync(path.join(sdk, file), 'utf8')}\n;\n`).join('');

  const { code } = await esbuild.transform(source, {
    target: 'es2017',
    minifyWhitespace: true,
    minifySyntax: true,
    // the files share global variables by name, so names must stay as they are
    minifyIdentifiers: false,
    legalComments: 'none',
  });

  fs.writeFileSync(path.join(out, `${editor}.js`), code);
  console.log(`✓ ${editor}: ${files.length} files, ${(code.length / 1e6).toFixed(1)} MB`);
}
