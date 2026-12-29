// Download the Microsoft fonts listed in build/fonts.json.
//   fonts.mjs <fonts.json> <output folder> <on|off>
// "off" leaves the output folder empty, and the site then uses the open fonts.
import { execFileSync } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';

const [listFile, out, mode] = process.argv.slice(2);

if (!listFile || !out || !['on', 'off'].includes(mode)) {
  console.error('Usage: fonts.mjs <fonts.json> <output folder> <on|off>');
  process.exit(1);
}

fs.rmSync(out, { recursive: true, force: true });
fs.mkdirSync(out, { recursive: true });

if (mode === 'off') {
  console.log('✓ Microsoft fonts are off');
  process.exit(0);
}

const { mirror, installers, files } = JSON.parse(fs.readFileSync(listFile, 'utf8'));
const temp = fs.mkdtempSync(path.join(os.tmpdir(), 'office-fonts-'));

try {
  await Promise.all(installers.map(async name => {
    const response = await fetch(`${mirror}/${name}`);
    if (!response.ok) throw new Error(`${name}: HTTP ${response.status}`);
    fs.writeFileSync(path.join(temp, name), Buffer.from(await response.arrayBuffer()));
  }));

  for (const name of installers) {
    // -L writes lowercase file names
    execFileSync('cabextract', ['-L', '-q', '-d', temp, path.join(temp, name)], { stdio: ['ignore', 'ignore', 'inherit'] });
  }

  // a missing font fails here, because at run time it stops the editor from loading
  for (const file of files) fs.copyFileSync(path.join(temp, file), path.join(out, file));
} catch (error) {
  fs.rmSync(out, { recursive: true, force: true });
  console.error(error.code === 'ENOENT' && error.path === 'cabextract'
    ? 'ERROR: cabextract not found (macOS: brew install cabextract). To build without Microsoft fonts, set MS_FONTS=off.'
    : `ERROR: ${error.message}`);
  process.exitCode = 1;
} finally {
  fs.rmSync(temp, { recursive: true, force: true });
}

if (!process.exitCode) console.log(`✓ ${files.length} Microsoft fonts ready`);
