// Download the document converter pinned in upstream-pins/x2t.json.
//   x2t.mjs <x2t.json> <output folder>
import { createHash } from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { unzipSync } from 'fflate';

const [pinFile, out] = process.argv.slice(2);

if (!pinFile || !out) {
  console.error('Usage: x2t.mjs <x2t.json> <output folder>');
  process.exit(1);
}

const { url, sha512, version } = JSON.parse(fs.readFileSync(pinFile, 'utf8'));

fs.rmSync(out, { recursive: true, force: true });

const response = await fetch(url);
if (!response.ok) throw new Error(`${url}: HTTP ${response.status}`);

const archive = Buffer.from(await response.arrayBuffer());
const actual = createHash('sha512').update(archive).digest('hex');

if (actual !== sha512) {
  console.error(`ERROR: the x2t archive has a wrong checksum\n  expected ${sha512}\n  received ${actual}`);
  process.exit(1);
}

fs.mkdirSync(out, { recursive: true });
for (const [name, content] of Object.entries(unzipSync(archive))) fs.writeFileSync(path.join(out, path.basename(name)), content);

console.log(`✓ x2t ${version} ready`);
