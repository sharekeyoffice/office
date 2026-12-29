// Write a .gz file next to each large text, font and WASM file.
//   compress.mjs <site folder>
// nginx sends these files as they are (gzip_static), so it does not compress on each request.
import fs from 'node:fs';
import path from 'node:path';
import { promisify } from 'node:util';
import zlib from 'node:zlib';

const EXTENSIONS = new Set(['.js', '.css', '.wasm', '.ttf', '.svg', '.json', '.html']);
const MIN_BYTES = 1024; // a smaller file can grow when it is compressed

const [site] = process.argv.slice(2);
const gzip = promisify(zlib.gzip);

const files = fs.readdirSync(site, { recursive: true, withFileTypes: true })
  .filter(entry => entry.isFile() && EXTENSIONS.has(path.extname(entry.name)))
  .map(entry => path.join(entry.parentPath, entry.name))
  .filter(file => fs.statSync(file).size > MIN_BYTES);

const queue = [...files];

async function worker() {
  for (let file = queue.pop(); file; file = queue.pop()) {
    fs.writeFileSync(`${file}.gz`, await gzip(fs.readFileSync(file), { level: 9 }));
  }
}

await Promise.all(Array.from({ length: 4 }, worker));
console.log(`✓ compressed ${files.length} files`);
