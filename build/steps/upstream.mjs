// Download the pinned OnlyOffice source and apply our patches.
//   upstream.mjs <output folder>
// Writes <output>/sdkjs (with our patches) and <output>/web-apps (unchanged).
import fs from 'node:fs';
import path from 'node:path';
import { $ } from 'execa';

const [out] = process.argv.slice(2);

if (!out) {
  console.error('Usage: upstream.mjs <output folder>');
  process.exit(1);
}

fs.rmSync(out, { recursive: true, force: true });

async function download(name) {
  const { remote, ref } = JSON.parse(fs.readFileSync(`upstream-pins/${name}.json`, 'utf8'));
  const folder = path.join(out, name);
  const run = $({ cwd: folder });

  console.log(`→ ${name}: ${remote} @ ${ref}`);
  fs.mkdirSync(folder, { recursive: true });
  await run`git init --quiet`;
  await run`git fetch --quiet --depth 1 ${remote} ${ref}`;
  await run`git reset --quiet --hard FETCH_HEAD`;
}

await Promise.all(['sdkjs', 'web-apps'].map(download));

const sdkjs = $({ cwd: path.join(out, 'sdkjs') });
const patches = fs.readdirSync('patches').filter(file => file.endsWith('.patch')).sort();

for (const patch of patches) {
  console.log(`→ patch ${patch}`);
  await sdkjs`git apply ${path.resolve('patches', patch)}`;
}

// OnlyOffice generates AllFonts.js in its own build, so a clean clone has none.
fs.copyFileSync('src/AllFonts.js', path.join(out, 'sdkjs/common/AllFonts.js'));

// Save this state, so that `git diff` shows only later edits. `task new-patch` uses it.
await sdkjs`git add --all`;
await sdkjs`git -c user.name=build -c user.email=build@localhost -c commit.gpgsign=false commit --quiet --no-verify -m ${'our patches'}`;

console.log('✓ upstream ready');
