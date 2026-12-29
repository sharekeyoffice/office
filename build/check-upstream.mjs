// Check that OnlyOffice still has the code that our changes rely on.
//   check-upstream.mjs <checks.json> <upstream folder>
import fs from 'node:fs';
import path from 'node:path';

const [checksFile, upstream] = process.argv.slice(2);
const { checks } = JSON.parse(fs.readFileSync(checksFile, 'utf8'));

const failed = checks.filter(({ layer, file, find, why }) => {
  const source = path.join(upstream, file);
  const isFound = fs.existsSync(source) && fs.readFileSync(source, 'utf8').includes(find);

  console.log(`${isFound ? '✅' : '🔴'} ${layer.padEnd(3)} ${why}`);
  if (!isFound) console.log(`       not found: ${find}\n       in ${file}`);

  return !isFound;
});

console.log(failed.length ? `\n${failed.length} of ${checks.length} checks failed` : `\nAll ${checks.length} checks passed`);
process.exitCode = failed.length ? 1 : 0;
