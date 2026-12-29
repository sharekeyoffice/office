// Put the site together from build/site-layout.json.
//   copy.mjs <layout.json> <step output folder> <site folder> [custom folder]
// The custom folder is copied last, over everything else.
import fs from 'node:fs';
import path from 'node:path';

const [layoutFile, cache, site, custom] = process.argv.slice(2);

if (!layoutFile || !cache || !site) {
  console.error('Usage: copy.mjs <layout.json> <step output folder> <site folder> [custom folder]');
  process.exit(1);
}

const slashes = file => file.split(path.sep).join('/');

// "*" is any part of one name, "**/" is any number of folders, "{a,b}" is a or b
function toRegExp(pattern) {
  const tokens = { '**/': '(?:.*/)?', '*': '[^/]*', '{': '(?:', '}': ')', ',': '|' };
  const source = pattern.replace(/\*\*\/|[*{},]|[.+^$()|[\]\\]/g, match => tokens[match] ?? `\\${match}`);

  return new RegExp(`^${source}$`);
}

function makeSkip(patterns = []) {
  const rules = patterns.map(pattern => ({
    skip: !pattern.startsWith('!'),
    test: toRegExp(pattern.replace(/^!/, '')),
  }));

  return file => rules.reduce((result, rule) => (rule.test.test(file) ? rule.skip : result), false);
}

function copyTree(from, to, skip) {
  // COPYFILE_FICLONE makes the copy instant on file systems that support it
  fs.cpSync(from, to, {
    recursive: true,
    mode: fs.constants.COPYFILE_FICLONE,
    filter: source => path.basename(source) !== '.DS_Store' && !skip(slashes(path.relative(from, source))),
  });
}

// The site folder is deleted first, so refuse a folder that holds a project.
const target = path.resolve(site);
const isParent = !path.relative(target, process.cwd()).startsWith('..');

if (isParent || fs.existsSync(path.join(target, '.git'))) {
  console.error(`ERROR: ${target} is not a safe output folder`);
  process.exit(1);
}

const entries = JSON.parse(fs.readFileSync(layoutFile, 'utf8')).entries
  .map(entry => ({ ...entry, from: entry.from?.replace('{cache}', cache) }));

if (custom) entries.push({ about: 'Custom files', from: custom, to: '.' });

const missing = entries.filter(entry => entry.from && !fs.existsSync(entry.from));

if (missing.length) {
  console.error('ERROR: missing sources:\n' + missing.map(entry => `  ${entry.from} (${entry.about})`).join('\n'));
  process.exit(1);
}

fs.rmSync(target, { recursive: true, force: true });
fs.mkdirSync(target, { recursive: true });

for (const { from, to, files, skip, text } of entries) {
  const destination = path.join(target, to);

  if (text !== undefined) {
    fs.mkdirSync(path.dirname(destination), { recursive: true });
    fs.writeFileSync(destination, text);
  } else if (files) {
    for (const file of files) copyTree(path.join(from, file), path.join(destination, file), () => false);
  } else {
    copyTree(from, destination, makeSkip(skip));
  }
}

console.log(`✓ copied to ${site}`);
