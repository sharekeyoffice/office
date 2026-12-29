// Build the OnlyOffice user interface with grunt.
//   web-apps.mjs <upstream folder> <output folder>
// Writes <output>/web-apps and <output>/sdkjs.
import fs from 'node:fs';
import path from 'node:path';
import { $ } from 'execa';

const [upstream, out] = process.argv.slice(2);

if (!upstream || !out) {
  console.error('Usage: web-apps.mjs <upstream folder> <output folder>');
  process.exit(1);
}

const EDITORS = ['documenteditor', 'spreadsheeteditor', 'presentationeditor'];
const UNUSED_TASKS = ['deploy-app-mobile', 'deploy-app-forms', 'deploy-app-embed'];

// Grunt changes its own source tree, so it works on a copy. It also copies images from
// ../../sdkjs, so the copy holds both source trees side by side.
const source = path.join(out, 'src');
const webApps = path.join(source, 'web-apps');

fs.rmSync(out, { recursive: true, force: true });

for (const name of ['sdkjs', 'web-apps']) {
  fs.cpSync(path.join(upstream, name), path.join(source, name), {
    recursive: true,
    mode: fs.constants.COPYFILE_FICLONE,
    filter: file => path.basename(file) !== '.git',
  });
}

// Do not build what the site does not use. This saves more than a minute.
for (const editor of EDITORS) {
  const file = path.join(webApps, 'build', `${editor}.json`);
  const config = JSON.parse(fs.readFileSync(file, 'utf8'));

  config.tasks.deploy = config.tasks.deploy.filter(task => !UNUSED_TASKS.includes(task));
  config.main.copy.help[0].src = ['en/Contents.json']; // grunt stops if this list is empty
  fs.writeFileSync(file, JSON.stringify(config, null, 2));
}

const run = $({ cwd: path.join(webApps, 'build'), stdio: 'inherit' });

await run`npm install --silent --no-audit --no-fund`;

// The editor targets do not build the shared files, so "common" comes first.
for (const target of ['common', ...EDITORS]) {
  console.log(`→ grunt deploy-${target}-component`);
  await run`npx grunt deploy-${target}-component`;
}

// The editor targets create this icon file after "common" has copied the folder.
const icons = 'apps/common/main/resources/img/doc-formats/formats@2.5x.svg';
fs.copyFileSync(path.join(webApps, icons), path.join(webApps, 'deploy/web-apps', icons));

for (const name of ['web-apps', 'sdkjs']) fs.renameSync(path.join(webApps, 'deploy', name), path.join(out, name));

// Grunt can finish without an error and still leave files out.
const expected = ['api/documents/api.js', ...EDITORS.map(editor => `${editor}/main/index.html`)];
const missing = expected.filter(file => !fs.existsSync(path.join(out, 'web-apps/apps', file)));
if (missing.length) throw new Error(`grunt did not create: ${missing.join(', ')}`);

fs.rmSync(source, { recursive: true, force: true });
console.log('✓ web-apps ready');
