// Write the build settings into the site.
//   settings.mjs <site folder> <allowed origins>
// Allowed origins: which main app may talk to the editor. A comma-separated list of
// exact origins or https://*.example.com. If it is empty, config.json is used.
import fs from 'node:fs';
import path from 'node:path';

const [site, originArgument] = process.argv.slice(2);

function replaceOnce(file, pattern, value) {
  const target = path.join(site, file);
  const text = fs.readFileSync(target, 'utf8');

  if (!pattern.test(text)) throw new Error(`${file}: the place for the setting was not found`);
  fs.writeFileSync(target, text.replace(pattern, value));
}

const origins = originArgument
  || (fs.existsSync('config.json') && JSON.parse(fs.readFileSync('config.json', 'utf8')).allowedHostOrigin);

if (!origins) {
  console.error('ERROR: set ALLOWED_HOST_ORIGIN or create config.json');
  process.exit(1);
}

for (const origin of origins.split(',')) {
  if (!/^https?:\/\/(\*\.)?[a-zA-Z0-9.-]+(:[0-9]+)?$/.test(origin.trim())) {
    console.error(`ERROR: invalid origin: '${origin}'`);
    process.exit(1);
  }
}

replaceOnce('edit.html', /__ALLOWED_HOST_ORIGIN__/g, () => origins);

// The editor must ask for the Microsoft fonts only if they are in the site.
const hasMicrosoftFonts = fs.existsSync(path.join(site, 'fonts/arial.ttf'));
replaceOnce('editor-stubs.js', /(var SK_REAL_MSCOREFONTS = )(true|false)(;)/, `$1${hasMicrosoftFonts}$3`);

console.log(`✓ settings: origins ${origins}, Microsoft fonts ${hasMicrosoftFonts ? 'on' : 'off'}`);
