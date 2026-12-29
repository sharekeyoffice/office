// Serve public/ and run `task sync` after each change in our own files.
// The browser does not reload by itself.
import { spawn, spawnSync } from 'node:child_process';
import fs from 'node:fs';

const TASK = 'node_modules/@go-task/cli/run-task.js';
const server = spawn(process.execPath, ['server/index.js'], { stdio: 'inherit' });

let timer;

function sync() {
  const { status } = spawnSync(process.execPath, [TASK, '--silent', 'sync'], { stdio: 'inherit' });
  console.log(status === 0 ? `[dev] updated ${new Date().toLocaleTimeString()}` : '[dev] update failed, see the error above');
}

function onChange() {
  clearTimeout(timer);
  timer = setTimeout(sync, 150);
}

for (const folder of ['overlay', 'wrapper/v1']) fs.watch(folder, { recursive: true }, onChange);
fs.watch('build', { recursive: true }, onChange);

process.on('SIGINT', () => process.exit(0));
process.on('SIGTERM', () => process.exit(0));
process.on('exit', () => server.kill());
console.log('[dev] watching overlay/, wrapper/v1/ and build/. Reload the editor tab after a change.');
