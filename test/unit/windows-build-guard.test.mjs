/**
 * windows-build-guard.test.mjs — structural guard for Windows dev bootstrap.
 * [adr:0001]
 */
import { describe, it, expect } from 'vitest';
import { readFileSync, readdirSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const REPO = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..');
const read = file => readFileSync(path.join(REPO, file), 'utf8');

describe('windows build guard [adr:0001]', () => {
  it('runs every bash step through run-bash.js', () => {
    const taskfile = read('Taskfile.yml');
    const bashSteps = readdirSync(path.join(REPO, 'build/steps')).filter(file => file.endsWith('.sh'));

    expect(bashSteps.length).toBeGreaterThan(0);

    for (const file of bashSteps)
      expect(taskfile).toContain(`node build/run-bash.js steps/${file} `);

    expect(taskfile).not.toMatch(/^\s*- (cmd: )?bash /m);
  });

  it('passes arguments on to the script', () => {
    expect(read('build/run-bash.js')).toMatch(/\[relScript, \.\.\.scriptArgs\]/);
  });

  it('get_field reads JSON via process.argv', () => {
    const upstream = read('build/steps/upstream.sh');

    expect(upstream).toMatch(/get_field\(\)/);
    expect(upstream).toMatch(/process\.argv\[1\]/);
    expect(upstream).not.toMatch(/readFileSync\('\$/);
  });
});
