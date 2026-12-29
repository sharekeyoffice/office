/**
 * build-steps-guard.test.mjs — the build steps live in Taskfile.yml only.
 * [adr:office-build/0001]
 */
import { describe, it, expect } from 'vitest';
import { existsSync, readFileSync, readdirSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const REPO = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..');
const STEPS = ['upstream', 'sdk', 'web-apps', 'x2t', 'fonts', 'site'];
const read = file => readFileSync(path.join(REPO, file), 'utf8');

// the text of each task, by name
function readTasks(text) {
  const [, body] = text.split(/^tasks:\n/m);
  const parts = body.split(/^ {2}([\w-]+):\n/m).slice(1);

  return Object.fromEntries(parts.flatMap((name, i) => (i % 2 ? [] : [[name, parts[i + 1]]])));
}

const tasks = readTasks(read('Taskfile.yml'));
const calls = name => [...tasks[name].matchAll(/^ {6}- task: (\S+)/gm)].map(match => match[1]);

describe('build steps guard [adr:office-build/0001]', () => {
  it('build calls the steps in order and does nothing else', () => {
    expect(calls('build')).toEqual(STEPS);
    expect(tasks.build.match(/^ {6}- /gm)).toHaveLength(STEPS.length);
  });

  it('a step does not start other steps', () => {
    for (const step of STEPS) {
      expect(calls(step), step).toEqual([]);
      expect(tasks[step], step).not.toMatch(/^\s*deps:/m);
    }
  });

  it('a step with input checks it and names the step to run', () => {
    const inputs = { sdk: ['upstream'], 'web-apps': ['upstream'], site: ['upstream', 'sdk', 'web-apps', 'x2t', 'fonts'] };

    for (const [step, needed] of Object.entries(inputs))
      for (const input of needed)
        expect(tasks[step], step).toMatch(new RegExp(`test -[df] \\{\\{\\.CACHE\\}\\}/${input}\\b.*Run 'task ${input}' first`));
  });

  it('local work uses the same steps', () => {
    expect(calls('init')).toEqual(['build']);
    expect(calls('sync')).toEqual(['site']);
    expect(calls('dev')).toEqual(['sync']);
  });

  it('npm commands call Task', () => {
    const { scripts } = JSON.parse(read('package.json'));

    expect(scripts).toMatchObject({ build: 'task build', initialize: 'task init', assemble: 'task dev', sync: 'task sync' });
  });

  it('there is no second list of steps', () => {
    const scripts = readdirSync(path.join(REPO, 'build')).filter(file => /\.(sh|m?js)$/.test(file));

    expect(scripts.sort()).toEqual(['check-upstream.mjs']);
  });

  it('needs no bash, so it works on Windows without Git Bash', () => {
    const files = readdirSync(path.join(REPO, 'build'), { recursive: true });

    expect(files.filter(file => file.endsWith('.sh'))).toEqual([]);
    expect(read('Taskfile.yml')).not.toMatch(/\bbash\b/);
  });

  it('the proprietary Microsoft fonts are off by default', () => {
    expect(tasks.fonts).toContain('{{.MS_FONTS | default "off"}}');
  });

  // only when this repository is a submodule of the private one
  const wrapper = path.join(REPO, '../Taskfile.yml');

  it.skipIf(!existsSync(wrapper))('the private Taskfile calls the build and has no steps', () => {
    const text = readFileSync(wrapper, 'utf8');

    expect(text).toMatch(/- task: editor:build/);
    for (const step of STEPS) expect(text).not.toMatch(new RegExp(`editor:${step}\\b|^  ${step}:`, 'm'));
    expect(text).toContain('{{.MS_FONTS | default "on"}}');
  });
});
