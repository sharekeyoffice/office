// Write version.json, so that anyone can see which build a server runs.
//   version-file.mjs <site folder> [version] [custom folder]
import fs from 'node:fs';
import path from 'node:path';
import { $ } from 'execa';

const [site, version, custom] = process.argv.slice(2);

// The commit of the repository that holds the folder. "+changes" means that the build has
// edits that are not in this commit. It is null if the source has no git history.
async function readCommit(folder) {
  const git = $({ cwd: folder, reject: false });
  const commit = await git`git rev-parse --short=12 HEAD`;
  if (commit.exitCode !== 0) return null;

  const status = await git`git status --porcelain -- .`;

  return commit.stdout + (status.stdout ? '+changes' : '');
}

const info = {
  version: version || 'local',
  editor: await readCommit('.'),
  ...(custom && { custom: await readCommit(custom) }),
  builtAt: new Date().toISOString(),
};

fs.writeFileSync(path.join(site, 'version.json'), JSON.stringify(info, null, 2) + '\n');
console.log(`✓ version ${info.version}, editor ${info.editor}`);
