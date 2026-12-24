// Installs the packed files the way an app does, then edits and draws a deck with them:
//   node arvinxx/check.mjs <folder with the .tgz files>
import { execFileSync } from 'node:child_process';
import { cpSync, mkdtempSync, readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const here = dirname(fileURLToPath(import.meta.url));
const packed = resolve(process.argv[2]);
const version = readFileSync(join(here, 'version.txt'), 'utf8').trim();
const app = mkdtempSync(join(tmpdir(), 'arvinxx-check-'));

// The packages name each other by versions that are not on npm yet; point those at the files too.
const files = {};
for (const file of readdirSync(packed).filter((name) => name.endsWith('.tgz'))) {
  const suffix = file.slice('arvinxx-better-office'.length, -`-${version}.tgz`.length);
  const platform = suffix.match(/^-native-([^-]+)-([^-]+)/);
  if (platform && (platform[1] !== process.platform || platform[2] !== process.arch)) continue;
  files[`@betteroffice/pptx${suffix}`] = `file:${join(packed, file)}`;
}
const manifest = {
  dependencies: { ...files, 'react': '^19.0.0', 'react-dom': '^19.0.0' },
  overrides: Object.fromEntries(Object.keys(files).map((name) => [name, `$${name}`])),
  private: true,
  type: 'module',
};
writeFileSync(join(app, 'package.json'), JSON.stringify(manifest));
execFileSync('npm', ['install', '--no-audit', '--no-fund', '--ignore-scripts'], { cwd: app, stdio: 'inherit' });
cpSync(join(here, '../apps/demo/public/betteroffice-demo.pptx'), join(app, 'demo.pptx'));
cpSync(join(here, 'check-app.mjs'), join(app, 'check-app.mjs'));
execFileSync(process.execPath, ['check-app.mjs'], { cwd: app, stdio: 'inherit' });
