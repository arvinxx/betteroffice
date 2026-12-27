// Packs this fork's PPT engine under our own names, into a new folder. Run after the builds:
//   node arvinxx/pack.mjs <new folder> [platform]...   (default: every platform)
import { execFileSync } from 'node:child_process';
import { cpSync, existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const here = dirname(fileURLToPath(import.meta.url));
const root = resolve(here, '..');
const json = (path) => JSON.parse(readFileSync(path, 'utf8'));
const version = readFileSync(join(here, 'version.txt'), 'utf8').trim();
const commit = execFileSync('git', ['rev-parse', 'HEAD'], { cwd: root, encoding: 'utf8' }).trim();
const branch = `release/arvinxx-${version.split('-')[0]}`;
const repository = 'https://github.com/arvinxx/betteroffice';

const PLATFORMS = ['darwin-arm64', 'linux-arm64-gnu', 'linux-x64-gnu'];
const [target, ...only] = process.argv.slice(2);
if (!target) throw new Error('usage: node arvinxx/pack.mjs <new folder> [platform]...');
const out = resolve(target);
if (existsSync(out)) throw new Error(`${out} already exists`);

/** What stands in for each of the project's packages. */
const OURS = {
  '@betteroffice/pptx': '@arvinxx/better-office',
  '@betteroffice/pptx-native': '@arvinxx/better-office-native',
  '@betteroffice/pptx-react': '@arvinxx/better-office-react',
  ...Object.fromEntries(
    PLATFORMS.map((name) => [`@betteroffice/pptx-native-${name}`, `@arvinxx/better-office-native-${name}`]),
  ),
};
const alias = (name) => `npm:${OURS[name]}@${version}`;

/** Packages we do not publish come from npm, at the version in this tree. */
const pin = (name, range) => {
  if (OURS[name]) return alias(name);
  if (!range.startsWith('workspace:')) return range;
  const { version: released } = json(join(root, 'packages', name.split('/')[1], 'package.json'));
  return range === 'workspace:*' ? released : `${range.at(-1)}${released}`;
};

const readme = (name) => `# ${OURS[name]}

> Unofficial build. Not published or endorsed by the BetterOffice / OpenOOXML project. Use [\`${name}\`](https://www.npmjs.com/package/${name}) unless you need changes that are not released there.

Built from [\`${commit.slice(0, 7)}\`](${repository}/commit/${commit}), which is the project's \`main\` branch with:

- shapes, pictures and groups that can be rotated ([#3540](https://github.com/openooxml/betteroffice/pull/3540), merged upstream);
- charts drawn with the colors, markers, curves and axes their file declares;
- slide sections that can be read, edited and saved, grouped in the slide panel;
- clicks that pass through layout and master shapes instead of failing;
- placeholders with a shape style of their own, scatter charts with text x values, automatic chart titles and SmartArt labels drawn as in PowerPoint.

Install under the original name, so imports stay the same:

\`\`\`json
{ "dependencies": { "${name}": "${alias(name)}" } }
\`\`\`

## License

Apache-2.0, Copyright 2026 Elia Hilse, The OpenOOXML Project. See \`LICENSE\`, \`NOTICE\` and \`THIRD-PARTY-NOTICES.md\`.
`;

const pack = (source, files, extra = {}) => {
  const manifest = json(join(root, source, 'package.json'));
  const { name } = manifest;
  const folder = join(out, OURS[name].split('/')[1]);
  mkdirSync(folder, { recursive: true });
  const legal = ['LICENSE', 'NOTICE', 'THIRD-PARTY-NOTICES.md'];
  for (const file of legal) cpSync(join(root, file), join(folder, file));
  for (const file of files) {
    // napi builds a binary beside the loader, not in the package that ships it.
    const from = [source, 'bindings/pptx-native'].map((dir) => join(root, dir, file)).find(existsSync);
    if (!from) throw new Error(`${source}/${file} is not built`);
    cpSync(from, join(folder, file), { recursive: true });
  }
  writeFileSync(join(folder, 'README.md'), readme(name));

  for (const field of ['bugs', 'devDependencies', 'napi', 'private', 'scripts']) delete manifest[field];
  const dependencies = Object.fromEntries(
    Object.entries(manifest.dependencies ?? {}).map(([key, range]) => [key, pin(key, range)]),
  );
  Object.assign(manifest, {
    description: `Unofficial build of ${name} from ${repository.replace('https://', '')}.`,
    files: [...new Set([...files, ...legal])],
    homepage: `${repository}/tree/${branch}`,
    name: OURS[name],
    publishConfig: { access: 'public', registry: 'https://registry.npmjs.org/' },
    repository: { directory: source, type: 'git', url: `git+${repository}.git` },
    version,
    ...(Object.keys(dependencies).length > 0 && { dependencies }),
    ...extra,
  });
  writeFileSync(join(folder, 'package.json'), `${JSON.stringify(manifest, null, 2)}\n`);
  execFileSync('npm', ['pack', '--silent', '--pack-destination', out], { cwd: folder, stdio: 'inherit' });
};

for (const platform of only.length > 0 ? only : PLATFORMS) {
  const source = `bindings/pptx-native/npm/${platform}`;
  pack(source, json(join(root, source, 'package.json')).files);
}
pack('bindings/pptx-native', ['dist', 'index.js', 'index.d.ts'], {
  optionalDependencies: Object.fromEntries(
    PLATFORMS.map((platform) => `@betteroffice/pptx-native-${platform}`).map((name) => [name, alias(name)]),
  ),
});
pack('packages/pptx', ['dist', 'LICENSES']);
pack('packages/pptx-react', ['dist']);
