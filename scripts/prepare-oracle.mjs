import { cp, mkdir, readFile, rm, writeFile } from 'node:fs/promises';
import { dirname, join, relative, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const dist = join(root, 'dist');
const publication = join(root, 'publish', 'zignero');
const indexPath = join(dist, 'index.html');
const index = await readFile(indexPath, 'utf8');

await rm(publication, { recursive: true, force: true });
await mkdir(join(publication, 'assets'), { recursive: true });
await cp(indexPath, join(publication, 'index.html'));
await cp(join(dist, 'launch-event.html'), join(publication, 'launch-event.html'));
await cp(join(dist, 'launch-event.js'), join(publication, 'launch-event.js'));

const assetUrls = [...index.matchAll(/(?:src|href)="(\/zignero\/assets\/[^\"]+)"/g)].map((match) => match[1]);
if (assetUrls.length === 0) throw new Error('No /zignero/ task pane assets were found in dist/index.html.');
for (const url of new Set(assetUrls)) {
  const source = join(dist, url.replace(/^\/zignero\//, ''));
  await mkdir(join(publication, 'assets'), { recursive: true });
  await cp(source, join(publication, 'assets', relative(join(dist, 'assets'), source)));
}

for (const name of ['logo.png', 'icon-64.png', 'icon-128.png']) {
  await cp(join(root, 'public', 'assets', name), join(publication, 'assets', name));
}

const config = JSON.parse(await readFile(join(dist, 'config.json'), 'utf8'));
const diagnosticsEnabled = process.env.ZIGNERO_EVENT_DIAGNOSTICS === '1';
config.logo = '/zignero/assets/logo.png';
if (typeof config.insertion?.automatic !== 'boolean') {
  throw new Error('config.json must explicitly set insertion.automatic.');
}
config.debug = diagnosticsEnabled;
if (config.debug !== diagnosticsEnabled) throw new Error('Oracle config debug setting does not match the explicit diagnostic build flag.');
await writeFile(join(publication, 'config.json'), `${JSON.stringify(config, null, 2)}\n`);

const allowlistPath = join(root, 'publish', 'origin-root', '.well-known', 'microsoft-officeaddins-allowed.json');
await mkdir(dirname(allowlistPath), { recursive: true });
let previousAllowed = [];
try {
  const previous = JSON.parse(await readFile(allowlistPath, 'utf8'));
  if (Array.isArray(previous.allowed)) previousAllowed = previous.allowed.filter((url) => typeof url === 'string');
} catch { /* A clean checkout has no generated allowlist yet. */ }
const requiredAllowed = [
  'https://static.onbreento.nl/zignero/launch-event.js',
  'https://static.onbreento.nl/zignero/classic-diagnostics/launch-event.js'
];
await writeFile(allowlistPath, `${JSON.stringify({
  allowed: [...new Set([...previousAllowed, ...requiredAllowed])]
}, null, 2)}\n`);

console.info(`Prepared static Oracle publication: ${relative(root, publication)}`);
console.info('Prepared the origin-root NAA event allowlist.');
