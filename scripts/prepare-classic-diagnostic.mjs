import { cp, mkdir, writeFile } from 'node:fs/promises';
import { join } from 'node:path';

const root = process.cwd();
const source = join(root, 'public', 'classic-diagnostics');
const publication = join(root, 'publish', 'classic-diagnostics');

await mkdir(publication, { recursive: true });
await cp(join(source, 'launch-event.html'), join(publication, 'launch-event.html'));
await cp(join(source, 'launch-event.js'), join(publication, 'launch-event.js'));
await cp(join(source, 'assets'), join(publication, 'assets'), { recursive: true });
await cp(join(root, 'manifest-classic-diagnostic-external.xml'), join(publication, 'manifest.xml'));

const allowlist = join(root, 'publish', 'origin-root', '.well-known', 'microsoft-officeaddins-allowed.json');
await mkdir(join(root, 'publish', 'origin-root', '.well-known'), { recursive: true });
await writeFile(allowlist, `${JSON.stringify({
  allowed: [
    'https://static.onbreento.nl/zignero/launch-event.js',
    'https://static.onbreento.nl/zignero/classic-diagnostics/launch-event.js'
  ]
}, null, 2)}\n`);
