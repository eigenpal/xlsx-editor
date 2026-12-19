// Run in a single ESM loader. Filesystem ownership alone cannot tell whether two
// different import URLs created two instances of the same JavaScript module.
import { readFileSync, realpathSync } from 'node:fs';
import { sep } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = new URL('../packages/', import.meta.url);
const workspace = realpathSync(new URL('core/', root)) + sep;
const entry = (directory) => {
  // The workspace loader applies source aliases. The deployment loader resolves the
  // package export map from the package itself, including its runtime conditions.
  if (process.versions.bun) return new URL(directory + '/dist/index.js', root).href;
  const parent = new URL(directory + '/package.json', root);
  const name = '@xlsx-editor.dev/' + directory;
  return import.meta.resolve(name, parent);
};
const server = entry('server');
const automation = entry('editor-api');
await Promise.all([import(server), import(automation)]);

const manifest = new URL('core/package.json', root);
const { name, exports: entries } = JSON.parse(readFileSync(manifest, 'utf8'));
const peers = Object.keys(entries).filter((key) => entries[key]?.import?.endsWith('.js'));
if (!peers.includes('.') || !peers.includes('./store') || !peers.includes('./automation'))
  throw new Error('Missing core entry points for the server identity check.');

async function shared(left, right) {
  const [a, b] = await Promise.all([import(left), import(right)]);
  return a === b;
}

for (const key of peers) {
  const specifier = name + key.slice(1);
  const left = import.meta.resolve(specifier, server);
  const right = import.meta.resolve(specifier, automation);
  if (!realpathSync(fileURLToPath(left)).startsWith(workspace) || !(await shared(left, right)))
    throw new Error('Server and automation must use the same workspace instance of ' + specifier);
  if (!process.versions.bun && !(await shared(left, new URL(entries[key].import, manifest).href)))
    throw new Error('The deployment loader did not use the packaged entry for ' + specifier);
}

// Keep the file fixed and change its module identity. The loader must distinguish the two.
const store = import.meta.resolve(name + '/store', server);
if (await shared(store, store + '?second-instance'))
  throw new Error('The peer check missed a second store instance.');
const loader = process.versions.bun ? 'workspace' : 'deployment';
console.log(
  `Server and automation share all ${peers.length} core entry points in the ${loader} loader.`
);
