#!/usr/bin/env bun
// `bun run check:server-boundaries`: the package boundary of `@xlsx-editor.dev/server`
// (server-workbook-calculation, design section 1, tasks 1.1 and 1.2).
//
// 1. Scope. The package is private, uses the EigenPal Pro License of `packages/editor-api` scoped
//    to `packages/server/`, has the same license header, and takes core as a peer. The root
//    `LICENSE` scope notice leaves its directory out, and `scripts/lib-packages.mjs` lists it.
// 2. Browser sources. No source of a browser package or a demo names the server package.
// 3. One engine. Core resolves to one copy from the server and from `editor-api`. At run time,
//    each code subpath of core resolves to one file and one module record from both built
//    entries.
// 4. Artifacts. Each built file opens with the license header, imports only Node.js built-ins and
//    declared peers, and inlines no other package. `npm pack` holds the license, the notices, the
//    README, and the export targets, and no source.
// 5. Browser bundles. Vite builds each demo under `examples/` with its own config, so the check
//    reads the real browser bundles of both adapters. The module graph of the page and of each
//    worker holds no server module, by canonical path or by owner package name, and one copy of
//    core, with one module id for each core code file. The emitted chunks and assets, text or
//    bytes, name no server.
// 6. Negative controls. A browser entry reaches the server through a lazy import and an
//    indirect module. The export map must refuse it. With the refusal bypassed by an alias, the
//    graph must report the module as deferred. With the import left external, the reference
//    scan must report the deferred chunk. The graph must also report: a second installed copy
//    of core; one core file under two module ids; a server module through a symlink outside
//    `node_modules` with `preserveSymlinks`, lazily and in a worker; a renamed copy of the server
//    package behind an alias; and a server import that the caller's own worker plugin adds. The
//    reference scan must report an asset emitted as bytes. A control that passes means the check
//    cannot see the fault, so it fails.
//
// Run `bun run build:packages` first. The check builds nothing that it reads in `dist`.
import { execFileSync } from 'node:child_process';
import { builtinModules } from 'node:module';
import {
  existsSync,
  mkdtempSync,
  mkdirSync,
  readFileSync,
  readdirSync,
  realpathSync,
  rmSync,
  statSync,
  symlinkSync,
  writeFileSync,
} from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, relative, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { analyzeBrowserBuild, browserGraphRecorder } from './lib/browser-graph.mjs';
import { bareImportRequests, packageNameOf } from './lib/package-artifact-rules.mjs';
import {
  browserSourceProblems,
  inlinedInputProblems,
  isServerModule,
  licenseBanner,
  packedFileProblems,
  proManifestProblems,
  rootScopeProblems,
  scopedLicenseProblems,
  SERVER_REFERENCE,
  serverExportProblems,
} from './lib/server-package-rules.mjs';
import { PACKAGES } from './lib-packages.mjs';

export const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const SERVER_DIR = 'packages/server';
const SERVER = join(ROOT, SERVER_DIR);
const REFERENCE = join(ROOT, 'packages/editor-api');
const CORE = '@xlsx-editor.dev/core';
/** The packages that a browser loads. None of them may name the server. */
const BROWSER_PACKAGES = ['core', 'react', 'vue', 'i18n', 'ooxml-core'];

const read = (path) => readFileSync(path, 'utf8');
const json = (path) => JSON.parse(read(path));

function filesBelow(directory, test) {
  if (!existsSync(directory)) return [];
  return readdirSync(directory).flatMap((entry) => {
    if (entry === 'node_modules' || entry === 'dist') return [];
    const path = join(directory, entry);
    return statSync(path).isDirectory() ? filesBelow(path, test) : test(path) ? [path] : [];
  });
}

/** 1. The package scope, the license, the header, and the package list. */
export function scopeProblems() {
  const manifest = json(join(SERVER, 'package.json'));
  const problems = [
    ...proManifestProblems(manifest, json(join(REFERENCE, 'package.json'))),
    ...serverExportProblems(manifest),
    ...scopedLicenseProblems(
      read(join(SERVER, 'LICENSE.md')),
      read(join(REFERENCE, 'LICENSE.md')),
      SERVER_DIR
    ),
    ...rootScopeProblems(read(join(ROOT, 'LICENSE'))),
  ];
  if (read(join(SERVER, 'license-header.txt')) !== read(join(REFERENCE, 'license-header.txt')))
    problems.push(`${SERVER_DIR}/license-header.txt must equal the editor-api header.`);
  const listed = PACKAGES.find((pkg) => pkg.root === SERVER_DIR);
  if (!listed || listed.name !== manifest.name || listed.private !== true)
    problems.push(`scripts/lib-packages.mjs must list ${manifest.name} as private.`);
  const header = read(join(SERVER, 'license-header.txt')).trim();
  for (const file of filesBelow(join(SERVER, 'src'), (path) => /\.tsx?$/.test(path)))
    if (!read(file).startsWith(`/*\n${header}\n*/`))
      problems.push(`${relative(ROOT, file)} does not start with the license header.`);
  const scripts = json(join(ROOT, 'package.json')).scripts;
  if (
    !/\bcheck:server-license-headers\b/.test(scripts['check:license-headers']) ||
    !/--filter '@xlsx-editor\.dev\/server' license:check/.test(
      scripts['check:server-license-headers']
    )
  )
    problems.push('check:license-headers must run the license:check of the server package.');
  return problems;
}

/** A test or a test guard: it may name the server to refuse it, and no browser loads it. */
const isTestFile = (path) => /[\\/](?:__tests__|test)[\\/]|\.test(?:-d)?\.[cm]?[jt]sx?$/.test(path);

/** 2. Browser package and demo sources, other than tests, never name the server package. */
export function sourceProblems() {
  const roots = [
    ...BROWSER_PACKAGES.map((name) => join(ROOT, 'packages', name, 'src')),
    ...readdirSync(join(ROOT, 'examples')).map((name) => join(ROOT, 'examples', name, 'src')),
    join(ROOT, 'scripts/server-sample/page'),
  ];
  return roots.flatMap((root) =>
    filesBelow(root, (path) => /\.(?:[cm]?[jt]sx?|vue)$/.test(path) && !isTestFile(path)).flatMap(
      (file) => browserSourceProblems(relative(ROOT, file), read(file))
    )
  );
}

/** The real directory that a bare `name` resolves to from `fromDir`, as Node.js finds it. */
export function installedRoot(name, fromDir) {
  for (let dir = fromDir; dir !== dirname(dir); dir = dirname(dir)) {
    const candidate = join(dir, 'node_modules', name);
    if (existsSync(join(candidate, 'package.json'))) return realpathSync(candidate);
  }
  return null;
}

/** 3. Core resolves to the one workspace copy from the server and from automation. */
export function coreIdentityProblems() {
  const expected = realpathSync(join(ROOT, 'packages/core'));
  const problems = [];
  for (const dir of [SERVER, REFERENCE]) {
    const found = installedRoot(CORE, dir);
    if (found !== expected)
      problems.push(
        `${relative(ROOT, dir)} resolves ${CORE} to ${found ? relative(ROOT, found) : 'nothing'}, not packages/core. Run \`bun install\`.`
      );
  }
  return problems;
}

/** 4. The built files and what `npm pack` would include. */
export function artifactProblems() {
  const manifest = json(join(SERVER, 'package.json'));
  const dist = join(SERVER, 'dist');
  if (!existsSync(dist)) return [`${manifest.name} has no build. Run \`bun run build:packages\`.`];
  const problems = [];
  const banner = licenseBanner(read(join(SERVER, 'license-header.txt')));
  const declared = new Set([
    manifest.name,
    ...Object.keys(manifest.dependencies ?? {}),
    ...Object.keys(manifest.peerDependencies ?? {}),
  ]);
  const builtins = new Set(builtinModules);
  for (const file of filesBelow(dist, (path) => /\.(?:[cm]?js|d\.[cm]?ts)$/.test(path))) {
    const content = read(file);
    const name = relative(ROOT, file);
    if (!content.startsWith(banner))
      problems.push(`${name} does not start with the license header.`);
    for (const request of bareImportRequests(content)) {
      if (request.startsWith('node:') || builtins.has(packageNameOf(request))) continue;
      if (!declared.has(packageNameOf(request)))
        problems.push(`${name} imports ${request}, which the package does not declare as a peer.`);
    }
  }
  const metafiles = readdirSync(dist).filter((n) => /^metafile-.*\.json$/.test(n));
  if (metafiles.length === 0) problems.push(`${manifest.name} dist has no metafile.`);
  for (const metafile of metafiles)
    problems.push(...inlinedInputProblems(manifest.name, json(join(dist, metafile))));
  if (!existsSync(join(SERVER, 'THIRD_PARTY_NOTICES.md')))
    problems.push(
      `${manifest.name} has no THIRD_PARTY_NOTICES.md. Run \`bun run notices:generate\`.`
    );
  const [packed] = JSON.parse(
    execFileSync('npm', ['pack', '--dry-run', '--json', '--ignore-scripts'], {
      cwd: SERVER,
      encoding: 'utf8',
      stdio: ['ignore', 'pipe', 'pipe'],
      shell: process.platform === 'win32',
    })
  );
  problems.push(
    ...packedFileProblems(
      manifest.name,
      packed.files.map((file) => file.path),
      manifest
    )
  );
  return problems;
}

/** Build one browser bundle with Vite and return its recorded page and worker graphs. */
export async function recordBrowserBuild(config) {
  const { build } = await import('vite');
  const recorder = browserGraphRecorder();
  await build({
    logLevel: 'silent',
    ...config,
    build: { write: false, ...config.build },
    plugins: [...(config.plugins ?? []), recorder.main],
    // Keep the worker settings of the caller, and add the recorder after its worker plugins.
    worker: {
      ...config.worker,
      plugins: () => [...workerPluginsOf(config.worker), ...recorder.worker()],
    },
  });
  return recorder.builds;
}

function workerPluginsOf(worker) {
  const plugins = worker?.plugins;
  return typeof plugins === 'function' ? plugins() : (plugins ?? []);
}

const SERVER_NAME = '@xlsx-editor.dev/server';
const serverRoot = () => realpathSync(SERVER);
/** A module is the server's by its canonical path, by its owner package name, or by request. */
export const serverRules = () => ({
  forbiddenModule: (id) => isServerModule(id, serverRoot()),
  forbiddenPackages: [SERVER_NAME],
  forbiddenReference: SERVER_REFERENCE,
  instancesOf: [CORE],
});

/** Problems of one analysed build: server modules, server references, or a second core. */
export function bundleProblems(label, report) {
  const problems = [];
  for (const m of report.modules)
    problems.push(
      `${label} (${report.kind}) holds ${m.reach} server module ${m.id}: ${m.chain.join(' -> ')}`
    );
  for (const r of report.references)
    problems.push(`${label} (${report.kind}) names the server in ${r.reach} file ${r.file}.`);
  const copies = report.instances.get(CORE) ?? [];
  if (copies.length > 1)
    problems.push(`${label} (${report.kind}) holds ${copies.length} copies of ${CORE}: ${copies}.`);
  for (const d of report.duplicates)
    problems.push(
      `${label} (${report.kind}) loads ${d.file} of ${d.package} as ${d.ids.length} modules, each with its own state: ${d.ids.join(', ')}`
    );
  // Each demo page renders with core. No copy means the graph reader lost the modules.
  if (report.kind === 'main' && copies.length === 0)
    problems.push(`${label} holds no copy of ${CORE}. The graph reader found no engine module.`);
  return problems;
}

/** 5. Each browser demo: build it with its own Vite config and read the graphs. */
export async function browserBundleReports() {
  const reports = [];
  const pages = readdirSync(join(ROOT, 'examples'))
    .sort()
    .map((name) => `examples/${name}`);
  pages.push('scripts/server-sample/page');
  for (const label of pages) {
    const configFile = join(ROOT, label, 'vite.config.ts');
    if (!existsSync(configFile)) continue;
    try {
      for (const build of await recordBrowserBuild({ configFile }))
        reports.push({ label, report: analyzeBrowserBuild(build, serverRules()) });
    } catch (error) {
      // A browser import of the server fails here, at resolution, before any graph exists.
      reports.push({
        label,
        error: String(error?.message ?? error)
          .split('\n')
          .slice(0, 6)
          .join('\n'),
      });
    }
  }
  return reports;
}

/** Write the lazy, indirect server import fixture in a new directory and return it. */
export function writeLazyServerFixture() {
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'xlsx-server-boundary-')));
  mkdirSync(join(dir, 'node_modules/@xlsx-editor.dev'), { recursive: true });
  symlinkSync(SERVER, join(dir, 'node_modules/@xlsx-editor.dev/server'), 'dir');
  writeFileSync(join(dir, 'package.json'), '{ "type": "module" }\n');
  writeFileSync(
    join(dir, 'entry.js'),
    "globalThis.addEventListener?.('click', () => import('./lazy.js').then((m) => m.run()));\n"
  );
  writeFileSync(
    join(dir, 'lazy.js'),
    "import { indirect } from './indirect.js';\nexport const run = () => console.log(indirect);\n"
  );
  writeFileSync(
    join(dir, 'indirect.js'),
    "import * as server from '@xlsx-editor.dev/server';\nexport const indirect = server;\n"
  );
  // A second installed copy of core next to the workspace source: the build resolves both.
  const copy = join(dir, 'node_modules/@xlsx-editor.dev/core');
  mkdirSync(copy, { recursive: true });
  writeFileSync(
    join(copy, 'package.json'),
    `${JSON.stringify({ name: CORE, type: 'module', exports: { '.': './index.js' } })}\n`
  );
  writeFileSync(join(copy, 'index.js'), 'export const copy = 2;\n');
  writeFileSync(
    join(dir, 'two-cores.js'),
    `import * as a from ${JSON.stringify(join(ROOT, 'packages/core/src/contracts/index.ts'))};\n` +
      `import * as b from '${CORE}';\n` +
      'console.log(a, b);\n'
  );
  // One core file under two module ids: each id runs the file again, with its own caches.
  const sheetIndex = join(ROOT, 'packages/core/src/store/workbook/sheet-index.ts');
  writeFileSync(
    join(dir, 'two-ids.js'),
    `import * as a from ${JSON.stringify(sheetIndex)};\n` +
      `import * as b from ${JSON.stringify(`${sheetIndex}?force`)};\n` +
      'console.log(a, b);\n'
  );
  // A symlink outside node_modules. With `preserveSymlinks`, module ids keep the link path.
  // Keep the relative path of the server tsconfig to the workspace base. The
  // worker resolves that path through the link, even when the real file exists.
  mkdirSync(join(dir, 'packages'));
  writeFileSync(join(dir, 'tsconfig.base.json'), read(join(ROOT, 'tsconfig.base.json')));
  symlinkSync(SERVER, join(dir, 'packages/linked'), 'dir');
  const worker = (file) =>
    `new Worker(new URL('./${file}', import.meta.url), { type: 'module' });\n`;
  const linkedEntry = (name, entry) => {
    const linked = './packages/linked/' + entry;
    writeFileSync(
      join(dir, name + '-entry.js'),
      `${worker(name + '-worker.js')}globalThis.addEventListener?.('click', () => import('${linked}'));\n`
    );
    writeFileSync(
      join(dir, name + '-worker.js'),
      `import * as s from '${linked}';\nself.postMessage(Object.keys(s));\n`
    );
  };
  // Exercise the source path on every run, including runs after a package build.
  linkedEntry('link', 'src/index.ts');
  if (existsSync(join(SERVER, 'dist/index.js'))) linkedEntry('built-link', 'dist/index.js');
  // A separate copy of the server package, in a folder with another name.
  mkdirSync(join(dir, 'copy'));
  writeFileSync(join(dir, 'copy/package.json'), read(join(SERVER, 'package.json')));
  writeFileSync(join(dir, 'copy/metadata.js'), "export const sample = 'server copy';\n");
  writeFileSync(
    join(dir, 'copy-entry.js'),
    "globalThis.addEventListener?.('click', () => import('$optional-copy'));\n"
  );
  // A worker that a plugin of the caller's own worker settings rewrites.
  writeFileSync(join(dir, 'plain-entry.js'), worker('plain-worker.js'));
  writeFileSync(join(dir, 'plain-worker.js'), "self.postMessage('plain');\n");
  writeFileSync(join(dir, 'bytes-entry.js'), "console.log('bytes');\n");
  return dir;
}

/** 6. The negative controls. Each returns the reason it failed to see its fault, or nothing. */
export async function negativeControlProblems() {
  const dir = writeLazyServerFixture();
  const fixture = (entry, extra = {}) => ({
    root: dir,
    configFile: false,
    ...extra,
    build: { rollupOptions: { input: join(dir, entry), ...extra.rollupOptions } },
  });
  const problems = [];
  try {
    try {
      await recordBrowserBuild(fixture('entry.js'));
      problems.push('A browser build resolved @xlsx-editor.dev/server through a lazy import.');
    } catch (error) {
      if (!/not exported|Could not resolve/.test(String(error?.message)))
        problems.push(`The lazy server import failed for another reason: ${error?.message}`);
    }
    const aliased = await recordBrowserBuild(
      fixture('entry.js', {
        resolve: {
          alias: [
            { find: /^@xlsx-editor\.dev\/server$/, replacement: join(SERVER, 'src/index.ts') },
          ],
        },
      })
    );
    const seen = aliased.map((b) => analyzeBrowserBuild(b, serverRules()));
    if (!seen.some((r) => r.modules.some((m) => m.reach === 'deferred' && m.chain.length >= 4)))
      problems.push('The graph missed a server module behind a lazy, indirect import.');
    const external = await recordBrowserBuild(
      fixture('entry.js', { rollupOptions: { external: [/^@xlsx-editor\.dev\/server$/] } })
    );
    const named = external.map((b) => analyzeBrowserBuild(b, serverRules()));
    if (!named.some((r) => r.references.some((ref) => ref.reach === 'deferred')))
      problems.push('The reference scan missed an external server import in a deferred chunk.');
    const doubled = await recordBrowserBuild(fixture('two-cores.js'));
    const counted = doubled.map((b) => analyzeBrowserBuild(b, serverRules()));
    if (!counted.some((r) => (r.instances.get(CORE) ?? []).length === 2))
      problems.push('The graph missed a second copy of core.');
    problems.push(...(await moreControlProblems(fixture, dir)));
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
  return problems;
}

/** The controls for links, renamed copies, query ids, byte assets, and worker settings. */
async function moreControlProblems(fixture, dir) {
  const problems = [];
  const reportsOf = async (entry, extra) =>
    (await recordBrowserBuild(fixture(entry, extra))).map((b) =>
      analyzeBrowserBuild(b, serverRules())
    );
  const ids = await reportsOf('two-ids.js');
  if (!ids.some((r) => bundleProblems('control', r).some((p) => p.includes('?force'))))
    problems.push('The graph missed one core file loaded under two module ids.');
  const entries = ['link-entry.js'];
  if (existsSync(join(dir, 'built-link-entry.js'))) entries.push('built-link-entry.js');
  for (const entry of entries) {
    const links = await reportsOf(entry, { resolve: { preserveSymlinks: true } });
    for (const kind of ['main', 'worker'])
      if (!links.some((r) => r.kind === kind && r.modules.length > 0))
        problems.push(
          `The graph missed a linked server module with preserveSymlinks in a ${kind} of ${entry}.`
        );
  }
  const copies = await reportsOf('copy-entry.js', {
    resolve: { alias: [{ find: '$optional-copy', replacement: './copy/metadata.js' }] },
  });
  if (!copies.some((r) => r.modules.some((m) => m.reach === 'deferred')))
    problems.push('The graph missed a renamed copy of the server package behind an alias.');
  const injector = {
    name: 'control-worker-import',
    transform(_code, id) {
      if (id.endsWith('/plain-worker.js'))
        return `import * as s from ${JSON.stringify(join(SERVER, 'src/index.ts'))};\nself.postMessage(s);\n`;
    },
  };
  const workers = await reportsOf('plain-entry.js', { worker: { plugins: () => [injector] } });
  if (!workers.some((r) => r.kind === 'worker' && r.modules.length > 0))
    problems.push('The recorder dropped the worker plugins of the caller.');
  const emitBytes = {
    name: 'control-byte-asset',
    generateBundle() {
      const code = `import('${SERVER_NAME}');\n`;
      this.emitFile({ type: 'asset', fileName: 'w.js', source: new TextEncoder().encode(code) });
    },
  };
  const bytes = await reportsOf('bytes-entry.js', { plugins: [emitBytes] });
  if (!bytes.some((r) => r.references.some((ref) => ref.reach === 'asset')))
    problems.push('The reference scan missed a server import in an asset emitted as bytes.');
  return problems;
}

const kib = (bytes) => `${(bytes / 1024).toFixed(1)} KiB`;

async function main() {
  const problems = [
    ...scopeProblems(),
    ...sourceProblems(),
    ...coreIdentityProblems(),
    ...artifactProblems(),
  ];
  const reports = await browserBundleReports();
  if (reports.length === 0) problems.push('No browser demo under examples/ to build.');
  for (const { label, report, error } of reports) {
    if (error) {
      problems.push(`${label} failed its browser build: ${error}`);
      continue;
    }
    problems.push(...bundleProblems(label, report));
    const copies = report.instances.get(CORE) ?? [];
    console.log(
      `${label} (${report.kind}): ${report.chunks} chunks, initial ${kib(report.initialBytes)}, ` +
        `${report.deferredChunks} deferred ${kib(report.deferredBytes)}, ${copies.length} core ` +
        `copy, ${report.modules.length} server modules`
    );
  }
  problems.push(...(await negativeControlProblems()));
  if (problems.length > 0) {
    console.error(problems.join('\n'));
    process.exit(1);
  }
  await import('./check-server-peer.mjs');
  console.log(
    'The server package keeps its license scope and one peer core, and no browser bundle reaches it.'
  );
}

if (process.argv[1] && realpathSync(process.argv[1]) === fileURLToPath(import.meta.url))
  await main();
