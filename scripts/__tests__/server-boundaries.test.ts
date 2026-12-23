// The package boundary of `@xlsx-editor.dev/server` (server-workbook-calculation tasks 1.1 and
// 1.2): the rules of `scripts/lib/server-package-rules.mjs`, the graph reader of
// `scripts/lib/browser-graph.mjs`, and real Vite builds of the browser demos and of the negative
// controls. `bun run check:server-boundaries` runs the same functions, and also reads the built
// artifacts and the packed file list.
import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { join, sep } from 'node:path';
import {
  analyzeBrowserBuild,
  chunkReach,
  moduleReach,
  modulePath,
  suppliesData,
} from '../lib/browser-graph.mjs';
import {
  browserSourceProblems,
  inlinedInputProblems,
  isServerModule,
  licenseBanner,
  packedFileProblems,
  proManifestProblems,
  ROOT_SCOPE_SENTENCE,
  rootScopeProblems,
  scopedLicenseProblems,
  SERVER_REFERENCE,
  serverExportProblems,
} from '../lib/server-package-rules.mjs';
import {
  browserBundleReports,
  bundleProblems,
  coreIdentityProblems,
  negativeControlProblems,
  ROOT,
  scopeProblems,
  sourceProblems,
} from '../check-server-boundaries.mjs';

const manifestOf = (dir: string) =>
  JSON.parse(readFileSync(join(ROOT, 'packages', dir, 'package.json'), 'utf8'));
const server = manifestOf('server');
const reference = manifestOf('editor-api');

type Node = { isEntry: boolean; imported: string[]; dynamic: string[] };
const graph = (nodes: Record<string, Partial<Node>>) =>
  new Map(
    Object.entries(nodes).map(([id, node]) => [
      id,
      { isEntry: false, imported: [], dynamic: [], ...node },
    ])
  );

describe('the server package scope', () => {
  test('the repository passes the scope, source, and core identity rules', () => {
    expect(scopeProblems()).toEqual([]);
    expect(sourceProblems()).toEqual([]);
    expect(coreIdentityProblems()).toEqual([]);
  });

  test('a public package, a core dependency, or another license is refused', () => {
    expect(proManifestProblems(server, reference)).toEqual([]);
    const changed = {
      ...server,
      private: false,
      license: 'Apache-2.0',
      dependencies: { '@xlsx-editor.dev/core': '~0.1.0-beta.0' },
      peerDependencies: {},
    };
    const problems = proManifestProblems(changed, reference).join('\n');
    expect(problems).toContain('must stay private');
    expect(problems).toContain('license must be');
    expect(problems).toContain('in dependencies. Make it a peer');
    expect(problems).toContain('must take @xlsx-editor.dev/core as a peer');
    const installed = {
      ...server,
      optionalDependencies: { '@xlsx-editor.dev/core': '1.0.0' },
      bundledDependencies: ['@xlsx-editor.dev/i18n'],
    };
    expect(proManifestProblems(installed, reference)).toEqual([
      '@xlsx-editor.dev/server lists @xlsx-editor.dev/core in optionalDependencies. Make it a peer, so one copy resolves.',
      '@xlsx-editor.dev/server lists @xlsx-editor.dev/i18n in bundledDependencies. Make it a peer, so one copy resolves.',
    ]);
  });

  test('the export map refuses a browser and every runtime without the node condition', () => {
    expect(serverExportProblems(server)).toEqual([]);
    expect(server.exports['.'].browser).toBeNull();
    expect(server.exports['.'].default).toBeNull();
    const open = { ...server, exports: { '.': { types: './a.d.ts', import: './a.js' } } };
    expect(serverExportProblems(open)).toEqual([
      '@xlsx-editor.dev/server . must have the conditions browser, types, node, default, in that order.',
    ]);
    const late = {
      ...server,
      exports: { '.': { browser: './a.js', types: './a.d.ts', node: './a.js', default: null } },
    };
    expect(serverExportProblems(late)[0]).toContain('must map "browser" and "default" to null');
    // A browser resolves the metadata subpath, so it must not name code.
    const metadata = {
      ...server,
      exports: { ...server.exports, './package.json': './dist/index.js' },
    };
    expect(serverExportProblems(metadata)).toEqual([
      '@xlsx-editor.dev/server ./package.json must map to "./package.json" only.',
    ]);
  });

  test('the license is the editor-api license with only the directory changed', () => {
    const text = '1. “packages/editor-api/” directory.';
    expect(
      scopedLicenseProblems('1. “packages/server/” directory.', text, 'packages/server')
    ).toEqual([]);
    expect(scopedLicenseProblems(text, text, 'packages/server')).toHaveLength(1);
    expect(scopedLicenseProblems('x', 'no scope', 'packages/server')[0]).toContain(
      'no longer names'
    );
    expect(rootScopeProblems(`A\n${ROOT_SCOPE_SENTENCE}\nB`)).toEqual([]);
    expect(rootScopeProblems('Apache only')).toHaveLength(1);
    expect(licenseBanner('Line one\nLine two\n')).toBe('/*!\nLine one\nLine two\n*/');
  });

  test('the packed files hold the legal files and export targets, and no source', () => {
    const files = [
      'package.json',
      'README.md',
      'LICENSE.md',
      'THIRD_PARTY_NOTICES.md',
      'dist/index.js',
      'dist/index.d.ts',
    ];
    expect(packedFileProblems(server.name, files, server)).toEqual([]);
    const problems = packedFileProblems(
      server.name,
      ['package.json', 'README.md', 'LICENSE', 'src/index.ts', 'dist/index.js.map'],
      server
    );
    expect(problems).toEqual([
      '@xlsx-editor.dev/server would pack without LICENSE.md.',
      '@xlsx-editor.dev/server would pack without THIRD_PARTY_NOTICES.md.',
      '@xlsx-editor.dev/server would pack without dist/index.d.ts.',
      '@xlsx-editor.dev/server would pack without dist/index.js.',
      '@xlsx-editor.dev/server would pack LICENSE.',
      '@xlsx-editor.dev/server would pack src/index.ts.',
      '@xlsx-editor.dev/server would pack dist/index.js.map.',
    ]);
  });

  test('a build that inlines another package is refused', () => {
    expect(inlinedInputProblems('p', { inputs: { 'src/index.ts': {} } })).toEqual([]);
    expect(
      inlinedInputProblems('p', { inputs: { '../core/src/index.ts': {}, 'src/index.ts': {} } })
    ).toEqual(['p dist inlines ../core/src/index.ts. Keep it external and a peer.']);
  });

  test('a server module, request, or reference is found in every spelling', () => {
    const root = `${sep}repo${sep}packages${sep}server`;
    expect(isServerModule('@xlsx-editor.dev/server', root)).toBe(true);
    expect(isServerModule('@xlsx-editor.dev/server/worker', root)).toBe(true);
    expect(isServerModule('/app/node_modules/@xlsx-editor.dev/server/dist/index.js', root)).toBe(
      true
    );
    expect(isServerModule(`\0${root}/src/index.ts?used`, root)).toBe(true);
    expect(isServerModule('@xlsx-editor.dev/server-tools', root)).toBe(false);
    expect(isServerModule(`${root}-tools/index.ts`, root)).toBe(false);
    expect(SERVER_REFERENCE.test('import("@xlsx-editor.dev/server")')).toBe(true);
    expect(SERVER_REFERENCE.test('"@xlsx-editor.dev/server-tools"')).toBe(false);
    expect(browserSourceProblems('a.ts', "import '../../../server/src/index.ts';")).toEqual([
      'a.ts imports a file of packages/server.',
    ]);
    expect(browserSourceProblems('a.ts', "import './server-state';")).toEqual([]);
  });
});

describe('the browser graph reader', () => {
  const modules = graph({
    entry: { isEntry: true, imported: ['shared'], dynamic: ['lazy'] },
    shared: {},
    lazy: { imported: ['indirect'] },
    indirect: { imported: ['@xlsx-editor.dev/server'] },
    orphan: {},
  });

  test('a module behind a lazy import is deferred, with its chain from the entry', () => {
    const { reach, chainTo } = moduleReach(modules);
    expect(reach.get('shared')).toBe('initial');
    expect(reach.get('lazy')).toBe('deferred');
    expect(reach.get('indirect')).toBe('deferred');
    expect(reach.get('orphan')).toBe('deferred');
    expect(chainTo('indirect')).toEqual(['entry', 'lazy', 'indirect']);
  });

  test('a chunk that an entry imports statically is initial, and a lazy chunk is deferred', () => {
    const kind = chunkReach([
      { fileName: 'a.js', isEntry: true, imports: ['b.js'], dynamicImports: ['c.js'], code: '' },
      { fileName: 'b.js', isEntry: false, imports: [], dynamicImports: [], code: '' },
      { fileName: 'c.js', isEntry: false, imports: ['b.js'], dynamicImports: [], code: '' },
    ]);
    expect([kind('a.js'), kind('b.js'), kind('c.js')]).toEqual(['initial', 'initial', 'deferred']);
  });

  test('an unresolved server request, a reference, and a second engine copy are reported', () => {
    const report = analyzeBrowserBuild(
      {
        kind: 'main',
        modules: graph({
          '/a/core/src/index.ts': { isEntry: true, dynamic: ['/b/core/dist/index.js'] },
          '/b/core/dist/index.js': { imported: ['@xlsx-editor.dev/server'] },
        }),
        chunks: [
          { fileName: 'a.js', isEntry: true, imports: [], dynamicImports: ['b.js'], code: 'x' },
          {
            fileName: 'b.js',
            isEntry: false,
            imports: [],
            dynamicImports: [],
            code: 'import"@xlsx-editor.dev/server"',
          },
        ],
        assets: [{ fileName: 'a.css', source: 'body{}' }],
      },
      {
        forbiddenModule: (id: string) => id === '@xlsx-editor.dev/server',
        forbiddenReference: SERVER_REFERENCE,
        instancesOf: ['@xlsx-editor.dev/core'],
        packageOf: (path: string) => ({
          name: '@xlsx-editor.dev/core',
          root: path.split('/').slice(0, 3).join('/'),
        }),
      }
    );
    expect(report.modules).toEqual([
      {
        id: '@xlsx-editor.dev/server',
        reach: 'deferred',
        chain: ['/a/core/src/index.ts', '/b/core/dist/index.js', '@xlsx-editor.dev/server'],
      },
    ]);
    expect(report.references).toEqual([{ file: 'b.js', reach: 'deferred' }]);
    expect(report.instances.get('@xlsx-editor.dev/core')).toEqual([
      `/a/core${sep}src`,
      `/b/core${sep}dist`,
    ]);
    expect(report.initialBytes).toBe(1);
    expect(bundleProblems('demo', report)).toHaveLength(3);
    expect(modulePath('\0/a/b.ts?x=1')).toBe('/a/b.ts');
  });
});

describe('canonical paths, owner names, and module ids', () => {
  const build = (ids: string[]) => ({
    kind: 'main' as const,
    modules: graph({
      entry: { isEntry: true, dynamic: ids },
      ...Object.fromEntries(ids.map((id) => [id, {}])),
    }),
    chunks: [],
    assets: [],
  });
  const disk: Record<string, { name: string; root: string } | null> = {
    '/app/linked/dist/index.js': { name: '@xlsx-editor.dev/server', root: '/repo/server' },
    '/repo/server/dist/index.js': { name: '@xlsx-editor.dev/server', root: '/repo/server' },
    '/app/copy/metadata.js': { name: '@xlsx-editor.dev/server', root: '/app/copy' },
    '/repo/core/src/a.ts': { name: '@xlsx-editor.dev/core', root: '/repo/core' },
    '/repo/core/src/editor.css': { name: '@xlsx-editor.dev/core', root: '/repo/core' },
  };
  const rules = {
    forbiddenModule: (id: string) => id.startsWith('/repo/server/'),
    forbiddenPackages: ['@xlsx-editor.dev/server'],
    instancesOf: ['@xlsx-editor.dev/core'],
    packageOf: (path: string) => disk[path] ?? null,
    canonical: (path: string) => path.replace('/app/linked/', '/repo/server/'),
  };

  test('a link outside node_modules is the server by its canonical path', () => {
    const report = analyzeBrowserBuild(build(['/app/linked/dist/index.js']), {
      ...rules,
      forbiddenPackages: [],
    });
    expect(report.modules.map((m) => m.id)).toEqual(['/app/linked/dist/index.js']);
  });

  test('a linked source folder can have the host as its nearest package', () => {
    const file = '/repo/core/src/a.ts';
    const link = '/app/engine/a.ts';
    for (const local of [null, { name: 'host', root: '/app' }]) {
      const report = analyzeBrowserBuild(build([file, link]), {
        ...rules,
        canonical: (path: string) => (path === link ? file : path),
        packageOf: (path: string) => (path === link ? local : rules.packageOf(path)),
      });
      expect(report.duplicates[0]?.ids).toEqual([link, file]);
      expect(report.instances.get('@xlsx-editor.dev/core')).toEqual([`/repo/core${sep}src`]);
    }
  });

  test('a lazy edge to an unresolved server request is deferred', () => {
    const report = analyzeBrowserBuild(
      {
        kind: 'main',
        modules: graph({ entry: { isEntry: true, dynamic: ['@xlsx-editor.dev/server'] } }),
        chunks: [],
        assets: [],
      },
      { forbiddenModule: (id: string) => id === '@xlsx-editor.dev/server' }
    );
    expect(report.modules[0]?.reach).toBe('deferred');
    expect(suppliesData('/a.ts?raw')).toBe(true);
    expect(suppliesData('/a.ts?force')).toBe(false);
    expect(suppliesData('/a.ts')).toBe(false);
  });

  test('a renamed copy is the server by the name of its owner package', () => {
    const report = analyzeBrowserBuild(build(['/app/copy/metadata.js']), rules);
    expect(report.modules).toEqual([
      { id: '/app/copy/metadata.js', reach: 'deferred', chain: ['entry', '/app/copy/metadata.js'] },
    ]);
  });

  test('only literal data flags exempt a second module id', () => {
    const file = '/repo/core/src/a.ts';
    for (const suffix of [
      'inline',
      'inline=false',
      'raw=0',
      'url=no',
      'worker=none',
      'sharedworker=0',
      '%75rl',
    ]) {
      const variant = file + '?' + suffix;
      const report = analyzeBrowserBuild(build([file, variant]), rules);
      expect(report.duplicates[0]?.ids).toEqual([file, variant]);
    }
    for (const flag of ['raw', 'url', 'worker', 'sharedworker', 'worker&inline', 'v=2&raw']) {
      const report = analyzeBrowserBuild(build([file, file + '?' + flag]), rules);
      expect(report.duplicates).toEqual([]);
    }
  });

  test('one core code file under two module ids is two instances, and a stylesheet is not', () => {
    const report = analyzeBrowserBuild(
      build([
        '/repo/core/src/a.ts',
        '/repo/core/src/a.ts?force',
        '/repo/core/src/a.ts?raw',
        '/repo/core/src/a.ts?worker&url',
        '/repo/core/src/editor.css',
        '/repo/core/src/editor.css?inline',
      ]),
      rules
    );
    expect(report.instances.get('@xlsx-editor.dev/core')).toEqual([`/repo/core${sep}src`]);
    expect(report.duplicates).toEqual([
      {
        package: '@xlsx-editor.dev/core',
        file: '/repo/core/src/a.ts',
        ids: ['/repo/core/src/a.ts', '/repo/core/src/a.ts?force'],
      },
    ]);
    expect(bundleProblems('demo', report)).toEqual([
      'demo (main) loads /repo/core/src/a.ts of @xlsx-editor.dev/core as 2 modules, each with its own state: /repo/core/src/a.ts, /repo/core/src/a.ts?force',
    ]);
  });
});

describe('real browser builds', () => {
  test('each browser demo holds one core copy and no server module or reference', async () => {
    const reports = await browserBundleReports();
    const labels = reports.map((r) => r.label);
    expect(labels).toContain('examples/vite');
    expect(labels).toContain('examples/vue');
    expect(labels).toContain('scripts/server-sample/page');
    for (const { label, report, error } of reports) {
      if (!report) throw new Error(`${label} failed its browser build: ${error}`);
      expect(bundleProblems(label, report)).toEqual([]);
      // A page renders with core. A worker may hold no engine at all.
      if (report.kind === 'main')
        expect(report.instances.get('@xlsx-editor.dev/core')).toHaveLength(1);
      else expect(report.instances.get('@xlsx-editor.dev/core')?.length ?? 0).toBeLessThan(2);
      expect(report.initialBytes).toBeGreaterThan(0);
    }
  }, 60_000);

  test('each negative control finds its fault', async () => {
    expect(await negativeControlProblems()).toEqual([]);
  }, 60_000);
});
