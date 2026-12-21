// The demo builds of the response observer and the build comparison (change
// `workbook-action-performance`, tasks 5.5 and 5.7). Each adapter demo builds twice from the
// workspace sources with the demo's own Vite configuration:
// - `production`: `__XLSX_SHIPPING__` is `true`, as in the package build, so the minifier removes
//   the development work counters (`packages/core/src/store/work-probe.ts`).
// - `instrumented`: `__XLSX_SHIPPING__` is `undefined`, so the counters stay, as in the tests.
// Each build goes to its own new temporary folder, which `Resources` removes. A preview server
// serves it on a port that the caller gives.
//
// No ECMA-376 subclause applies: this file builds and serves the demo.

import { existsSync, readdirSync, readFileSync, statSync } from 'node:fs';
import { createServer as createNetServer } from 'node:net';
import { join, relative } from 'node:path';
import { gzipSync } from 'node:zlib';
import { build, preview, type PreviewServer } from 'vite';
import { workCounterNames } from '../../../packages/core/src/store/work-probe.ts';

import type { AdapterName, BuildProfile } from './names.ts';

const ROOT = join(import.meta.dir, '../../..');

/** The Vite configuration of each adapter demo. */
const CONFIG: Readonly<Record<AdapterName, string>> = {
  react: join(ROOT, 'examples/vite/vite.config.ts'),
  vue: join(ROOT, 'examples/vue/vite.config.ts'),
};

/** The ports that the user's demo servers use: never taken by a check. */
export const RESERVED_PORTS: readonly number[] = [5180, 5181, 5182];

/** The time one demo build may take in its own process. */
const BUILD_MS = 180_000;

/**
 * Builds the demo of `adapter` in `profile` into `outDir`, in a child process: the build tool
 * holds about 1 GiB while it runs, and a child gives it back when it exits.
 */
export async function buildDemo(
  adapter: AdapterName,
  profile: BuildProfile,
  outDir: string
): Promise<void> {
  // The tool output can hold local paths: it is dropped, and the error names only the step.
  // Run `bun scripts/bench/action-response/build-child.ts <adapter> <profile> <dir>` to see it.
  const child = Bun.spawn(
    [process.execPath, join(import.meta.dir, 'build-child.ts'), adapter, profile, outDir],
    { cwd: ROOT, stdout: 'ignore', stderr: 'ignore' }
  );
  const timer = setTimeout(() => child.kill('SIGKILL'), BUILD_MS);
  const code = await child.exited;
  clearTimeout(timer);
  if (code !== 0) throw new Error(`the ${adapter} ${profile} build failed with status ${code}`);
  if (!existsSync(join(outDir, 'index.html')))
    throw new Error(`the ${adapter} ${profile} build wrote no page`);
}

/** Builds the demo in this process. `build-child.ts` calls it. */
export async function buildInProcess(
  adapter: AdapterName,
  profile: BuildProfile,
  outDir: string
): Promise<void> {
  await build({
    configFile: CONFIG[adapter],
    logLevel: 'error',
    mode: 'production',
    define: { __XLSX_SHIPPING__: profile === 'production' ? 'true' : 'undefined' },
    build: { outDir, emptyOutDir: true, reportCompressedSize: false },
  });
}

/** One script file of a build. */
export interface ScriptFile {
  /** The path under the build folder, with no folder outside it. */
  readonly file: string;
  readonly bytes: number;
  readonly gzipBytes: number;
  /** False for the entry script and its preloads, true for a chunk that loads later. */
  readonly lazy: boolean;
}

/** What a build ships, and the work counter names that it holds. */
export interface BuildInventory {
  readonly scripts: readonly ScriptFile[];
  readonly initialBytes: number;
  readonly lazyBytes: number;
  readonly initialGzipBytes: number;
  readonly lazyGzipBytes: number;
  /** The work counter names found in any script: none may ship in production. */
  readonly counterNames: readonly string[];
  /** The number of counter names searched for: an empty list is not a check. */
  readonly searched: number;
  /** False when the scan met a link or passed its bounds: the inventory is then a gap. */
  readonly complete: boolean;
}

/** The bounds of one script scan. Past them, the scan stops and reports itself incomplete. */
export const SCAN_LIMITS = Object.freeze({ files: 4096, depth: 32 });

/** The script extensions that a build or a package can emit. */
const SCRIPT = /\.(?:js|mjs|cjs)$/;

/**
 * Every emitted script under `dir`, at any depth up to the bounds. A link is never followed: it
 * makes the scan incomplete, as does a folder past the depth bound or a file past the count.
 */
export function listScripts(dir: string): {
  readonly files: readonly string[];
  readonly complete: boolean;
} {
  const out: string[] = [];
  let complete = existsSync(dir);
  const walk = (folder: string, depth: number) => {
    if (depth > SCAN_LIMITS.depth) {
      complete = false;
      return;
    }
    for (const entry of readdirSync(folder, { withFileTypes: true })) {
      const path = join(folder, entry.name);
      if (entry.isSymbolicLink()) complete = false;
      else if (entry.isDirectory()) walk(path, depth + 1);
      else if (entry.isFile() && SCRIPT.test(entry.name)) {
        if (out.length >= SCAN_LIMITS.files) {
          complete = false;
          return;
        }
        out.push(path);
      }
    }
  };
  if (complete) walk(dir, 0);
  return { files: out.sort(), complete };
}

/**
 * The inventory of the build in `dir`. The entry script and the `modulepreload` links of
 * `index.html` are the initial scripts; each other script is a lazy chunk.
 */
export function inventoryOf(dir: string): BuildInventory {
  const html = readFileSync(join(dir, 'index.html'), 'utf8');
  const initial = new Set<string>();
  for (const m of html.matchAll(
    /<(?:script[^>]*\bsrc|link[^>]*rel="modulepreload"[^>]*\bhref)="\/?([^"]+\.(?:js|mjs|cjs))"/g
  ))
    initial.add(m[1]!.replace(/^.*?assets\//, 'assets/'));
  const names = workCounterNames();
  const found = new Set<string>();
  const scan = listScripts(dir);
  const scripts = scan.files.map((path) => {
    const body = readFileSync(path);
    const text = body.toString('utf8');
    for (const name of names) if (text.includes(name)) found.add(name);
    const file = relative(dir, path);
    return {
      file,
      bytes: statSync(path).size,
      gzipBytes: gzipSync(body).length,
      lazy: !initial.has(file),
    };
  });
  const sum = (lazy: boolean, key: 'bytes' | 'gzipBytes') =>
    scripts.filter((s) => s.lazy === lazy).reduce((n, s) => n + s[key], 0);
  return {
    scripts,
    initialBytes: sum(false, 'bytes'),
    lazyBytes: sum(true, 'bytes'),
    initialGzipBytes: sum(false, 'gzipBytes'),
    lazyGzipBytes: sum(true, 'gzipBytes'),
    counterNames: [...found].sort(),
    complete: scan.complete,
    searched: names.length,
  };
}

/** Whether `port` on the loopback address is free now. */
export function portFree(port: number): Promise<boolean> {
  return new Promise((resolve) => {
    const probe = createNetServer();
    probe.once('error', () => resolve(false));
    probe.listen(port, '127.0.0.1', () => probe.close(() => resolve(true)));
  });
}

/** A served build: its address and its stop. */
export interface Served {
  readonly url: string;
  readonly close: () => Promise<void>;
}

/** Serves the build in `outDir` on `port`. Refuses a reserved or taken port before it starts. */
export async function serveBuild(
  adapter: AdapterName,
  outDir: string,
  port: number
): Promise<Served> {
  if (RESERVED_PORTS.includes(port))
    throw new Error(`port ${port} is reserved for the demo servers`);
  if (!(await portFree(port))) throw new Error(`port ${port} is taken`);
  const server: PreviewServer = await preview({
    configFile: CONFIG[adapter],
    logLevel: 'error',
    build: { outDir },
    preview: { port, strictPort: true, host: '127.0.0.1', open: false },
  });
  return { url: `http://127.0.0.1:${port}/`, close: () => server.close() };
}
