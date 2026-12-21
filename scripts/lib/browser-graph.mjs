// Records and reads the module graph of a real browser build, so a check can refuse a package in
// a browser bundle and count the engine copies in it. `scripts/check-server-boundaries.mjs` uses
// it for `@xlsx-editor.dev/server`. Another package boundary can pass its own predicates.
//
// The check reads the module graph, not only the emitted chunks. A bundler can drop a module
// that a lazy import reaches when nothing uses its exports, so a chunk list can miss an import
// that a later change makes live. The graph keeps every module that the build resolved.
import { existsSync, readFileSync, realpathSync } from 'node:fs';
import { dirname, join, relative, sep } from 'node:path';

/**
 * A recorder of browser builds. Pass `main` to `plugins` and `worker` to `worker.plugins` of a
 * Vite config. Each finished bundle, of the page or of a worker, adds one record to `builds`.
 */
export function browserGraphRecorder() {
  const builds = [];
  const plugin = (kind) => ({
    name: `xlsx-browser-graph-${kind}`,
    enforce: 'post',
    generateBundle(_options, bundle) {
      const modules = new Map();
      for (const id of this.getModuleIds()) {
        const info = this.getModuleInfo(id);
        if (!info) continue;
        modules.set(id, {
          isEntry: info.isEntry === true,
          imported: [...(info.importedIds ?? [])],
          dynamic: [...(info.dynamicallyImportedIds ?? [])],
        });
      }
      const chunks = [];
      const assets = [];
      for (const item of Object.values(bundle)) {
        if (item.type === 'chunk')
          chunks.push({
            fileName: item.fileName,
            code: item.code,
            isEntry: item.isEntry === true,
            imports: [...item.imports],
            dynamicImports: [...item.dynamicImports],
          });
        // A bundler can emit code as bytes, as a worker bundle often is, so read every asset.
        else
          assets.push({
            fileName: item.fileName,
            source:
              typeof item.source === 'string'
                ? item.source
                : Buffer.from(item.source ?? '').toString('utf8'),
          });
      }
      builds.push({ kind, modules, chunks, assets });
    },
  });
  return { main: plugin('main'), worker: () => [plugin('worker')], builds };
}

/** The file path of a module id, without a virtual prefix or a query. */
export function modulePath(id) {
  return id.replace(/^\0+/, '').replace(/[?#].*$/, '');
}

/**
 * Which modules each entry reaches by static imports alone (`initial`), and which only through
 * a lazy import (`deferred`), with the parent of each module on the first path found. A module
 * that no entry reaches counts as deferred: the build resolved it, so a later change can load it.
 */
export function moduleReach(modules) {
  const reach = new Map();
  const parent = new Map();
  const visit = (seeds, kind) => {
    const queue = [...seeds];
    for (const id of queue) {
      const node = modules.get(id);
      if (!node) continue;
      const next = kind === 'initial' ? node.imported : [...node.imported, ...node.dynamic];
      for (const child of next) {
        if (reach.has(child)) continue;
        reach.set(child, kind);
        parent.set(child, id);
        queue.push(child);
      }
    }
  };
  const entries = [...modules].filter(([, node]) => node.isEntry).map(([id]) => id);
  for (const id of entries) reach.set(id, 'initial');
  visit(entries, 'initial');
  visit([...reach.keys()], 'deferred');
  for (const id of modules.keys()) if (!reach.has(id)) reach.set(id, 'deferred');
  const chainTo = (id) => {
    const chain = [id];
    for (let at = parent.get(id); at !== undefined; at = parent.get(at)) chain.unshift(at);
    return chain;
  };
  return { reach, chainTo };
}

/** The chunks that each entry chunk loads by static imports (`initial`), and the rest. */
export function chunkReach(chunks) {
  const byName = new Map(chunks.map((chunk) => [chunk.fileName, chunk]));
  const initial = new Set();
  const queue = chunks.filter((chunk) => chunk.isEntry).map((chunk) => chunk.fileName);
  for (const name of queue) {
    if (initial.has(name)) continue;
    initial.add(name);
    queue.push(...(byName.get(name)?.imports ?? []));
  }
  return (fileName) => (initial.has(fileName) ? 'initial' : 'deferred');
}

/**
 * The installed package that holds `path`: the nearest `package.json` above it, by real path.
 * Returns null for a virtual module or a file outside any package.
 */
export function packageOfPath(path, cache = new Map()) {
  if (!path.startsWith(sep) && !/^[A-Za-z]:[\\/]/.test(path)) return null;
  let dir = dirname(path);
  const seen = [];
  while (dir !== dirname(dir)) {
    if (cache.has(dir)) break;
    seen.push(dir);
    const manifest = join(dir, 'package.json');
    if (existsSync(manifest)) {
      const { name } = JSON.parse(readFileSync(manifest, 'utf8'));
      const found = typeof name === 'string' ? { name, root: realpathSync(dir) } : null;
      if (found) {
        for (const at of seen) cache.set(at, found);
        return found;
      }
    }
    dir = dirname(dir);
  }
  const found = cache.get(dir) ?? null;
  for (const at of seen) cache.set(at, found);
  return found;
}

/**
 * Read one recorded build.
 *
 * - `forbiddenModule(id)` names a module or request that must not be in the graph. The reader
 *   asks it for the module id and for the canonical (real) path of the file, so a symlink
 *   outside `node_modules` with `preserveSymlinks` cannot hide a module.
 * - `forbiddenPackages` names packages that must not be in the graph. A module is in a package
 *   when the nearest `package.json` above its path or its real path has that `name`, wherever
 *   the copy is, so a renamed folder or an alias cannot hide it.
 *   Each forbidden module is reported with its reach and the import chain from an entry.
 * - `forbiddenReference` is a pattern that must not occur in an emitted chunk or asset, so an
 *   import that the build left external, or a worker bundle emitted as bytes, is still found.
 * - `instancesOf` names packages that must resolve to one copy. A copy is a package root and
 *   its first folder (`src` or `dist`), so a source alias and a built copy count as two. A file
 *   at the package root counts as the root itself. Two module ids for one canonical code file
 *   of such a package, such as `a.ts` and `a.ts?force`, are two instances of its state too:
 *   the report lists them in `duplicates`.
 * - `packageOf(path)` finds the package of a module path. The default reads the disk.
 * - `canonical(path)` gives the real path of a file. The default reads the disk.
 */
export function analyzeBrowserBuild(
  build,
  {
    forbiddenModule,
    forbiddenPackages = [],
    forbiddenReference,
    instancesOf = [],
    packageOf = packageOfPath,
    canonical = realpathOr,
  } = {}
) {
  const { reach, chainTo } = moduleReach(build.modules);
  const cache = new Map();
  const blockedNames = new Set(forbiddenPackages);
  const resolved = new Map();
  const resolveModule = (path) => {
    if (!resolved.has(path)) {
      const real = canonical(path);
      // A linked source directory may inherit the package name of the host at the link.
      // Use the canonical owner first and keep both names for the exclusion check.
      const owners = [packageOf(real, cache)];
      if (real !== path) owners.push(packageOf(path, cache));
      resolved.set(path, { real, owners: owners.filter(Boolean) });
    }
    return resolved.get(path);
  };
  const isForbidden = (id) => {
    const { real, owners } = resolveModule(modulePath(id));
    if (forbiddenModule && (forbiddenModule(id) || forbiddenModule(real))) return true;
    return owners.some((owner) => blockedNames.has(owner.name));
  };
  const modules = [];
  for (const id of build.modules.keys())
    if (isForbidden(id)) modules.push({ id, reach: reach.get(id), chain: chainTo(id) });
  // An import that no plugin resolved has no module of its own: it is an edge only. A lazy edge
  // is deferred, and a static edge has the reach of the module that imports it.
  for (const [from, node] of build.modules)
    for (const [id, lazy] of [
      ...node.imported.map((i) => [i, false]),
      ...node.dynamic.map((i) => [i, true]),
    ])
      if (!build.modules.has(id) && isForbidden(id) && !modules.some((m) => m.id === id))
        modules.push({
          id,
          reach: lazy ? 'deferred' : reach.get(from),
          chain: [...chainTo(from), id],
        });

  const chunkKind = chunkReach(build.chunks);
  const references = [];
  if (forbiddenReference) {
    for (const chunk of build.chunks)
      if (forbiddenReference.test(chunk.code))
        references.push({ file: chunk.fileName, reach: chunkKind(chunk.fileName) });
    for (const asset of build.assets)
      if (forbiddenReference.test(asset.source))
        references.push({ file: asset.fileName, reach: 'asset' });
  }

  // A Map: a package name from the disk is never an object key.
  const instances = new Map(instancesOf.map((name) => [name, new Set()]));
  const idsByFile = new Map();
  for (const id of build.modules.keys()) {
    const { real, owners } = resolveModule(modulePath(id));
    const owner = owners.find((candidate) => instances.has(candidate.name));
    if (!owner) continue;
    const parts = relative(owner.root, real).split(/[\\/]/);
    instances.get(owner.name).add(parts.length > 1 ? `${owner.root}${sep}${parts[0]}` : owner.root);
    // Only code that runs holds module state. A stylesheet, an asset, or a query that supplies
    // the file as data or as a worker URL (`?raw`, `?url`, `?worker`) runs nothing
    // in this realm.
    if (!/\.[cm]?[jt]sx?$/.test(real) || suppliesData(id)) continue;
    const key = `${owner.name}\0${real}`;
    if (!idsByFile.has(key)) idsByFile.set(key, { package: owner.name, file: real, ids: [] });
    idsByFile.get(key).ids.push(id);
  }
  const duplicates = [...idsByFile.values()]
    .filter((entry) => entry.ids.length > 1)
    .map((entry) => ({ ...entry, ids: entry.ids.sort() }));

  let initialBytes = 0;
  let deferredBytes = 0;
  for (const chunk of build.chunks) {
    const bytes = Buffer.byteLength(chunk.code);
    if (chunkKind(chunk.fileName) === 'initial') initialBytes += bytes;
    else deferredBytes += bytes;
  }
  return {
    kind: build.kind,
    modules,
    references,
    instances: new Map([...instances].map(([name, copies]) => [name, [...copies].sort()])),
    duplicates,
    initialBytes,
    deferredBytes,
    chunks: build.chunks.length,
    deferredChunks: build.chunks.filter((c) => chunkKind(c.fileName) === 'deferred').length,
  };
}

const DATA_QUERIES = new Set(['raw', 'url', 'worker', 'sharedworker']);

/** A module id whose query makes the bundler supply the file as data, not run it. */
export function suppliesData(id) {
  // The loader looks for literal flags. Decoding keys or dropping their values would
  // hide executable variants such as "?%75rl" or "?worker=none".
  const start = id.indexOf('?');
  if (start < 0 || id.slice(0, start).includes('#')) return false;
  return id
    .slice(start + 1)
    .split('&')
    .some((flag) => DATA_QUERIES.has(flag));
}

function realpathOr(path) {
  try {
    return realpathSync(path);
  } catch {
    return path;
  }
}
