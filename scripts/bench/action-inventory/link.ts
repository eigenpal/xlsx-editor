// Link the facts of every file into one inventory: resolve imports, re-exports, namespace and
// alias paths across files, follow helpers and thin wrappers to registered readers, expand key
// rules through lookup tables and binding helpers, and attach each slot route to the case
// clauses that handle it. The linker reads facts only.

import type { EventFact } from './event-facts.ts';
import type { FileFacts, RefFact, SharedFlow, UnitFact } from './facts.ts';
import { simplify, type Literal, type RowValue, type TableRowFact } from './key-facts.ts';
import { sha256 } from './redact.ts';
import { DEFAULT_READERS } from './readers.ts';
import { MANIFEST_PATH, manifestMembers, PARITY_PATH, parityMembers } from './registry.ts';
import type {
  Adapter,
  ConsumerSite,
  DynamicSite,
  InventoryWarning,
  ReaderSpec,
  ReaderSummary,
  Resolution,
  RouteEntry,
  SubjectState,
} from './types.ts';

export interface LinkOptions {
  /** The reader registry. Defaults to `DEFAULT_READERS`. */
  readonly readers?: readonly ReaderSpec[];
  /** The states that each route source requires. Defaults to `DEFAULT_ROUTE_STATES`. */
  readonly routeStates?: Partial<Record<RouteEntry['source'], readonly SubjectState[]>>;
}

/** The states that a route must verify in each adapter, by source. */
export const DEFAULT_ROUTE_STATES: Readonly<Record<RouteEntry['source'], readonly SubjectState[]>> =
  {
    toolbar: ['editable', 'read-only'],
    menu: ['editable', 'read-only'],
    key: ['editable', 'read-only'],
    ref: ['editable'],
    'editor-api': ['editable'],
    automation: ['editable'],
    pointer: ['editable', 'read-only'],
    clipboard: ['editable', 'read-only'],
    composition: ['editable', 'read-only'],
    lifecycle: ['active', 'disposed'],
  };

export interface Linked {
  readonly routes: RouteEntry[];
  readonly consumers: ConsumerSite[];
  readonly dynamic: DynamicSite[];
  readonly warnings: InventoryWarning[];
  readonly readers: ReaderSummary[];
}

const MAX_DEPTH = 6;

/** The adapters that run code of a package: core runs under both adapters for routes. */
function adaptersOf(pkg: string, route: boolean): Adapter[] {
  if (pkg === 'react' || pkg === 'vue') return [pkg];
  if (pkg === 'server') return ['server'];
  return route ? ['react', 'vue'] : ['core'];
}

interface Target {
  readonly file: string;
  readonly name: string;
  readonly via: Resolution;
}

class Graph {
  readonly files = new Map<string, FileFacts>();
  private readonly units = new Map<string, UnitFact>();
  private readonly tops = new Map<string, Set<string>>();
  private readonly memo = new Map<string, Target | null>();
  private readonly modules = new Map<string, string | null>();

  constructor(facts: readonly FileFacts[]) {
    for (const f of facts) {
      this.files.set(f.path, f);
      const tops = new Set<string>();
      for (const u of f.units) {
        this.units.set(`${f.path}#${u.name}`, u);
        tops.add(u.top);
      }
      this.tops.set(f.path, tops);
    }
  }

  unit(key: string): UnitFact | undefined {
    return this.units.get(key);
  }

  /** The analyzed file of a module specifier, or undefined for a dependency. */
  module(from: string, spec: string): string | undefined {
    const dir = from.slice(0, from.lastIndexOf('/'));
    const tag = spec.startsWith('.') ? `${dir}\0${spec}` : spec;
    const known = this.modules.get(tag);
    if (known !== undefined) return known ?? undefined;
    const found = this.findModule(from, spec);
    this.modules.set(tag, found ?? null);
    return found;
  }

  private findModule(from: string, spec: string): string | undefined {
    let base: string | undefined;
    const scoped = /^@xlsx-editor\.dev\/([a-z0-9-]+)(?:\/([a-z0-9-]+))?$/.exec(spec);
    if (scoped)
      base = scoped[2]
        ? `packages/${scoped[1]}/src/${scoped[2]}`
        : `packages/${scoped[1]}/src/index`;
    else if (spec === '@eigenpal/ooxml-core') base = 'packages/ooxml-core/src/index';
    else if (spec.startsWith('./') || spec.startsWith('../')) {
      const parts = from.split('/').slice(0, -1);
      for (const seg of spec.split('/')) {
        if (seg === '..') parts.pop();
        else if (seg !== '.') parts.push(seg);
      }
      base = parts.join('/');
    }
    if (base === undefined) return undefined;
    const stem = base.replace(/\.(m?js|tsx?|mts)$/, '');
    for (const c of [base, `${stem}.ts`, `${stem}.tsx`, `${stem}/index.ts`, `${stem}/index.tsx`])
      if (this.files.has(c)) return c;
    return undefined;
  }

  /** The declaration that a file exports under a name, through re-exports. `*` is a namespace. */
  exported(file: string, name: string, depth = 0, seen = new Set<string>()): Target | undefined {
    const f = this.files.get(file);
    const tag = `${file}#${name}`;
    if (!f || depth > MAX_DEPTH || seen.has(tag)) return undefined;
    seen.add(tag);
    for (const e of f.exports) {
      if (e.exported !== name) continue;
      if (e.local !== undefined) {
        const local = this.local(file, [e.local], depth + 1, seen);
        if (local) return local;
      } else if (e.specifier) {
        const target = this.module(file, e.specifier);
        if (!target) return undefined;
        if (e.imported === '*') return { file: target, name: '*', via: 're-export' };
        const t = this.exported(target, e.imported!, depth + 1, seen);
        return t && { ...t, via: 're-export' };
      }
    }
    if (name !== 'default')
      for (const e of f.exports)
        if (e.exported === '*' && e.specifier) {
          const target = this.module(file, e.specifier);
          const t = target && this.exported(target, name, depth + 1, seen);
          if (t) return { ...t, via: 're-export' };
        }
    return undefined;
  }

  /** The declaration that a module-scope path names inside a file. */
  local(file: string, path: readonly string[], depth = 0, seen?: Set<string>): Target | undefined {
    if (depth > 0) return this.localUncached(file, path, depth, seen ?? new Set());
    const tag = `${file}\0${path.join('\0')}`;
    const known = this.memo.get(tag);
    if (known !== undefined) return known ?? undefined;
    const found = this.localUncached(file, path, 0, new Set());
    this.memo.set(tag, found ?? null);
    return found;
  }

  private localUncached(
    file: string,
    path: readonly string[],
    depth: number,
    seen: Set<string>
  ): Target | undefined {
    const f = this.files.get(file);
    if (!f || depth > MAX_DEPTH || path.length === 0) return undefined;
    const [root, ...rest] = path;
    const alias = f.aliases.get(root!);
    if (alias) {
      const t = this.local(file, [...alias, ...rest], depth + 1, seen);
      return t && { ...t, via: t.via === 'direct' ? 'alias' : t.via };
    }
    const imp = f.imports.find((i) => i.local === root);
    if (imp) {
      const target = this.module(file, imp.specifier);
      if (!target) return undefined;
      if (imp.imported === '*') {
        if (rest.length !== 1) return undefined;
        const t = this.exported(target, rest[0]!, depth + 1, seen);
        return t && { ...t, via: t.via === 're-export' ? 're-export' : 'namespace' };
      }
      const t = this.exported(target, imp.imported, depth + 1, seen);
      if (!t) return undefined;
      if (t.name === '*') {
        if (rest.length !== 1) return undefined;
        const n = this.exported(t.file, rest[0]!, depth + 1, seen);
        return n && { ...n, via: 'namespace' };
      }
      if (rest.length > 0) return undefined;
      if (t.via === 're-export') return t;
      return { ...t, via: imp.local !== imp.imported ? 'import-alias' : 'direct' };
    }
    if (rest.length === 0 && this.tops.get(file)?.has(root!))
      return { file, name: root!, via: 'direct' };
    return undefined;
  }

  isExported(file: string, name: string): boolean {
    return this.files.get(file)?.exports.some((e) => e.local === name) ?? false;
  }
}

interface ReaderReach {
  readonly spec: ReaderSpec;
  /** Helper units between a caller and the reader, nearest first, as `path#unit`. */
  readonly via: readonly string[];
}

/** Link facts into routes, consumer sites, dynamic sites, warnings and reader summaries. */
export function link(facts: readonly FileFacts[], options: LinkOptions = {}): Linked {
  const g = new Graph(facts);
  const readers = options.readers ?? DEFAULT_READERS;
  const states = { ...DEFAULT_ROUTE_STATES, ...options.routeStates };
  const out: Linked = { routes: [], consumers: [], dynamic: [], warnings: [], readers: [] };
  consumersOf(g, readers, out);
  routesOf(g, states, out);
  for (const list of [out.routes, out.consumers, out.dynamic, out.warnings] as { id: string }[][])
    list.sort((a, b) => (a.id < b.id ? -1 : a.id > b.id ? 1 : 0));
  return out;
}

function consumersOf(g: Graph, readers: readonly ReaderSpec[], out: Linked): void {
  const reach = new Map<string, ReaderReach[]>();
  const members = new Map<string, ReaderSpec>();
  const found = new Map<string, boolean>();
  for (const spec of readers) {
    if (spec.target.startsWith('.')) {
      members.set(spec.target.slice(1), spec);
      found.set(spec.id, true);
      continue;
    }
    const [file, name] = spec.target.split('#') as [string, string];
    const has = g.files.get(file)?.units.some((u) => u.top === name) ?? false;
    found.set(spec.id, has);
    if (has) reach.set(`${file}#${name}`, [{ spec, via: [] }]);
  }
  // Helpers: a same-file function that is not exported, or a thin wrapper anywhere, passes on
  // the readers that it calls to its own callers. Bounded rounds keep a cycle finite.
  for (let round = 0; round < MAX_DEPTH; round += 1) {
    let grew = false;
    for (const f of g.files.values())
      for (const u of f.units) {
        if (!u.fn || u.name !== u.top || (g.isExported(f.path, u.top) && !u.thin)) continue;
        const self = `${f.path}#${u.top}`;
        const known = reach.get(self) ?? [];
        for (const ref of u.refs) {
          if (ref.form !== 'call') continue;
          const t = g.local(f.path, ref.path);
          const key = t && `${t.file}#${t.name}`;
          if (!key || key === self) continue;
          for (const r of reach.get(key) ?? []) {
            if (r.via.includes(self) || known.length >= 8) continue;
            if (known.some((k) => k.spec.id === r.spec.id)) continue;
            known.push({ spec: r.spec, via: [self, ...r.via] });
            grew = true;
          }
        }
        if (known.length > 0) reach.set(self, known);
      }
    if (!grew) break;
  }
  // Selectors: an exported function of one package that reads passes the reader on to callers
  // in another package, such as an adapter hook over a core selector. Inside its own package an
  // exported function is a consumer only, which keeps the sites bounded.
  const selectors = new Map<string, ReaderReach[]>();
  for (let round = 0; round < 2; round += 1)
    for (const f of g.files.values())
      for (const u of f.units) {
        if (!u.fn || u.name !== u.top || !g.isExported(f.path, u.top)) continue;
        const self = `${f.path}#${u.top}`;
        if (reach.has(self)) continue;
        const known = selectors.get(self) ?? [];
        for (const ref of u.refs) {
          if (ref.form !== 'call') continue;
          const t = g.local(f.path, ref.path);
          const key = t && `${t.file}#${t.name}`;
          if (!key || key === self) continue;
          for (const r of reach.get(key) ?? selectors.get(key) ?? []) {
            if (
              r.via.includes(self) ||
              known.length >= 8 ||
              known.some((k) => k.spec.id === r.spec.id)
            )
              continue;
            known.push({ spec: r.spec, via: [self, ...r.via] });
          }
        }
        if (known.length > 0) selectors.set(self, known);
      }
  const pkgOf = (file: string): string => g.files.get(file)?.pkg ?? '';
  const sites = new Map<string, number>();
  for (const f of g.files.values()) {
    // Ordinals count per file and unit name, not per unit: every top-level statement of the
    // module body is its own `<module>` unit, and a getter and setter pair shares a name. The
    // first unit of a name keeps the IDs that it has alone; a later unit continues the count.
    const ordinals = new Map<string, number>();
    const next = (key: string): number => {
      const n = (ordinals.get(key) ?? 0) + 1;
      ordinals.set(key, n);
      return n;
    };
    for (const u of f.units) {
      const self = `${f.path}#${u.top}`;
      const add = (spec: ReaderSpec, resolution: Resolution, via: readonly string[]): void => {
        const n = next(`reader\0${u.name}\0${spec.id}`);
        sites.set(spec.id, (sites.get(spec.id) ?? 0) + 1);
        const helperDigests = via.map((v) => g.unit(v)?.digest ?? 'absent');
        const adapters = adaptersOf(f.pkg, false);
        const lifecycle: SubjectState[] =
          spec.kind === 'subscription'
            ? ['active', 'inactive', 'reopened', 'disposed']
            : adapters.includes('react') || adapters.includes('vue')
              ? ['active', 'inactive']
              : ['active'];
        out.consumers.push({
          id: `consumer:${f.path}#${u.name}:${spec.id}:${n}`,
          reader: spec.id,
          kind: spec.kind,
          site: `${f.path}#${u.name}`,
          resolution,
          via,
          owner: spec.owner,
          adapters,
          states: lifecycle,
          fingerprint: sha256([u.digest, ...helperDigests, spec.target].join('|')),
        });
      };
      for (const ref of u.refs) {
        if (ref.form === 'dynamic') {
          const dyn = next(`dynamic\0${u.name}`);
          out.dynamic.push({
            id: `dynamic:${f.path}#${u.name}:${ref.dynamic}:${dyn}`,
            form: ref.dynamic,
            site: `${f.path}#${u.name}`,
            adapters: adaptersOf(f.pkg, false),
            fingerprint: u.digest,
          });
          continue;
        }
        if (ref.form === 'member-call') {
          const spec = members.get(ref.member);
          if (spec) add(spec, 'member-name', []);
          continue;
        }
        const t = g.local(f.path, ref.path);
        const key = t && `${t.file}#${t.name}`;
        if (!key || key === self) continue;
        const reached =
          reach.get(key) ?? (pkgOf(t!.file) !== f.pkg ? selectors.get(key) : undefined) ?? [];
        for (const r of reached) add(r.spec, resolutionOf(ref, t!, r), r.via);
      }
      if (u.enumerations > 0) {
        const w = next(`warning\0${u.name}`);
        out.warnings.push({
          id: `warning:enumeration-in-frequent-handler:${f.path}#${u.name}${w === 1 ? '' : `#${w}`}`,
          code: 'enumeration-in-frequent-handler',
          site: `${f.path}#${u.name}`,
          fingerprint: u.digest,
        });
      }
    }
  }
  for (const spec of readers) {
    const n = sites.get(spec.id) ?? 0;
    out.readers.push({
      id: spec.id,
      owner: spec.owner,
      kind: spec.kind,
      found: found.get(spec.id) ?? false,
      sites: n,
      inactive: n === 0,
    });
  }
}

/** An analyzed unit that a route depends on, as `path#unit`, with its body digest. */
interface Dependency {
  readonly symbol: string;
  readonly digest: string;
}

/**
 * The units that start at the given `path#unit` keys, with the same-file functions that they
 * call and do not export, transitively. Sorted by symbol. A unit absent from the tree is left out.
 * The walk stays inside each unit's own file, so a change in an unrelated module keeps the
 * fingerprints that depend on it stable, and the visited set keeps a cycle finite.
 */
function dependencyUnits(g: Graph, keys: Iterable<string>): Dependency[] {
  const found = new Map<string, string>();
  const visit = (key: string): void => {
    if (found.has(key)) return;
    const unit = g.unit(key);
    if (!unit) return;
    found.set(key, unit.digest);
    const file = key.slice(0, key.indexOf('#'));
    for (const ref of unit.refs) {
      if (ref.form !== 'call') continue;
      const t = g.local(file, ref.path);
      if (!t || t.name === '*' || t.file !== file || g.isExported(file, t.name)) continue;
      visit(`${t.file}#${t.name}`);
    }
  };
  for (const key of keys) visit(key);
  return [...found.entries()]
    .sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0))
    .map(([symbol, digest]) => ({ symbol, digest }));
}

/** The units that module-scope paths name from a file, with their same-file private callees. */
function dependenciesOf(
  g: Graph,
  file: string,
  paths: readonly (readonly string[])[]
): Dependency[] {
  const keys: string[] = [];
  for (const p of paths) {
    const t = g.local(file, p);
    if (t && t.name !== '*') keys.push(`${t.file}#${t.name}`);
  }
  return dependencyUnits(g, keys);
}

/**
 * The class units that implement each entry interface, as `path#Class`. The facts hold no
 * `implements` clause, so a class counts when it declares every member of the interface: a
 * class that implements the interface must. A partial match, such as a class that shares a few
 * member names, never counts.
 */
function entryImplementations(g: Graph): Map<string, string[]> {
  const members = new Map<string, Set<string>>();
  for (const f of g.files.values())
    for (const m of f.members) {
      const set = members.get(m.iface) ?? new Set<string>();
      members.set(m.iface, set.add(m.member));
    }
  const classes = new Map<string, Set<string>>();
  for (const f of g.files.values())
    for (const u of f.units) {
      if (u.name === u.top || !u.name.startsWith(`${u.top}.`)) continue;
      const key = `${f.path}#${u.top}`;
      const set = classes.get(key) ?? new Set<string>();
      classes.set(key, set.add(u.name.slice(u.top.length + 1)));
    }
  const out = new Map<string, string[]>();
  for (const [iface, wanted] of members) {
    const impl = [...classes]
      .filter(([, have]) => [...wanted].every((m) => have.has(m)))
      .map(([key]) => key)
      .sort();
    out.set(iface, impl);
  }
  return out;
}

function resolutionOf(ref: RefFact, t: Target, r: ReaderReach): Resolution {
  if (ref.form === 'reference') return 'stored-callback';
  if (r.via.length > 0) return 'helper';
  if (ref.form === 'call' && ref.aliased) return 'alias';
  if (ref.form === 'call' && ref.bracket) return 'bracket';
  return t.via;
}

function routesOf(
  g: Graph,
  states: Readonly<Record<RouteEntry['source'], readonly SubjectState[]>>,
  out: Linked
): void {
  const ids = new Map<string, number>();
  const push = (r: Omit<RouteEntry, 'id'> & { id: string }): void => {
    const n = (ids.get(r.id) ?? 0) + 1;
    ids.set(r.id, n);
    out.routes.push(n === 1 ? r : { ...r, id: `${r.id}#${n}` });
  };
  const slots = new Set<string>();
  for (const f of g.files.values()) for (const s of f.chromeSlots) slots.add(s.slot);
  const implementations = entryImplementations(g);
  for (const f of g.files.values()) {
    for (const s of f.chromeSlots) {
      const h = slotHandlers(g, s.slot, slots);
      push({
        id: `toolbar:${s.slot}`,
        source: 'toolbar',
        action: `slot:${s.slot}`,
        binding: s.slot,
        context: 'toolbar',
        when: [],
        owner: `${f.path}#${s.registry}`,
        handlers: h.symbols,
        adapters: ['react', 'vue'],
        states: states.toolbar,
        fingerprint: sha256([s.digest, ...h.digests].join('|')),
      });
    }
    for (const m of f.menuEntries) {
      const context = m.container === m.unit ? m.unit : `${m.unit}/${m.container}`;
      const h = slotHandlers(g, m.slot, slots);
      push({
        id: `menu:${context}:${m.slot}`,
        source: 'menu',
        action: `slot:${m.slot}`,
        binding: m.chord ?? 'row',
        context: `menu/${context}`,
        when: [],
        owner: `${f.path}#${m.unit}`,
        handlers: h.symbols,
        adapters: adaptersOf(f.pkg, true),
        states: states.menu,
        fingerprint: sha256([m.digest, ...h.digests].join('|')),
      });
    }
    for (const m of f.members) {
      // The declaration, and the method of each implementing class with its private helpers.
      const deps = dependencyUnits(
        g,
        (implementations.get(m.iface) ?? []).map((cls) => `${cls}.${m.member}`)
      );
      push({
        id: `editor-api:${m.iface}#${m.member}`,
        source: 'editor-api',
        action: `${m.iface}#${m.member}`,
        binding: m.member,
        context: m.iface,
        when: [],
        owner: `${f.path}#${m.iface}`,
        handlers: deps.map((d) => d.symbol),
        adapters: ['core'],
        states: states['editor-api'],
        fingerprint:
          deps.length === 0 ? m.digest : sha256([m.digest, ...deps.map((d) => d.digest)].join('|')),
      });
    }
    keyRoutes(g, f, states.key, push, out);
    eventRoutes(g, f, states, push, out);
    dataRoutes(f, states, push);
  }
}

/** The case clauses that handle a slot, else the prefix clauses, else the dispatchers. */
function slotHandlers(
  g: Graph,
  slot: string,
  slots: ReadonlySet<string>
): { symbols: string[]; digests: string[] } {
  const symbols = new Set<string>();
  const digests: string[] = [];
  // A clause runs inside the shared flow of its dispatcher (`SharedFlow`): an early return or a
  // guard before the switch reaches the slot, and so do the helpers that the flow calls.
  const take = (
    f: FileFacts,
    unit: string,
    digest: string,
    helpers: readonly string[],
    shared?: SharedFlow
  ): void => {
    symbols.add(`${f.path}#${unit}`);
    digests.push(digest);
    if (shared) digests.push(shared.digest);
    for (const h of [...new Set([...helpers, ...(shared?.helpers ?? [])])].sort()) {
      symbols.add(`${f.path}#${h}`);
      digests.push(g.unit(`${f.path}#${h}`)?.digest ?? 'absent');
    }
  };
  for (const f of g.files.values())
    for (const c of f.cases) if (c.literal === slot) take(f, c.unit, c.digest, c.helpers, c.shared);
  if (symbols.size === 0)
    for (const f of g.files.values())
      for (const p of f.prefixes)
        if (slot.startsWith(p.prefix)) take(f, p.unit, p.digest, p.helpers, p.shared);
  if (symbols.size === 0)
    for (const f of g.files.values())
      for (const unit of new Set(f.cases.filter((c) => slots.has(c.literal)).map((c) => c.unit)))
        take(f, unit, g.unit(`${f.path}#${unit}`)?.digest ?? 'absent', []);
  return { symbols: [...symbols].sort(), digests };
}

/**
 * Routes from the data files: adapter ref members and automation members. The bounded readers
 * of `registry.ts` never truncate a list. A list over the limit, an entry of another shape or a
 * file that does not parse yields no route for that entry and a gap that makes the inventory
 * incomplete (`registrySkips`).
 */
function dataRoutes(
  f: FileFacts,
  states: Readonly<Record<RouteEntry['source'], readonly SubjectState[]>>,
  push: (r: RouteEntry) => void
): void {
  if (f.path === PARITY_PATH)
    for (const { member, deferred } of parityMembers(f.json).members)
      push({
        id: `ref:${member}`,
        source: 'ref',
        action: `ref.${member}`,
        binding: member,
        context: 'ref',
        when: [],
        owner: `${f.path}#ref`,
        handlers: [],
        adapters: deferred ? ['react'] : ['react', 'vue'],
        states: states.ref,
        fingerprint: sha256(`ref|${member}|${deferred}`),
      });
  if (f.path === MANIFEST_PATH)
    for (const { name: n, namespace } of manifestMembers(f.json).members)
      push({
        id: `automation:${n}`,
        source: 'automation',
        action: `automation.${n}`,
        binding: n,
        context: namespace,
        when: [],
        owner: `${f.path}#symbols`,
        handlers: [],
        adapters: ['server', 'browser'],
        states: states.automation,
        // A changed namespace changes the member's runtime context, so it changes the
        // fingerprint. The default namespace keeps the fingerprint that it had before.
        fingerprint: sha256(
          namespace === 'workbook' ? `automation|${n}` : `automation|${n}|${namespace}`
        ),
      });
}

interface Expanded {
  readonly term: Literal[];
  readonly binds: Map<string, string>;
  readonly digests: string[];
}

/** Expand table and helper result atoms into plain key terms, with the values they bind. */
function expand(g: Graph, file: string, start: Expanded, depth = 0): Expanded[] {
  if (depth > MAX_DEPTH) return [];
  const table = start.term.find((l) => l.a.t === 'table' && !l.neg);
  if (table && table.a.t === 'table') {
    const tablePath = table.a.path;
    const t = g.local(file, tablePath);
    const obj = t && g.files.get(t.file)?.objects.get(t.name);
    const rest = start.term.filter((l) => l !== table);
    if (!obj) return expand(g, file, { ...start, term: rest }, depth + 1);
    return obj.entries.flatMap((e) => {
      const term = simplify([...rest, { a: { t: 'key', v: keyLabel(e.key) }, neg: false }]);
      if (!term) return [];
      const binds = new Map(start.binds).set(`table:${tablePath.join('.')}`, e.value ?? '_');
      return expand(g, file, { term, binds, digests: [...start.digests, obj.digest] }, depth + 1);
    });
  }
  const result = start.term.find((l) => l.a.t === 'result' && !l.neg);
  if (result && result.a.t === 'result') {
    const pathKey = result.a.path.join('.');
    const same = start.term.filter((l) => l.a.t === 'result' && l.a.path.join('.') === pathKey);
    const rest = start.term.filter((l) => !same.includes(l));
    const wanted = same
      .filter((l) => !l.neg && (l.a as { v: string | null }).v !== null)
      .map((l) => (l.a as { v: string }).v);
    const unwanted = same.filter((l) => l.neg).map((l) => (l.a as { v: string | null }).v);
    const rows = tableRows(g, file, result.a.path, 0);
    if (!rows) {
      // A helper that returns no literals, such as a boolean test: its body is still a dependency.
      const deps = dependenciesOf(g, file, [result.a.path]).map((d) => d.digest);
      return expand(
        g,
        file,
        { ...start, term: rest, digests: [...start.digests, ...deps] },
        depth + 1
      );
    }
    return rows.rows.flatMap((r) => {
      if (!('lit' in r.value)) return [];
      const v = r.value.lit;
      if (wanted.some((w) => w !== v) || unwanted.includes(v) || unwanted.includes(null)) return [];
      return r.terms.flatMap((rt) => {
        const term = simplify([...rest, ...rt]);
        if (!term) return [];
        const binds = new Map(start.binds).set(`result:${pathKey}`, v);
        return expand(
          g,
          file,
          { term, binds, digests: [...start.digests, ...rows.digests] },
          depth + 1
        );
      });
    });
  }
  return [start];
}

const keyLabel = (k: string): string => ([...k].length === 1 ? k.toUpperCase() : k);

/** The literal rows of a binding table, with forwarded tables expanded. */
function tableRows(
  g: Graph,
  file: string,
  path: readonly string[],
  depth: number
): { rows: TableRowFact[]; digests: string[] } | undefined {
  if (depth > 3) return undefined;
  const t = g.local(file, path);
  const table = t && g.files.get(t.file)?.tables.get(t.name);
  if (!t || !table) return undefined;
  const rows: TableRowFact[] = [];
  const digests = [table.digest];
  for (const r of table.rows) {
    if (!('forward' in r.value)) {
      rows.push(r);
      continue;
    }
    const inner = tableRows(g, t.file, r.value.forward, depth + 1);
    if (!inner) continue;
    digests.push(...inner.digests);
    for (const ir of inner.rows)
      for (const outer of r.terms)
        for (const it of ir.terms) {
          const term = simplify([...outer, ...it]);
          if (term) rows.push({ terms: [term], value: ir.value as RowValue });
        }
  }
  return { rows, digests };
}

const MOD_ORDER = ['Mod', 'Ctrl', 'Meta', 'Alt', 'Shift'];

function keyRoutes(
  g: Graph,
  f: FileFacts,
  keyStates: readonly SubjectState[],
  push: (r: RouteEntry) => void,
  out: Linked
): void {
  for (const h of f.keyHandlers) {
    const context = `${f.pkg}/${h.context}`;
    let unresolved = 0;
    for (const rule of h.rules) {
      const seen = new Set<string>();
      let open = false;
      const emit = (terms: readonly (readonly Literal[])[]): boolean => {
        let unbound = false;
        for (const term of terms)
          for (const x of expand(g, f.path, { term: [...term], binds: new Map(), digests: [] })) {
            const key = x.term.find((l) => l.a.t === 'key' && !l.neg);
            if (!key) {
              unbound = true;
              continue;
            }
            const k = (key.a as { v: string }).v;
            const mods = MOD_ORDER.filter((m) =>
              x.term.some((l) => !l.neg && l.a.t === 'mod' && l.a.v === m)
            );
            const chord = [...mods, k].join('+');
            const when = [
              ...new Set(
                x.term
                  .filter((l) => !l.neg && l.a.t === 'when')
                  .map((l) => (l.a as { v: string }).v)
              ),
            ].sort();
            const args = rule.action.args.map((a) =>
              'lit' in a
                ? a.lit
                : 'table' in a
                  ? (x.binds.get(`table:${a.table.join('.')}`) ?? '_')
                  : 'result' in a
                    ? (x.binds.get(`result:${a.result.join('.')}`) ?? '_')
                    : '_'
            );
            const action = `${rule.action.callee}(${args.join(',')})`;
            const id = `key:${context}:${chord}${when.length > 0 ? `?${when.join('&')}` : ''}>${action}`;
            if (seen.has(id)) continue;
            seen.add(id);
            const applies = rule.earlier.filter((e) => e.keys === null || e.keys.includes(k));
            const earlier = applies.map((e) => e.digest);
            // The guard holds only the call tokens of a guard helper: add the helper bodies.
            const deps = dependenciesOf(g, f.path, [
              ...(rule.helpers ?? []),
              ...applies.flatMap((e) => e.helpers ?? []),
            ]).filter((d) => d.symbol !== `${f.path}#${h.unit}`);
            push({
              id,
              source: 'key',
              action,
              binding: chord,
              context,
              when,
              owner: `${f.path}#${h.unit}`,
              handlers: [`${f.path}#${h.unit}`, ...deps.map((d) => d.symbol)].sort(),
              adapters: adaptersOf(f.pkg, true),
              states: keyStates,
              fingerprint: sha256(
                [id, rule.digest, ...earlier, ...x.digests, ...deps.map((d) => d.digest)].join('|')
              ),
            });
          }
        return unbound;
      };
      // A rule that hides its call (`KeyRuleFact.unresolved`) names no action: it is a site for
      // a runtime probe, whatever key it names.
      open = rule.unresolved === true || emit(rule.terms);
      // A guard clause handler binds its key in the earlier returns (`KeyRuleFact.guarded`).
      if (open && seen.size === 0 && rule.guarded) open = emit(rule.guarded) || seen.size === 0;
      if (open) {
        unresolved += 1;
        // Any key can reach the call, so the helpers of every earlier guard apply.
        const deps = dependenciesOf(g, f.path, [
          ...(rule.helpers ?? []),
          ...rule.earlier.flatMap((e) => e.helpers ?? []),
        ]).filter((d) => d.symbol !== `${f.path}#${h.unit}`);
        out.dynamic.push({
          id: `dynamic:${f.path}#${h.context}:unresolved-key-binding:${unresolved}`,
          form: 'unresolved-key-binding',
          site: `${f.path}#${h.unit}`,
          adapters: adaptersOf(f.pkg, true),
          fingerprint:
            deps.length === 0
              ? rule.digest
              : sha256([rule.digest, ...deps.map((d) => d.digest)].join('|')),
        });
      }
    }
  }
}

/**
 * The adapters of an event route. Editor code of `core` runs under both adapters; the other core
 * lanes run in `core`; the automation runtime runs on the server and in the browser.
 */
function eventAdapters(path: string, pkg: string): Adapter[] {
  if (pkg === 'react' || pkg === 'vue') return [pkg];
  if (pkg === 'editor-api') return ['server', 'browser'];
  if (pkg === 'core' && path.startsWith('packages/core/src/editor/')) return ['react', 'vue'];
  return ['core'];
}

/** Pointer, clipboard, composition and lifecycle routes, and the listeners with no event type. */
function eventRoutes(
  g: Graph,
  f: FileFacts,
  states: Readonly<Record<RouteEntry['source'], readonly SubjectState[]>>,
  push: (r: RouteEntry) => void,
  out: Linked
): void {
  const adapters = eventAdapters(f.path, f.pkg);
  for (const e of f.events) {
    const binding = e.target ? `${e.event}@${e.target}` : e.event;
    const context = `${f.pkg}/${e.context}`;
    const when = e.when.length > 0 ? `?${e.when.join('&')}` : '';
    const id = `${e.source}:${context}:${binding}${when}>${e.idAction}`;
    const reached = eventHandlers(g, f, e);
    push({
      id,
      source: e.source,
      action: e.action,
      binding,
      context,
      when: e.when,
      owner: `${f.path}#${e.unit}`,
      handlers: [...new Set([`${f.path}#${e.unit}`, ...reached.map((r) => r.symbol)])].sort(),
      adapters,
      states: states[e.source],
      fingerprint: sha256([id, e.digest, ...reached.map((r) => r.digest)].join('|')),
    });
  }
  const ordinals = new Map<string, number>();
  for (const gap of f.eventGaps) {
    const n = (ordinals.get(gap.unit) ?? 0) + 1;
    ordinals.set(gap.unit, n);
    out.dynamic.push({
      id: `dynamic:${f.path}#${gap.unit}:unresolved-event-binding:${n}`,
      form: 'unresolved-event-binding',
      site: `${f.path}#${gap.unit}`,
      adapters,
      fingerprint: gap.digest,
    });
  }
}

/** The analyzed units that an event handler reaches, each with its body digest. Sorted. */
function eventHandlers(g: Graph, f: FileFacts, e: EventFact): { symbol: string; digest: string }[] {
  const found = new Map<string, string>();
  for (const path of e.refs) {
    const t = g.local(f.path, path);
    const key = t && t.name !== '*' ? `${t.file}#${t.name}` : undefined;
    const unit = key && g.unit(key);
    if (key && unit) found.set(key, unit.digest);
  }
  for (const name of e.units) {
    const key = `${f.path}#${name}`;
    const unit = g.unit(key);
    if (unit) found.set(key, unit.digest);
  }
  // The helpers of a reached unit: same-file functions that are not exported, and thin
  // wrappers anywhere, as the reader links follow them. Bounded in depth and count.
  let frontier = [...found.keys()];
  for (let depth = 0; depth < 3 && frontier.length > 0 && found.size < 24; depth += 1) {
    const next: string[] = [];
    for (const key of frontier) {
      const file = key.slice(0, key.indexOf('#'));
      for (const ref of g.unit(key)?.refs ?? []) {
        if (ref.form !== 'call') continue;
        const t = g.local(file, ref.path);
        const hk = t && t.name !== '*' ? `${t.file}#${t.name}` : undefined;
        const helper = hk && g.unit(hk);
        if (!hk || !helper || !helper.fn || found.has(hk)) continue;
        if (!(helper.thin || (t!.file === file && !g.isExported(t!.file, t!.name)))) continue;
        found.set(hk, helper.digest);
        next.push(hk);
      }
    }
    frontier = next;
  }
  found.delete(`${f.path}#${e.unit}`);
  return [...found.entries()]
    .sort(([a], [b]) => (a < b ? -1 : 1))
    .map(([symbol, digest]) => ({ symbol, digest }));
}
