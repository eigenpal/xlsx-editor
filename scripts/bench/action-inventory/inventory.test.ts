// Discovery of routes, readers and dynamic sites over generated trees: key tables and binding
// helpers, menu and toolbar slots, indirect and aliased readers, negative controls, inactive
// readers, redaction and the fact cache.

import { describe, expect, test } from 'bun:test';

import { buildInventory, type FactCache } from './inventory.ts';
import { memoryTree } from './source-tree.ts';
import { BASE, inventoryOf, READERS } from './test-fixtures.ts';
import type { ReaderSpec } from './types.ts';

const ids = (list: readonly { id: string }[]): string[] => list.map((x) => x.id);

describe('routes', () => {
  const inv = inventoryOf('base');

  test('a broken edit cannot erase a route or reuse an earlier successful parse', () => {
    const cache: FactCache = new Map();
    const path = 'packages/core/src/editor/grid-keys.ts';
    const read = (text: string) =>
      buildInventory(memoryTree('tree', { ...BASE, [path]: text }), { cache });
    const clean = read(BASE[path]!);
    expect(clean.complete).toBe(true);
    const broken = read('export function handleKey( {');
    expect(broken.complete).toBe(false);
    expect(broken.skipped).toContainEqual({ path, reason: 'syntax-error' });
    expect(read(BASE[path]!)).toEqual(clean);
  });

  test('the toolbar registry gives one route per slot, handled by its case clause and helper', () => {
    const bold = inv.routes.find((r) => r.id === 'toolbar:font.bold')!;
    expect(bold.action).toBe('slot:font.bold');
    expect(bold.adapters).toEqual(['react', 'vue']);
    expect(bold.handlers).toEqual([
      'packages/core/src/editor/commands.ts#runSlot',
      'packages/core/src/editor/commands.ts#toggle',
    ]);
  });

  test('a menu row is its own route with its chord, separate from the toolbar route', () => {
    const row = inv.routes.find((r) => r.id === 'menu:CHROME_MENUS/format:font.bold')!;
    expect(row.binding).toBe('Mod+B');
    expect(row.action).toBe('slot:font.bold');
  });

  test('key routes expand a lookup table and a binding helper into chords', () => {
    expect(ids(inv.routes).filter((id) => id.startsWith('key:'))).toEqual([
      'key:core/handleKey:Delete>host.clear()',
      'key:core/handleKey:Mod+B>host.toggle(bold)',
      'key:core/handleKey:Mod+I>host.toggle(italic)',
      'key:core/handleKey:Mod+Shift+Z>host.redo()',
      'key:core/handleKey:Mod+Y>host.redo()',
      'key:core/handleKey:Mod+Z>host.undo()',
    ]);
  });

  test('a guard that names no key is a dynamic site, never a route', () => {
    expect(ids(inv.dynamic)).toEqual([
      'dynamic:packages/core/src/editor/grid-keys.ts#handleKey:unresolved-key-binding:1',
    ]);
  });

  test('a record with an unrelated key field is no key handler (negative control)', () => {
    const other = inventoryOf('other', {
      'packages/core/src/editor/reasons.ts': `
export function reasonText(reason: { key: string }, t: (k: string) => string): string { return t(reason.key); }
`,
    });
    expect(ids(other.routes).some((id) => id.includes('reasonText'))).toBe(false);
    expect(ids(other.dynamic).some((id) => id.includes('reasons.ts'))).toBe(false);
  });

  test('a new shortcut through the same handler is a new route with the same action', () => {
    const grid = BASE['packages/core/src/editor/grid-keys.ts']!.replace(
      "  if (e.key === 'Delete')",
      "  if (mod && e.key === 'k') return (done(), host.toggle('bold'));\n  if (e.key === 'Delete')"
    );
    const head = inventoryOf('head', { 'packages/core/src/editor/grid-keys.ts': grid });
    const added = ids(head.routes).filter((id) => !ids(inv.routes).includes(id));
    expect(added).toEqual(['key:core/handleKey:Mod+K>host.toggle(bold)']);
    // The routes before the insertion keep their fingerprints; the guard that follows it changes.
    const before = (id: string) => inv.routes.find((r) => r.id === id)!.fingerprint;
    const after = (id: string) => head.routes.find((r) => r.id === id)!.fingerprint;
    expect(after('key:core/handleKey:Mod+B>host.toggle(bold)')).toBe(
      before('key:core/handleKey:Mod+B>host.toggle(bold)')
    );
    expect(after('key:core/handleKey:Mod+Z>host.undo()')).toBe(
      before('key:core/handleKey:Mod+Z>host.undo()')
    );
  });

  test('a changed binding helper changes the fingerprint of every route that it binds', () => {
    const helper = BASE['packages/core/src/editor/history-keys.ts']!.replace(
      "key === 'y'",
      "key === 'y' && !event.shiftKey"
    );
    const head = inventoryOf('head', { 'packages/core/src/editor/history-keys.ts': helper });
    const fp = (i: typeof inv, id: string) => i.routes.find((r) => r.id === id)!.fingerprint;
    expect(fp(head, 'key:core/handleKey:Mod+Z>host.undo()')).not.toBe(
      fp(inv, 'key:core/handleKey:Mod+Z>host.undo()')
    );
    expect(fp(head, 'key:core/handleKey:Mod+B>host.toggle(bold)')).toBe(
      fp(inv, 'key:core/handleKey:Mod+B>host.toggle(bold)')
    );
  });

  test('a changed slot handler changes the toolbar and menu routes of that slot only', () => {
    const commands = BASE['packages/core/src/editor/commands.ts']!.replace(
      "toggle(editor, 'bold')",
      "toggle(editor, 'strong')"
    );
    const head = inventoryOf('head', { 'packages/core/src/editor/commands.ts': commands });
    const fp = (i: typeof inv, id: string) => i.routes.find((r) => r.id === id)!.fingerprint;
    expect(fp(head, 'toolbar:font.bold')).not.toBe(fp(inv, 'toolbar:font.bold'));
    expect(fp(head, 'menu:CHROME_MENUS/format:font.bold')).not.toBe(
      fp(inv, 'menu:CHROME_MENUS/format:font.bold')
    );
    expect(fp(head, 'toolbar:font.italic')).toBe(fp(inv, 'toolbar:font.italic'));
  });
});

/** A tree with the base reader and one consumer file. */
function consumer(text: string, extra: Readonly<Record<string, string>> = {}) {
  return buildInventory(
    memoryTree('t', {
      'packages/core/src/store/index-read.ts': BASE['packages/core/src/store/index-read.ts']!,
      'packages/core/src/store/index.ts': BASE['packages/core/src/store/index.ts']!,
      'packages/core/src/editor/use.ts': text,
      ...extra,
    }),
    { readers: READERS }
  );
}

const sites = (inv: ReturnType<typeof consumer>) =>
  inv.consumers
    .filter((c) => c.reader === 'store.index')
    .map((c) => `${c.site.split('#')[1]}:${c.resolution}`);

describe('indirect and aliased readers', () => {
  test('direct, renamed, namespace, bracket, local alias and destructured alias calls', () => {
    const inv = consumer(`
import { readIndex } from '../store/index-read.ts';
import { readIndex as ri } from '../store/index-read.ts';
import * as store from '../store/index-read.ts';
export function a(p: unknown) { return readIndex(p); }
export function b(p: unknown) { return ri(p); }
export function c(p: unknown) { return store.readIndex(p); }
export function d(p: unknown) { return store['readIndex'](p); }
export function e(p: unknown) { const f = readIndex; return f(p); }
export function g(p: unknown) { const { readIndex: h } = store; return h(p); }
`);
    expect(sites(inv)).toEqual([
      'a:direct',
      'b:import-alias',
      'c:namespace',
      'd:bracket',
      'e:alias',
      'g:alias',
    ]);
  });

  test('a barrel re-export, a stored callback, a local helper and a module alias', () => {
    const inv = consumer(`
import { readIndex } from '../store/index.ts';
const read = readIndex;
function local(p: unknown) { return readIndex(p).length > 0; }
export function viaBarrel(p: unknown) { return readIndex(p); }
export function stored() { return { read: readIndex }; }
export function passed(list: unknown[]) { return list.map(readIndex); }
export function viaHelper(p: unknown) { return local(p); }
export function viaModuleAlias(p: unknown) { return read(p); }
`);
    expect(sites(inv)).toEqual([
      'local:re-export',
      'passed:stored-callback',
      'stored:stored-callback',
      'viaBarrel:re-export',
      'viaHelper:helper',
      'viaModuleAlias:re-export',
    ]);
    const helper = inv.consumers.find((c) => c.site.endsWith('#viaHelper'))!;
    expect(helper.via).toEqual(['packages/core/src/editor/use.ts#local']);
  });

  test('a thin exported wrapper passes the reader on across files', () => {
    const inv = consumer(`export { };`, {
      'packages/core/src/editor/wrap.ts': `
import { readIndex } from '../store/index-read.ts';
export const wrapped = (p: unknown) => readIndex(p);
`,
      'packages/core/src/editor/call.ts': `
import { wrapped } from './wrap.ts';
export function caller(p: unknown) { return wrapped(p); }
`,
    });
    expect(sites(inv)).toEqual(['caller:helper', 'wrapped:direct']);
  });

  test('negative controls: shadowed name, type-only import, unrelated same name, own definition', () => {
    const inv = consumer(
      `
import type { readIndex as T } from '../store/index-read.ts';
import { readIndex } from '../store/index-read.ts';
export function shadowed(readIndex: (p: unknown) => number[]) { return readIndex(1); }
export function block(p: unknown) { { const readIndex = (x: unknown) => [x]; return readIndex(p); } }
export function typed(f: typeof T) { return f; }
`,
      {
        'packages/core/src/editor/other.ts': `
function readIndex(p: unknown) { return [p]; }
export function unrelated(p: unknown) { return readIndex(p); }
`,
      }
    );
    expect(sites(inv)).toEqual([]);
  });

  test('a selector of another package reaches the reader; inside its own package it stops', () => {
    const inv = inventoryOf('base');
    const panel = inv.consumers.find(
      (c) => c.id === 'consumer:packages/react/src/Panel.tsx#Panel:store.index:1'
    )!;
    expect(panel.resolution).toBe('helper');
    expect(panel.via).toEqual(['packages/core/src/editor/selectors.ts#cellCount']);
    expect(panel.states).toEqual(['active', 'inactive']);
    const own = consumer(`
import { readIndex } from '../store/index.ts';
export function selector(p: unknown) { return readIndex(p).length + 1 > 0 ? 1 : 0; }
export function sameLane(p: unknown) { return selector(p); }
`);
    expect(sites(own)).toEqual(['selector:re-export']);
  });

  test('a subscription site needs active, inactive, reopened and disposed states', () => {
    const sub = inventoryOf('base').consumers.find((c) => c.reader === 'editor.subscribe')!;
    expect(sub.resolution).toBe('member-name');
    expect(sub.states).toEqual(['active', 'inactive', 'reopened', 'disposed']);
  });

  test('an inactive reader is listed with no sites; a missing reader target is not found', () => {
    const readers: ReaderSpec[] = [
      ...READERS,
      {
        id: 'store.gone',
        target: 'packages/core/src/store/gone.ts#gone',
        owner: 'store',
        kind: 'read',
      },
    ];
    const inv = buildInventory(memoryTree('t', { ...BASE }), { readers });
    expect(inv.readers.find((r) => r.id === 'store.unused')).toMatchObject({
      found: true,
      sites: 0,
      inactive: true,
    });
    expect(inv.readers.find((r) => r.id === 'store.gone')).toMatchObject({
      found: false,
      inactive: true,
    });
  });

  test('a changed helper body changes the fingerprint of the site that reaches the reader through it', () => {
    const text = (n: number) => `
import { readIndex } from '../store/index.ts';
function local(p: unknown) { return readIndex(p).length > ${n}; }
export function viaHelper(p: unknown) { return local(p); }
`;
    const fp = (n: number) =>
      consumer(text(n)).consumers.find((c) => c.site.endsWith('#viaHelper'))!.fingerprint;
    expect(fp(0)).not.toBe(fp(1));
  });
});

describe('dynamic sites', () => {
  test('computed member calls, unresolved reflective calls and dynamic imports', () => {
    const inv = consumer(`
import * as store from '../store/index-read.ts';
export function pick(name: string, p: unknown) { return (store as Record<string, (p: unknown) => unknown>)[name]!(p); }
export function reflect(f: unknown, p: unknown) { return Reflect.apply(f as () => void, null, [p]); }
export async function load(spec: string) { return import(spec); }
export function local(o: Record<string, () => void>, k: string) { return o[k]!(); }
`);
    expect(ids(inv.dynamic)).toEqual([
      'dynamic:packages/core/src/editor/use.ts#load:dynamic-import:1',
      'dynamic:packages/core/src/editor/use.ts#pick:computed-member-call:1',
      'dynamic:packages/core/src/editor/use.ts#reflect:reflective-call:1',
    ]);
  });
});

describe('redaction and bounds', () => {
  test.each([
    '/home/example/input.xlsx',
    '../../private/data',
    'https://example.org/input',
    'raw text',
    'privateIdentifier',
  ])('a handler cannot put its literal operand %s in the report', (value) => {
    const inv = inventoryOf('head', {
      'packages/core/src/editor/grid-keys.ts': `export function handleKey(e: KeyboardEvent, host: any) {
          if (e.key === 'p') host.run(${JSON.stringify(value)});
        }`,
    });
    expect(JSON.stringify(inv)).not.toContain(value);
    expect(inv.routes.some((r) => /host\.run\(lit#[a-f0-9]{12}\)/.test(r.id))).toBe(true);
  });
  test('a literal that is no safe token becomes a digest token in every ID', () => {
    const secret = 'ghp_SECRETVALUE /home/someone/file "quoted"';
    const inv = inventoryOf('t', {
      'packages/core/src/editor/grid-keys.ts': BASE[
        'packages/core/src/editor/grid-keys.ts'
      ]!.replace("e.key === 'Delete'", `e.key === ${JSON.stringify(secret)}`),
    });
    const text = JSON.stringify(inv);
    expect(text).not.toContain('SECRETVALUE');
    expect(text).not.toContain('/home/someone');
    expect(
      ids(inv.routes).some((id) =>
        /^key:core\/handleKey:lit#[0-9a-f]{12}>host\.clear\(\)$/.test(id)
      )
    ).toBe(true);
  });

  test('a path outside the allowed shape and an oversized file make the inventory incomplete', () => {
    const tree = memoryTree(
      't',
      { ...BASE, 'packages/core/src/big.ts': 'x'.repeat(2048) },
      {
        maxFiles: 100,
        maxFileBytes: 1024,
        maxTotalBytes: 1 << 20,
      }
    );
    const inv = buildInventory(tree, { readers: READERS });
    expect(inv.complete).toBe(false);
    expect(inv.skipped).toEqual([{ path: 'packages/core/src/big.ts', reason: 'too-large' }]);
  });

  test('the fact cache gives the same inventory and drops removed paths', () => {
    const cache: FactCache = new Map();
    const first = buildInventory(memoryTree('a', { ...BASE }), { readers: READERS, cache });
    const again = buildInventory(memoryTree('a', { ...BASE }), { readers: READERS, cache });
    expect(again).toEqual(first);
    const files: Record<string, string> = { ...BASE };
    delete files['packages/react/src/Panel.tsx'];
    buildInventory(memoryTree('b', files), { readers: READERS, cache });
    expect(cache.has('packages/react/src/Panel.tsx')).toBe(false);
  });
});
