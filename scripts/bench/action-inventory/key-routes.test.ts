// Key chord syntax, key guard helpers, editor entry implementations and the key term bound,
// over generated trees: each defect has a test that fails without its fix, and a control that
// keeps the fingerprints of unrelated routes stable.

import { describe, expect, test } from 'bun:test';

import { parseEvidence } from './evidence.ts';
import { affectedSubjects } from './impact.ts';
import { buildInventory } from './inventory.ts';
import { MAX_TERMS } from './key-facts.ts';
import { safeId } from './redact.ts';
import { memoryTree } from './source-tree.ts';
import { BASE, inventoryOf, READERS } from './test-fixtures.ts';
import type { Inventory } from './types.ts';

const GRID = 'packages/core/src/editor/grid-keys.ts';
const PANEL = 'packages/core/src/editor/panel.ts';

const fingerprints = (inv: Inventory): Map<string, string> =>
  new Map([...inv.routes, ...inv.dynamic].map((s) => [s.id, s.fingerprint]));

/** The subject IDs whose fingerprint differs between two inventories with the same subjects. */
function changedIds(a: Inventory, b: Inventory): string[] {
  const before = fingerprints(a);
  const after = fingerprints(b);
  expect([...after.keys()].sort()).toEqual([...before.keys()].sort());
  return [...after].filter(([id, fp]) => before.get(id) !== fp).map(([id]) => id);
}

const keyIds = (inv: Inventory, path: string): string[] =>
  inv.routes.filter((r) => r.owner.startsWith(`${path}#`)).map((r) => r.id);

describe('route IDs with guard tokens', () => {
  test('an ID that joins guard tokens with & is safe and parses as evidence', () => {
    const inv = inventoryOf('amp', {
      [PANEL]: `export function onKey(e: KeyboardEvent, readOnly: boolean, expr: boolean) {
  if (e.key === 'Escape' && readOnly && expr) host.cancel();
}`,
    });
    const id = 'key:core/onKey:Escape?expr&readOnly>host.cancel()';
    expect(keyIds(inv, PANEL)).toEqual([id]);
    expect(safeId(id)).toBe(true);
    const route = inv.routes.find((r) => r.id === id)!;
    const parsed = parseEvidence({
      schema: 1,
      records: [
        {
          subject: { kind: 'route', id },
          fingerprint: route.fingerprint,
          check: 'key.escape',
          adapter: 'react',
          state: 'editable',
          inputDigest: 'b'.repeat(64),
          expected: 'applied',
          actual: 'applied',
        },
      ],
    });
    expect(parsed.ok).toBe(true);
  });
});

describe('key access forms', () => {
  const plain = `export function key(e: KeyboardEvent) {
  if (e.key === 'p' && (e.ctrlKey || e.metaKey)) host.undo();
}`;
  const forms: Readonly<Record<string, string>> = {
    bracket: `export function key(e: KeyboardEvent) {
  if (e['key'] === 'p' && (e['ctrlKey'] || e['metaKey'])) host.undo();
}`,
    'destructured parameter': `export function key({ key, ctrlKey, metaKey }: KeyboardEvent) {
  if (key === 'p' && (ctrlKey || metaKey)) host.undo();
}`,
    'renamed destructured parameter, no type': `export function key({ key: k, ctrlKey: c, metaKey: m }) {
  if (k === 'p' && (c || m)) host.undo();
}`,
    'destructured local': `export function key(e: KeyboardEvent) {
  const { key, ctrlKey, metaKey } = e;
  if (key === 'p' && (ctrlKey || metaKey)) host.undo();
}`,
    'destructured local, no type': `export function key(e) {
  const { key: k } = e;
  if (k === 'p' && (e.ctrlKey || e.metaKey)) host.undo();
}`,
  };

  test('the plain form gives the reference route', () => {
    expect(keyIds(inventoryOf('plain', { [PANEL]: plain }), PANEL)).toEqual([
      'key:core/key:Mod+P>host.undo()',
    ]);
  });

  for (const [name, text] of Object.entries(forms))
    test(`the ${name} form gives the same route, and a new one fails the comparison`, () => {
      const head = inventoryOf('form', { [PANEL]: text });
      expect(head.complete).toBe(true);
      expect(keyIds(head, PANEL)).toEqual(['key:core/key:Mod+P>host.undo()']);
      expect(affectedSubjects(inventoryOf('base'), head).ids).toContain(
        'key:core/key:Mod+P>host.undo()'
      );
    });

  test('a destructured guard field other than a modifier stays a guard token', () => {
    const inv = inventoryOf('field', {
      [PANEL]: `export function key({ key, repeat }: KeyboardEvent) {
  if (key === 'Enter' && !repeat) host.commit();
}`,
    });
    expect(keyIds(inv, PANEL)).toEqual(['key:core/key:Enter>host.commit()']);
  });

  test('a record with an unrelated destructured key field is no key handler', () => {
    const inv = inventoryOf('record', {
      [PANEL]: `export function read({ key, value }: { key: string; value: number }) {
  return store.put(key, value);
}`,
    });
    expect(keyIds(inv, PANEL)).toEqual([]);
  });
});

describe('key guard helpers', () => {
  const base = inventoryOf('base');

  test('a changed guard helper changes the routes and sites that it guards, and no other', () => {
    const head = inventoryOf('guard', {
      [GRID]: BASE[GRID]!.replace('return [...e.key].length === 1;', "return e.key === 'Delete';"),
    });
    // `typesText` guards the text entry call, and its earlier return guards `Delete`.
    expect(changedIds(base, head).sort()).toEqual([
      'dynamic:packages/core/src/editor/grid-keys.ts#handleKey:unresolved-key-binding:1',
      'key:core/handleKey:Delete>host.clear()',
    ]);
    const del = head.routes.find((r) => r.id === 'key:core/handleKey:Delete>host.clear()')!;
    expect(del.handlers).toEqual([`${GRID}#handleKey`, `${GRID}#typesText`]);
  });

  test('a route with no guard helper keeps its fingerprint and its handlers', () => {
    const bold = base.routes.find((r) => r.id === 'key:core/handleKey:Mod+B>host.toggle(bold)')!;
    expect(bold.handlers).toEqual([`${GRID}#handleKey`]);
  });

  const imported = (helper: string, other: string): Record<string, string> => ({
    'packages/core/src/editor/key-tests.ts': `
function printable(e: KeyboardEvent): boolean { return ${helper}; }
export function editable(e: KeyboardEvent): boolean { return printable(e); }
export function unrelated(): number { return ${other}; }
`,
    [PANEL]: `import { editable } from './key-tests.ts';
export function key(e: KeyboardEvent) {
  if (e.key === 'Enter' && editable(e)) host.commit();
  if (e.key === 'Escape') host.cancel();
}`,
  });

  test('an imported guard helper and its private callee are dependencies', () => {
    const before = inventoryOf('a', imported('e.key.length === 1', '1'));
    const after = inventoryOf('b', imported('e.key.length < 3', '1'));
    expect(changedIds(before, after)).toEqual(['key:core/key:Enter?editable()>host.commit()']);
    expect(before.routes.find((r) => r.id.includes('Enter'))!.handlers).toEqual([
      'packages/core/src/editor/key-tests.ts#editable',
      'packages/core/src/editor/key-tests.ts#printable',
      `${PANEL}#key`,
    ]);
  });

  test('a change to another function of the helper module keeps every fingerprint', () => {
    const before = inventoryOf('a', imported('e.key.length === 1', '1'));
    const after = inventoryOf('b', imported('e.key.length === 1', '2'));
    expect(changedIds(before, after)).toEqual([]);
  });

  const result = (body: string): Record<string, string> => ({
    [PANEL]: `function canEdit(e: KeyboardEvent): boolean { return ${body}; }
export function key(e: KeyboardEvent) {
  const ok = canEdit(e);
  if (ok && e.key === 'Enter') host.commit();
  if (e.key === 'Escape') host.cancel();
}`,
  });

  test('a helper result with no literal rows is a dependency of the routes that test it', () => {
    const before = inventoryOf('a', result('!e.repeat'));
    const after = inventoryOf('b', result('!e.isComposing'));
    expect(changedIds(before, after)).toEqual(['key:core/key:Enter>host.commit()']);
  });
});

describe('editor entry implementations', () => {
  const IFACE = 'packages/core/src/editor/editor-instance.ts';
  const IMPL = 'packages/core/src/editor/xlsx-editor.ts';
  const OTHER = 'packages/core/src/editor/history.ts';
  const api = (undo: string, extra = ''): Inventory =>
    inventoryOf('api', {
      [IFACE]: 'export interface XlsxEditorInstance { undo(): void; redo(): void; }',
      [IMPL]: `function step(kind: string): void { log(kind); }
export class Editor implements XlsxEditorInstance {
  undo(): void { ${undo} }
  redo(): void { step('redo'); }
}`,
      [OTHER]: `export class History { undo(): void { ${extra} } }`,
    });
  const UNDO = 'editor-api:XlsxEditorInstance#undo';

  test('a changed method body changes the route of that member only', () => {
    expect(changedIds(api('step("undo");'), api('step("again");'))).toEqual([UNDO]);
  });

  test('a changed private helper changes every member that calls it', () => {
    const before = api('step("undo");');
    const after = inventoryOf('api', {
      [IFACE]: 'export interface XlsxEditorInstance { undo(): void; redo(): void; }',
      [IMPL]: `function step(kind: string): void { log(kind, 1); }
export class Editor implements XlsxEditorInstance {
  undo(): void { step("undo"); }
  redo(): void { step('redo'); }
}`,
      [OTHER]: 'export class History { undo(): void {  } }',
    });
    expect(changedIds(before, after).sort()).toEqual(['editor-api:XlsxEditorInstance#redo', UNDO]);
  });

  test('the route names the implementing method and its helper', () => {
    const route = api('step("undo");').routes.find((r) => r.id === UNDO)!;
    expect(route.handlers).toEqual([`${IMPL}#Editor.undo`, `${IMPL}#step`]);
  });

  test('a class that declares only some members is no implementation', () => {
    expect(changedIds(api('step("undo");', 'a();'), api('step("undo");', 'b();'))).toEqual([]);
  });

  test('without an implementation the route keeps the declaration fingerprint', () => {
    const declared = inventoryOf('decl', {
      [IFACE]: 'export interface XlsxEditorInstance { undo(): void; redo(): void; }',
    });
    const withPartial = inventoryOf('decl', {
      [IFACE]: 'export interface XlsxEditorInstance { undo(): void; redo(): void; }',
      [OTHER]: 'export class History { undo(): void { a(); } }',
    });
    const undo = declared.routes.find((r) => r.id === UNDO)!;
    expect(undo.handlers).toEqual([]);
    expect(withPartial.routes.find((r) => r.id === UNDO)!.fingerprint).toBe(undo.fingerprint);
  });
});

describe('key term bound', () => {
  const handler = (n: number): Record<string, string> => ({
    [PANEL]: `export function handleKey(e: KeyboardEvent, host: { undo(): void }) {
  if (${Array.from({ length: n }, (_, i) => `e.key === 'Key${i}'`).join(' || ')}) host.undo();
}`,
  });

  test(`${MAX_TERMS} alternatives give ${MAX_TERMS} routes in a complete inventory`, () => {
    const inv = buildInventory(memoryTree('t', handler(MAX_TERMS)), { readers: READERS });
    expect(inv.complete).toBe(true);
    expect(keyIds(inv, PANEL)).toHaveLength(MAX_TERMS);
  });

  test('one more alternative skips the file and makes the inventory incomplete', () => {
    const inv = buildInventory(memoryTree('t', handler(MAX_TERMS + 1)), { readers: READERS });
    expect(inv.complete).toBe(false);
    expect(inv.skipped).toEqual([{ path: PANEL, reason: 'parse-limit' }]);
    expect(keyIds(inv, PANEL)).toEqual([]);
    const base = buildInventory(memoryTree('t', handler(MAX_TERMS)), { readers: READERS });
    expect(affectedSubjects(base, inv).all).toBe(true);
  });

  test('many earlier returns that bind no key stay inside the bound', () => {
    const returns = Array.from(
      { length: 12 },
      (_, i) =>
        `  if ((e.key === 'A${i}' || e.key === 'B${i}') && (e.altKey || e.shiftKey)) return host.move(${i});`
    ).join('\n');
    const inv = inventoryOf('returns', {
      [PANEL]: `export function handleKey(e: KeyboardEvent) {
${returns}
  if (editing) host.type(e.key);
}`,
    });
    expect(inv.complete).toBe(true);
    expect(inv.dynamic.map((d) => d.id)).toContain(
      `dynamic:${PANEL}#handleKey:unresolved-key-binding:1`
    );
    expect(keyIds(inv, PANEL)).toContain('key:core/handleKey:Alt+A0>host.move(0)');
  });

  test('a guard clause handler still binds its key through the earlier returns', () => {
    const inv = inventoryOf('clause', {
      [PANEL]: `export function save(e: KeyboardEvent) {
  if (!(e.ctrlKey || e.metaKey)) return;
  if (e.key !== 's') return;
  host.save();
}`,
    });
    expect(keyIds(inv, PANEL)).toEqual(['key:core/save:Mod+S>host.save()']);
  });
});

describe('key handler effects that the rules cannot name', () => {
  const handler = (body: string, param = 'e: KeyboardEvent'): Inventory =>
    inventoryOf('effects', {
      [PANEL]: `export function shortcut(${param}, host: any) {\n${body}\n}`,
    });
  const dynamicIds = (inv: Inventory): string[] =>
    inv.dynamic.filter((d) => d.site.startsWith(`${PANEL}#`)).map((d) => d.id);
  const SITE = `dynamic:${PANEL}#shortcut:unresolved-key-binding:1`;

  for (const [name, body] of Object.entries({
    'a physical key code': "if (e.code === 'KeyP' && e.ctrlKey) host.undo();",
    'a legacy key number': 'if (e.keyCode === 80 && e.ctrlKey) host.undo();',
  }))
    test(`${name} is an unresolved key binding, and it fails the comparison`, () => {
      const head = handler(body);
      expect(head.complete).toBe(true);
      expect(keyIds(head, PANEL)).toEqual([]);
      expect(dynamicIds(head)).toEqual([SITE]);
      expect(affectedSubjects(inventoryOf('base'), head).reasons).toContain('dynamic-site');
    });

  test('control: a record with a code field and no key type or modifier is no key handler', () => {
    const head = handler("if (e.code === 'ENOENT') host.retry();", 'e: { code: string }');
    expect(keyIds(head, PANEL)).toEqual([]);
    expect(dynamicIds(head)).toEqual([]);
  });

  for (const [name, body] of Object.entries({
    'a returned constant': "if (e.key === 'p') { const result = host.undo(); return result; }",
    'a discarded constant': "if (e.key === 'p') { const did = host.undo(); void did; }",
    'an unread constant': "if (e.key === 'p') { const did = host.undo(); }",
  }))
    test(`a call stored in ${name} is the action`, () => {
      expect(keyIds(handler(body), PANEL)).toEqual(['key:core/shortcut:P>host.undo()']);
    });

  test('control: a stored value that a later call reads adds no route of its own', () => {
    const head = handler(
      "if (e.key === 'ArrowDown') { const to = host.below(); host.select(to); }"
    );
    expect(keyIds(head, PANEL)).toEqual(['key:core/shortcut:ArrowDown>host.select(_)']);
  });

  test('a call that a returned array carries out is an unresolved key binding', () => {
    const head = handler("return e.key === 'p' && e.ctrlKey ? [host.undo()] : [];");
    expect(keyIds(head, PANEL)).toEqual([]);
    expect(dynamicIds(head)).toEqual([SITE]);
  });

  test('calls that no rule accounts for give one unresolved binding that follows them', () => {
    const body = (first: string): string => `let to = null;
if (e.key === 'Home') to = e.ctrlKey ? host.${first}() : host.start();
if (e.key === 'Enter') return e.altKey || host.commits(e);
if (to) host.select(to);`;
    const before = handler(body('first'));
    const SECOND = `dynamic:${PANEL}#shortcut:unresolved-key-binding:2`;
    // `host.select(to)` names no key; the assignment and the returned test share one record.
    expect(dynamicIds(before)).toEqual([SITE, SECOND]);
    expect(keyIds(before, PANEL)).toEqual([]);
    expect(changedIds(before, handler(body('top')))).toEqual([SECOND]);
  });
});

describe('key handlers that the rules read only in part', () => {
  const handler = (body: string, param = 'e: KeyboardEvent'): Inventory =>
    inventoryOf('part', {
      [PANEL]: `export function shortcut(${param}, host: any) {\n${body}\n}`,
    });
  const sites = (inv: Inventory): string[] =>
    inv.dynamic.filter((d) => d.site.startsWith(`${PANEL}#`)).map((d) => d.id);
  const base = inventoryOf('base');

  for (const [name, body] of Object.entries({
    'a destructured key code': "const { code } = e; if (code === 'F4') host.undo();",
    'a renamed legacy key number': 'const { keyCode: k } = e; if (k === 84) host.undo();',
    'a key code alias': "const c = e.code; if (c === 'F4') host.undo();",
    'a switch on the key code': "switch (e.code) { case 'KeyA': return host.undo(); }",
    'an action in a guard': "if (e.key === 'F4') { if (host.escape()) return; }",
    'an action stored for a guard':
      "if (e.key === 'F4') { const r = host.escape(); if (r) return; }",
    'an action in a returned test': "if (e.key === 'F4') return host.undo() || false;",
    'a closure called later': "const fn = () => { if (e.key === 'p') host.undo(); }; fn();",
    'a closure called at once': "(() => { if (e.key === 'p') host.undo(); })();",
    'a stored closure': "host.later = () => { if (e.key === 'p') host.undo(); };",
    'a returned closure': 'return () => host.undo();',
    'a modifier read in a callback': 'setTimeout(() => e.ctrlKey && host.undo());',
  }))
    test(`${name} gives an unresolved binding, and it fails the comparison`, () => {
      const head = handler(body);
      expect(head.complete).toBe(true);
      expect(sites(head).length).toBeGreaterThan(0);
      expect(affectedSubjects(base, head).reasons).toContain('dynamic-site');
    });

  for (const [name, body] of Object.entries({
    'an untyped destructured key code with a modifier':
      "const { code, ctrlKey } = e; if (code === 'F4' && ctrlKey) host.undo();",
    'an untyped closure that tests the key':
      "const fn = () => { if (e.key === 'p') host.undo(); }; fn();",
    'a closure that calls only a helper': "host.later = () => { if (e.key === 'p') undoAll(); };",
  }))
    test(`${name} gives an unresolved binding`, () => {
      const param = name.includes('untyped') ? 'e' : 'e: KeyboardEvent';
      expect(sites(handler(body, param)).length).toBeGreaterThan(0);
    });

  for (const [name, body] of Object.entries({
    'a key assigned after its declaration': "let k; k = e.key; if (k === 'p') host.undo();",
    'an alias of the event': "const ev = e; if (ev.key === 'p') host.undo();",
    'a destructuring of an event alias':
      "const ev = e; const { key } = ev; if (key === 'p') host.undo();",
  }))
    test(`${name} gives the route of the plain form`, () => {
      const head = handler(body);
      expect(keyIds(head, PANEL)).toEqual(['key:core/shortcut:P>host.undo()']);
      expect(sites(head)).toEqual([]);
    });

  test('control: quiet calls, helpers, globals and event methods add no record', () => {
    const head = handler(`if (e.key === 'p') {
  e.preventDefault();
  const at = Math.max(0, step(e.getModifierState('Shift') ? 1 : 0));
  host.go(at);
}`);
    expect(keyIds(head, PANEL)).toEqual(['key:core/shortcut:P>host.go(_)']);
    expect(sites(head)).toEqual([]);
  });

  test('control: a nested handler with its own event keeps its routes and adds no record', () => {
    const head = handler(
      "if (e.key === 'x') host.x();\nhost.listen((e: KeyboardEvent) => { if (e.key === 'y') host.y(); });"
    );
    expect(keyIds(head, PANEL)).toEqual([
      'key:core/shortcut/fn:Y>host.y()',
      'key:core/shortcut:X>host.x()',
    ]);
  });

  test('a handler found by its event type alone takes a context of its own', () => {
    const head = inventoryOf('typed', {
      [PANEL]: `export function shortcut(e: KeyboardEvent, host: any) {
  const onKey = (k: KeyboardEvent) => host.undo();
  const onOther = (k: KeyboardEvent) => { if (k.key === 'p') host.redo(); };
  host.bind(onKey, onOther);
}`,
    });
    expect(keyIds(head, PANEL)).toContain('key:core/shortcut/onOther:P>host.redo()');
    expect(sites(head)).toContain(`dynamic:${PANEL}#shortcut/onKey@typed:unresolved-key-binding:1`);
  });
});

describe('unresolved key binding fingerprints', () => {
  const PANEL_FILE = PANEL;
  for (const [name, body] of Object.entries({
    'a key code compare': "if (e.code === 'F4') host.undo();",
    'a switch on the key code': "switch (e.code) { case 'F4': return host.undo(); }",
    'an action in a guard': "if (e.key === 'F4') { if (host.escape()) return; }",
    'an assigned action':
      "let result; if (e.key === 'F4') { result = host.undo(); } return result;",
    'an action in a returned test': "if (e.key === 'F4') return host.undo() || false;",
  }))
    test(`${name}: a changed literal in its guard changes an unresolved binding`, () => {
      const source = (key: string): Inventory =>
        inventoryOf('fp', {
          [PANEL_FILE]: `export function shortcut(e: KeyboardEvent, host: any) {\n${body.replaceAll('F4', key)}\n}`,
        });
      const before = source('F4');
      const after = source('F5');
      const changed = changedIds(before, after);
      expect(changed.some((id) => id.startsWith(`dynamic:${PANEL_FILE}#`))).toBe(true);
    });
});
