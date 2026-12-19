// Subscription sites in every syntax that registers a listener at run time, module-scope aliases
// out of a namespace, and distinct consumer and dynamic IDs for the statements of a module body.
// Each new form must fail the coverage gate with no evidence, and count once.

import { describe, expect, test } from 'bun:test';

import { compareCoverage } from './coverage.ts';
import { affectedSubjects } from './impact.ts';
import { buildInventory } from './inventory.ts';
import { memoryTree } from './source-tree.ts';
import { BASE, full, inventoryOf, READERS } from './test-fixtures.ts';
import type { Inventory, OutcomeEvidence, ReaderSpec } from './types.ts';

const PANE = 'packages/react/src/NewPane.tsx';
const PANEL = 'packages/core/src/editor/panel.ts';
const WITH_ON: readonly ReaderSpec[] = [
  ...READERS,
  { id: 'editor.on', target: '.on', owner: 'editor', kind: 'subscription' },
];

const base = inventoryOf('base');
const gate = (
  head: Inventory,
  evidence: readonly OutcomeEvidence[] = [],
  from: Inventory = base
): string =>
  compareCoverage({ head, base: from, evidence, baseEvidence: [], now: '2026-12-19' }).verdict;
const consumersIn = (inv: Inventory, file: string): string[] =>
  inv.consumers.filter((c) => c.site.startsWith(`${file}#`)).map((c) => c.id);
const dynamicIn = (inv: Inventory, file: string): string[] =>
  inv.dynamic.filter((d) => d.site.startsWith(`${file}#`)).map((d) => d.id);
const withReaders = (files: Record<string, string>): Inventory =>
  buildInventory(memoryTree('on', { ...BASE, ...files }), { readers: WITH_ON });

describe('subscription forms', () => {
  const SUB = `consumer:${PANE}#Pane:editor.subscribe:1`;
  const forms: Record<string, string> = {
    'a direct call': 'export function Pane(e: any) { return e.subscribe(fn); }',
    'a literal bracket call': "export function Pane(e: any) { return e['subscribe'](fn); }",
    'an optional call': 'export function Pane(e: any) { return e.subscribe?.(fn); }',
    'a bound method':
      'export function Pane(e: any) { const listen = e.subscribe.bind(e); return listen(fn); }',
    'a call through call': 'export function Pane(e: any) { return e.subscribe.call(e, fn); }',
    'a call through apply': 'export function Pane(e: any) { return e.subscribe.apply(e, [fn]); }',
    'a destructured method':
      'export function Pane(e: any) { const { subscribe } = e; return subscribe(fn); }',
    'a renamed destructured method':
      'export function Pane(e: any) { const { subscribe: listen } = e; return listen(fn); }',
    'a stored method': 'export function Pane(e: any) { const s = e.subscribe; return s(fn); }',
    'a method passed as a value': 'export function Pane(e: any) { return useStore(e.subscribe); }',
  };
  for (const [name, text] of Object.entries(forms))
    test(`${name} is one subscription site that the gate requires`, () => {
      const head = inventoryOf('head', { [PANE]: text });
      expect(consumersIn(head, PANE)).toEqual([SUB]);
      expect(head.consumers.find((c) => c.id === SUB)!.resolution).toBe('member-name');
      expect(affectedSubjects(base, head).ids).toContain(SUB);
      expect(gate(head)).toBe('fail');
      expect(gate(head, full(head, SUB))).toBe('pass');
    });

  test('a module-scope receiver counts once, through its alias or its destructured method', () => {
    const editor = "import { editor } from './editor-instance.ts';\n";
    const shared = { 'packages/core/src/editor/editor-instance.ts': 'export const editor = {};' };
    for (const body of [
      'export function watch() { return editor.subscribe(fn); }',
      "export function watch() { return editor['subscribe'](fn); }",
      'export function watch() { const s = editor.subscribe; return s(fn); }',
      'export function watch() { const { subscribe } = editor; return subscribe(fn); }',
      'export function watch() { return listen(fn); }\nconst { subscribe: listen } = editor;',
      'export function watch() { return listen(fn); }\nconst listen = editor.subscribe;',
    ]) {
      const head = inventoryOf('head', { ...shared, [PANEL]: editor + body });
      expect(consumersIn(head, PANEL)).toEqual([`consumer:${PANEL}#watch:editor.subscribe:1`]);
    }
  });

  test('a module-scope bound method is a site of its constant', () => {
    const head = inventoryOf('head', {
      [PANEL]:
        'const listen = host.subscribe.bind(host);\nexport function watch() { return listen(fn); }',
    });
    expect(consumersIn(head, PANEL)).toEqual([`consumer:${PANEL}#listen:editor.subscribe:1`]);
  });

  test('a computed member call of a local receiver with an argument is a dynamic site', () => {
    const head = inventoryOf('head', {
      [PANE]: 'export function Pane(e: any, member: string) { return e[member](fn); }',
    });
    expect(dynamicIn(head, PANE)).toEqual([`dynamic:${PANE}#Pane:computed-member-call:1`]);
    expect(gate(head)).toBe('fail');
    const index = inventoryOf('head', {
      [PANE]: 'export function Pane(list: any[]) { return list[0](fn); }',
    });
    expect(dynamicIn(index, PANE)).toEqual([]);
    // No argument, no listener: the call cannot subscribe (an explicit limit).
    const bare = inventoryOf('head', {
      [PANE]: 'export function Pane(e: any, member: string) { return e[member](); }',
    });
    expect(dynamicIn(bare, PANE)).toEqual([]);
  });

  test('`on` counts when called or bound, never when read as a value', () => {
    const called = withReaders({
      [PANE]: [
        "export function A(e: any) { return e.on('change', fn); }",
        "export function B(e: any) { return e['on']('change', fn); }",
        'export function C(e: any) { return e.on.bind(e); }',
      ].join('\n'),
    });
    expect(consumersIn(called, PANE)).toEqual([
      `consumer:${PANE}#A:editor.on:1`,
      `consumer:${PANE}#B:editor.on:1`,
      `consumer:${PANE}#C:editor.on:1`,
    ]);
    const flags = withReaders({
      [PANE]: [
        'export function A(n: any) { return <Notice on={n.on} />; }',
        'export function B(n: any) { const { on } = n; return show(on, n.on); }',
        'export function C(n: any) { return { on: n.on }; }',
      ].join('\n'),
    });
    expect(consumersIn(flags, PANE)).toEqual([]);
  });
});

describe('module-scope aliases', () => {
  const NS = "import * as C from '@xlsx-editor.dev/core';\n";
  const SITE = `consumer:${PANE}#Pane:store.index:1`;

  test('a namespace destructured at module scope reaches the reader from its caller', () => {
    for (const text of [
      `${NS}const { readIndex: get } = C;\nexport function Pane(p: any) { return get(p); }`,
      `${NS}const { readIndex } = C;\nexport function Pane(p: any) { return readIndex(p); }`,
      `${NS}export function Pane(p: any) { return get(p); }\nconst { readIndex: get } = C;`,
      `${NS}const get = C.readIndex;\nexport function Pane(p: any) { return get(p); }`,
    ]) {
      const head = inventoryOf('head', { [PANE]: text });
      expect(consumersIn(head, PANE)).toEqual([SITE]);
      expect(gate(head)).toBe('fail');
    }
  });

  test('an alias that nobody calls is no site', () => {
    const head = inventoryOf('head', {
      [PANE]: `${NS}const { readIndex: get } = C;\nexport function Pane() { return 1; }`,
    });
    expect(consumersIn(head, PANE)).toEqual([]);
  });

  test('an element with a default value is an alias', () => {
    const head = inventoryOf('head', {
      [PANE]: `${NS}const { readIndex: get = other } = C;\nexport function Pane(p: any) { return get(p); }`,
    });
    expect(consumersIn(head, PANE)).toEqual([SITE]);
  });

  test('a rest element, a nested pattern or a computed key is no alias: an explicit limit', () => {
    const head = inventoryOf('head', {
      [PANE]: [
        NS,
        'const { ...rest } = C;',
        'const { readIndex: { length } } = C;',
        "const { ['read' + 'Index']: computed } = C;",
        'export function Pane(p: any) { return [rest.readIndex(p), length, computed(p)]; }',
      ].join('\n'),
    });
    expect(consumersIn(head, PANE)).toEqual([]);
  });
});

describe('identity of module body sites', () => {
  test('two module-scope subscriptions have distinct IDs, and a second one needs evidence', () => {
    const one = inventoryOf('base', { [PANEL]: 'editor.subscribe(load);' });
    const two = inventoryOf('head', {
      [PANEL]: 'editor.subscribe(load);\neditor.subscribe(load);',
    });
    expect(consumersIn(two, PANEL)).toEqual([
      `consumer:${PANEL}#<module>:editor.subscribe:1`,
      `consumer:${PANEL}#<module>:editor.subscribe:2`,
    ]);
    expect(affectedSubjects(one, two).ids).toEqual([
      `consumer:${PANEL}#<module>:editor.subscribe:2`,
    ]);
    const first = full(two, `consumer:${PANEL}#<module>:editor.subscribe:1`);
    expect(gate(two, first, one)).toBe('fail');
    expect(
      gate(two, [...first, ...full(two, `consumer:${PANEL}#<module>:editor.subscribe:2`)], one)
    ).toBe('pass');
  });

  test('a new statement ahead of a known site changes the site that it displaces', () => {
    const one = inventoryOf('base', { [PANEL]: 'editor.subscribe(load);' });
    const two = inventoryOf('head', {
      [PANEL]: 'editor.subscribe(save);\neditor.subscribe(load);',
    });
    expect(affectedSubjects(one, two).ids).toEqual([
      `consumer:${PANEL}#<module>:editor.subscribe:1`,
      `consumer:${PANEL}#<module>:editor.subscribe:2`,
    ]);
  });

  test('module-scope reader calls and dynamic sites count across statements', () => {
    const head = inventoryOf('head', {
      [PANEL]: [
        "import { readIndex } from '../store/index.ts';",
        'readIndex(part);',
        'readIndex(part);',
        'host[name](fn);',
        'host[name](fn);',
      ].join('\n'),
    });
    expect(consumersIn(head, PANEL)).toEqual([
      `consumer:${PANEL}#<module>:store.index:1`,
      `consumer:${PANEL}#<module>:store.index:2`,
    ]);
    expect(dynamicIn(head, PANEL)).toEqual([
      `dynamic:${PANEL}#<module>:computed-member-call:1`,
      `dynamic:${PANEL}#<module>:computed-member-call:2`,
    ]);
    const all = [...head.routes, ...head.consumers, ...head.dynamic, ...head.warnings].map(
      (s) => s.id
    );
    expect(new Set(all).size).toBe(all.length);
  });

  test('the ID of a site that is alone in its unit does not change', () => {
    expect(base.consumers.map((c) => c.id)).toContain(
      'consumer:packages/react/src/Panel.tsx#Panel:editor.subscribe:1'
    );
  });
});
