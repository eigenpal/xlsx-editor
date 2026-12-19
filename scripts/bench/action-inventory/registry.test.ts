// The route registries never pass partly read: a chrome slot registry entry of an unsupported
// shape, a list over the registry limit, and a malformed parity contract or compatibility
// manifest each make the inventory incomplete, and the comparison then fails. The valid entries
// keep their routes. Each tree holds only the registry file, so other route sources cannot hide
// a gap or make one.

import { describe, expect, test } from 'bun:test';

import { compareCoverage } from './coverage.ts';
import { buildInventory, type FactCache } from './inventory.ts';
import { MANIFEST_PATH, PARITY_PATH, REGISTRY_LIMIT } from './registry.ts';
import { memoryTree } from './source-tree.ts';
import type { Inventory, SkipReason } from './types.ts';

const CONTROLS = 'packages/core/src/editor/chrome-controls.ts';
const NOW = '2026-12-19';

const inv = (label: string, files: Record<string, string>): Inventory =>
  buildInventory(memoryTree(label, files));
const routeIds = (i: Inventory, source: string): string[] =>
  i.routes.filter((r) => r.source === source).map((r) => r.id);
const verdict = (base: Inventory, head: Inventory) =>
  compareCoverage({ head, base, evidence: [], baseEvidence: [], now: NOW });

const GROUPS = `
export const CHROME_GROUPS = [
  { id: 'font', labelKey: 'a', controls: [
    { id: 'bold', labelKey: 'b', paths: null, kind: 'command' },
    { id: 'italic', labelKey: 'c', paths: null, kind: 'command' },
  ] },
  { id: 'align', labelKey: 'd', controls: [{ id: 'left', labelKey: 'e', paths: null, kind: 'command' }] },
] as const;
`;

describe('the chrome slot registry', () => {
  const base = inv('base', { [CONTROLS]: GROUPS });

  test('control: literal groups and controls are complete and keep every slot', () => {
    expect(base.complete).toBe(true);
    expect(routeIds(base, 'toolbar')).toEqual([
      'toolbar:align.left',
      'toolbar:font.bold',
      'toolbar:font.italic',
    ]);
    expect(verdict(base, base).verdict).toBe('pass');
  });

  test('control: arrays that are no registry record no gap', () => {
    const head = inv('head', {
      [CONTROLS]: `${GROUPS}
export const SIZES = [8, 9, 10];
export const ROWS = [{ id: 'a', entries: [] }, ...SIZES.map(String)];
export const NAMES = [NAME, 'b'];
`,
    });
    expect(head.complete).toBe(true);
    expect(head.skipped).toEqual([]);
  });

  const shapes: Record<string, string> = {
    'a constant control ID': GROUPS.replace(
      "{ id: 'bold',",
      "{ id: NEW_ID, labelKey: 'x' }, { id: 'bold',"
    ),
    'a spread of controls': GROUPS.replace(
      "controls: [\n    { id: 'bold'",
      "controls: [...EXTRA, { id: 'bold'"
    ),
    'a spread of groups': GROUPS.replace('CHROME_GROUPS = [', 'CHROME_GROUPS = [...EXTRA_GROUPS,'),
    'a group by name': GROUPS.replace('CHROME_GROUPS = [', 'CHROME_GROUPS = [HISTORY,'),
    'controls by name': GROUPS.replace(
      "{ id: 'align', labelKey: 'd', controls: [{ id: 'left', labelKey: 'e', paths: null, kind: 'command' }] }",
      "{ id: 'align', labelKey: 'd', controls: ALIGN }"
    ),
    'shorthand controls': GROUPS.replace(
      "{ id: 'align', labelKey: 'd', controls: [{ id: 'left', labelKey: 'e', paths: null, kind: 'command' }] }",
      "{ id: 'align', labelKey: 'd', controls }"
    ),
    'a computed group ID': GROUPS.replace("{ id: 'align',", '{ id: `al${"ign"}`,'),
    'a hole': GROUPS.replace("kind: 'command' },\n  ] },", "kind: 'command' },, \n  ] },"),
    'a spread in a group': GROUPS.replace("{ id: 'align',", "{ ...MORE, id: 'align',"),
    'a spread in a control': GROUPS.replace("{ id: 'italic',", "{ ...MORE, id: 'italic',"),
    'a control from a factory': GROUPS.replace(
      "{ id: 'italic', labelKey: 'c', paths: null, kind: 'command' },",
      "control('italic'),"
    ),
  };

  for (const [name, text] of Object.entries(shapes))
    test(`${name} makes the inventory incomplete and keeps the literal slots`, () => {
      const head = inv('head', { [CONTROLS]: text });
      expect(head.complete).toBe(false);
      expect(head.skipped).toEqual([{ path: CONTROLS, reason: 'parse-limit' }]);
      expect(routeIds(head, 'toolbar')).toContain('toolbar:font.bold');
      const report = verdict(base, head);
      expect(report.verdict).toBe('fail');
      expect(report.findings.map((f) => f.code)).toContain('incomplete-inventory');
    });

  test('a registry declared without an array literal is incomplete', () => {
    for (const text of [
      'const BASE_GROUPS = [] as const;\nexport const CHROME_GROUPS = BASE_GROUPS;\n',
      'export const CHROME_GROUPS = buildGroups();\n',
      'export const CHROME_GROUPS = [...A, ...B].filter(Boolean);\n',
    ]) {
      const head = inv('head', { [CONTROLS]: text });
      expect(head.complete).toBe(false);
      expect(verdict(base, head).verdict).toBe('fail');
    }
  });

  const slots = (n: number): string =>
    `export const CHROME_GROUPS = [{ id: 'g', controls: [${Array.from(
      { length: n },
      (_, i) => `{ id: 's${i}' }`
    ).join(', ')}] }];\n`;

  test(`${REGISTRY_LIMIT} slots are complete; one more is incomplete, never a silent slice`, () => {
    const atLimit = inv('base', { [CONTROLS]: slots(REGISTRY_LIMIT) });
    expect(atLimit.complete).toBe(true);
    expect(routeIds(atLimit, 'toolbar')).toHaveLength(REGISTRY_LIMIT);
    const over = inv('head', { [CONTROLS]: slots(REGISTRY_LIMIT + 1) });
    expect(over.complete).toBe(false);
    expect(over.skipped).toEqual([{ path: CONTROLS, reason: 'parse-limit' }]);
    expect(verdict(atLimit, over).verdict).toBe('fail');
  });

  test('a cached rebuild keeps the gap', () => {
    const cache: FactCache = new Map();
    const files = { [CONTROLS]: shapes['a spread of controls']! };
    expect(buildInventory(memoryTree('one', files), { cache }).complete).toBe(false);
    expect(buildInventory(memoryTree('two', files), { cache }).complete).toBe(false);
  });
});

const manifest = (symbols: unknown): string => JSON.stringify({ symbols });
const members = (n: number): string[] => Array.from({ length: n }, (_, i) => `m${i}`);

describe('the automation compatibility manifest', () => {
  const base = inv('base', { [MANIFEST_PATH]: manifest({ Sheet: { members: members(3) } }) });

  test('control: a valid manifest is complete and keeps its member routes', () => {
    expect(base.complete).toBe(true);
    expect(routeIds(base, 'automation')).toEqual([
      'automation:Sheet#m0',
      'automation:Sheet#m1',
      'automation:Sheet#m2',
    ]);
    const fn = inv('fn', {
      [MANIFEST_PATH]: manifest({ run: { isFunction: true, members: [] }, Range: { members: [] } }),
    });
    expect(fn.complete).toBe(true);
    expect(routeIds(fn, 'automation')).toEqual(['automation:run']);
  });

  test(`${REGISTRY_LIMIT} members are complete; the next member is incomplete`, () => {
    const atLimit = inv('base', {
      [MANIFEST_PATH]: manifest({ Sheet: { members: members(REGISTRY_LIMIT) } }),
    });
    expect(atLimit.complete).toBe(true);
    expect(routeIds(atLimit, 'automation')).toHaveLength(REGISTRY_LIMIT);
    const over = inv('head', {
      [MANIFEST_PATH]: manifest({ Sheet: { members: members(REGISTRY_LIMIT + 1) } }),
    });
    expect(over.complete).toBe(false);
    expect(over.skipped).toEqual([{ path: MANIFEST_PATH, reason: 'parse-limit' }]);
    const report = verdict(atLimit, over);
    expect(report.verdict).toBe('fail');
    expect(report.findings.map((f) => f.code)).toContain('incomplete-inventory');
  });

  test('more classes than the limit are incomplete', () => {
    const classes = Object.fromEntries(
      members(REGISTRY_LIMIT + 1).map((c) => [c, { members: [] }])
    );
    expect(inv('head', { [MANIFEST_PATH]: manifest(classes) }).complete).toBe(false);
  });

  const malformed: Record<string, [string, SkipReason]> = {
    'text that does not parse': ['{"symbols": {', 'unreadable'],
    'a root that is no object': ['[1, 2]', 'unreadable'],
    'symbols that are no object': [manifest(['Sheet']), 'parse-limit'],
    'a class entry that is no object': [manifest({ Sheet: 'm0' }), 'parse-limit'],
    'members that are no array': [manifest({ Sheet: { members: 'm0' } }), 'parse-limit'],
    'a member that is no string': [manifest({ Sheet: { members: ['m0', 7] } }), 'parse-limit'],
    'a namespace that is no string': [
      manifest({ Sheet: { members: ['m0'], namespace: 1 } }),
      'parse-limit',
    ],
  };

  for (const [name, [text, reason]] of Object.entries(malformed))
    test(`${name} is incomplete and fails the comparison`, () => {
      const head = inv('head', { [MANIFEST_PATH]: text });
      expect(head.complete).toBe(false);
      expect(head.skipped).toEqual([{ path: MANIFEST_PATH, reason }]);
      expect(verdict(base, head).verdict).toBe('fail');
    });

  test('a member that is no string keeps the valid members', () => {
    const head = inv('head', { [MANIFEST_PATH]: manifest({ Sheet: { members: ['m0', 7] } }) });
    expect(routeIds(head, 'automation')).toEqual(['automation:Sheet#m0']);
  });
});

const parity = (ref: unknown): string => JSON.stringify({ ref });

describe('the adapter ref members of the parity contract', () => {
  const base = inv('base', {
    [PARITY_PATH]: parity({ paired: ['focus', 'save'], deferredInVue: { print: 'reason' } }),
  });

  test('control: paired and deferred members are complete', () => {
    expect(base.complete).toBe(true);
    expect(routeIds(base, 'ref')).toEqual(['ref:focus', 'ref:print', 'ref:save']);
    expect(base.routes.find((r) => r.id === 'ref:print')?.adapters).toEqual(['react']);
    expect(base.routes.find((r) => r.id === 'ref:focus')?.adapters).toEqual(['react', 'vue']);
  });

  test(`${REGISTRY_LIMIT} members are complete; one more, deferred included, is incomplete`, () => {
    const atLimit = inv('base', { [PARITY_PATH]: parity({ paired: members(REGISTRY_LIMIT) }) });
    expect(atLimit.complete).toBe(true);
    expect(routeIds(atLimit, 'ref')).toHaveLength(REGISTRY_LIMIT);
    const over = inv('head', {
      [PARITY_PATH]: parity({ paired: members(REGISTRY_LIMIT), deferredInVue: { extra: 'r' } }),
    });
    expect(over.complete).toBe(false);
    expect(verdict(atLimit, over).verdict).toBe('fail');
  });

  const malformed: Record<string, [string, SkipReason]> = {
    'text that does not parse': ['{"ref": ', 'unreadable'],
    'a root that is no object': ['"ref"', 'unreadable'],
    'a ref that is no object': [parity(['focus']), 'parse-limit'],
    'paired members that are no array': [parity({ paired: 'focus' }), 'parse-limit'],
    'a paired member that is no string': [parity({ paired: ['focus', null] }), 'parse-limit'],
    'deferred members that are no object': [
      parity({ paired: ['focus'], deferredInVue: ['print'] }),
      'parse-limit',
    ],
  };

  for (const [name, [text, reason]] of Object.entries(malformed))
    test(`${name} is incomplete and fails the comparison`, () => {
      const head = inv('head', { [PARITY_PATH]: text });
      expect(head.complete).toBe(false);
      expect(head.skipped).toEqual([{ path: PARITY_PATH, reason }]);
      expect(verdict(base, head).verdict).toBe('fail');
    });
});

const MENUS_PATH = 'packages/core/src/editor/chrome-menus.ts';
const MENUS = `
const item = (slot: string, shortcut?: string) =>
  shortcut === undefined ? { kind: 'item', slot } : { kind: 'item', slot, shortcut };
const SEPARATOR = { kind: 'separator' } as const;
export const CHROME_MENUS = [
  { id: 'file', labelKey: 'f', entries: [item('file.open'), item('file.save', 'Mod+S')] },
  { id: 'format', labelKey: 'm', entries: [
    item('font.bold', 'Mod+B'),
    SEPARATOR,
    { kind: 'submenu', labelKey: 's', paths: null, items: [
      item('alignment.left'),
      { kind: 'item', slot: 'alignment.right' },
    ] },
  ] },
];
`;
const LITERAL_ROWS = [
  'menu:CHROME_MENUS/file:file.open',
  'menu:CHROME_MENUS/file:file.save',
  'menu:CHROME_MENUS/format:alignment.left',
  'menu:CHROME_MENUS/format:alignment.right',
  'menu:CHROME_MENUS/format:font.bold',
];
/** The menus with declarations before the registry and an entry after `font.bold`. */
const menus = (declarations: string, entry: string): string =>
  MENUS.replace('export const CHROME_MENUS', `${declarations}\nexport const CHROME_MENUS`).replace(
    "item('font.bold', 'Mod+B'),",
    `item('font.bold', 'Mod+B'), ${entry},`
  );

describe('the menu row registry', () => {
  const base = inv('base', { [MENUS_PATH]: MENUS });

  test('control: literal menus, separators and nested rows are complete, each row once', () => {
    expect(base.complete).toBe(true);
    expect(routeIds(base, 'menu')).toEqual(LITERAL_ROWS);
    expect(base.routes.find((r) => r.id.endsWith('file.save'))!.binding).toBe('Mod+S');
    expect(verdict(base, base).verdict).toBe('pass');
  });

  test('control: a literal row keeps the facts of the plain row reader', () => {
    const plain = inv('plain', { [MENUS_PATH]: MENUS.replace('CHROME_MENUS', 'OTHER_MENUS') });
    const fingerprints = (i: Inventory, unit: string): string[] =>
      i.routes
        .filter((r) => r.source === 'menu')
        .map((r) => `${r.id.replace(unit, 'U')}|${r.binding}|${r.fingerprint}`);
    expect(fingerprints(base, 'CHROME_MENUS')).toEqual(fingerprints(plain, 'OTHER_MENUS'));
  });

  const resolved: Record<string, [string, string, string]> = {
    'a constant slot': ["const ITALIC = 'font.italic' as const;", 'item(ITALIC)', 'format'],
    'an object row with a constant slot': [
      "const ITALIC = 'font.italic';",
      "{ kind: 'item', slot: ITALIC }",
      'format',
    ],
    'an alias of the row factory': ['const row = item;', "row('font.italic')", 'format'],
    'a spread of a constant list': ["const EXTRA = [item('font.italic')];", '...EXTRA', 'format'],
    'a constant row': ["const ITALIC_ROW = item('font.italic');", 'ITALIC_ROW', 'format'],
    'nested rows held in a constant': [
      "const EXTRA = [item('font.italic')];",
      "{ kind: 'submenu', labelKey: 'x', paths: null, items: EXTRA }",
      'format',
    ],
  };

  for (const [name, [declarations, entry, menu]] of Object.entries(resolved))
    test(`${name} gives its route, and the new route fails the comparison`, () => {
      const head = inv('head', { [MENUS_PATH]: menus(declarations, entry) });
      expect(head.complete).toBe(true);
      expect(routeIds(head, 'menu')).toEqual(
        [...LITERAL_ROWS, `menu:CHROME_MENUS/${menu}:font.italic`].sort()
      );
      const report = verdict(base, head);
      expect(report.verdict).toBe('fail');
      expect(report.findings.map((f) => f.code)).toContain('new-omission');
    });

  test('a constant chord gives the binding of the row', () => {
    const head = inv('head', {
      [MENUS_PATH]: menus("const CHORD = 'Mod+I';", "item('font.italic', CHORD)"),
    });
    expect(head.routes.find((r) => r.id.endsWith(':font.italic'))!.binding).toBe('Mod+I');
  });

  test('entries held in a constant take the id of their menu', () => {
    const head = inv('head', {
      [MENUS_PATH]: MENUS.replace(
        "entries: [item('file.open'), item('file.save', 'Mod+S')]",
        'entries: FILE_ROWS'
      ).replace(
        'export const CHROME_MENUS',
        "const FILE_ROWS = [item('file.open'), item('file.save', 'Mod+S')];\nexport const CHROME_MENUS"
      ),
    });
    expect(head.complete).toBe(true);
    expect(routeIds(head, 'menu')).toEqual(LITERAL_ROWS);
  });

  test('a menu held in a constant gives its rows the menu id', () => {
    const head = inv('head', {
      [MENUS_PATH]: MENUS.replace(
        'export const CHROME_MENUS = [',
        "const VIEW = { id: 'view', labelKey: 'v', entries: [item('view.zoomIn')] };\nexport const CHROME_MENUS = [VIEW,"
      ),
    });
    expect(head.complete).toBe(true);
    expect(routeIds(head, 'menu')).toContain('menu:CHROME_MENUS/view:view.zoomIn');
  });

  const gaps: Record<string, [string, string]> = {
    'a computed slot': ["const kind = 'italic';", "item('font.' + kind)"],
    'a spread of a call': ["const slots = ['font.italic'];", '...slots.map((s) => item(s))'],
    'a slot in a variable that can change': ["let SLOT = 'font.italic';", 'item(SLOT)'],
    'an unknown row kind': ['', "{ kind: 'group', slot: 'font.italic' }"],
    'an object spread': [
      "const BASE_ROW = { kind: 'item' };",
      "{ ...BASE_ROW, slot: 'font.italic' }",
    ],
    'a call of no row factory': ['', "make('font.italic')"],
    'a computed chord': ["const mod = 'Mod';", "item('font.italic', mod + '+I')"],
    'an unknown name': ['', 'IMPORTED_ROW'],
  };

  for (const [name, [declarations, entry]] of Object.entries(gaps))
    test(`${name} makes the inventory incomplete and keeps the literal rows`, () => {
      const head = inv('head', { [MENUS_PATH]: menus(declarations, entry) });
      expect(head.complete).toBe(false);
      expect(head.skipped).toEqual([{ path: MENUS_PATH, reason: 'parse-limit' }]);
      expect(routeIds(head, 'menu')).toEqual(LITERAL_ROWS);
      expect(verdict(base, head).verdict).toBe('fail');
    });

  test('a changed row factory changes every row that it makes, and only those', () => {
    const head = inv('head', {
      [MENUS_PATH]: MENUS.replace(
        "{ kind: 'item', slot }",
        "{ kind: 'item', slot: slot === 'file.open' ? 'font.bold' : slot }"
      ),
    });
    const changed = head.routes
      .filter((r) => base.routes.find((b) => b.id === r.id)?.fingerprint !== r.fingerprint)
      .map((r) => r.id);
    // The object row `alignment.right` has no factory.
    expect(changed).toEqual(LITERAL_ROWS.filter((id) => !id.endsWith('alignment.right')));
  });

  test('a spread in a menu makes the inventory incomplete', () => {
    const head = inv('head', {
      [MENUS_PATH]: MENUS.replace(
        'export const CHROME_MENUS',
        "const MORE = { entries: [item('font.bold')] };\nexport const CHROME_MENUS"
      ).replace("item('file.save', 'Mod+S')] },", "item('file.save', 'Mod+S')], ...MORE },"),
    });
    expect(head.complete).toBe(false);
    expect(verdict(base, head).verdict).toBe('fail');
  });

  test('menus or entries that are no literal list are incomplete', () => {
    for (const text of [
      MENUS.replace(
        /export const CHROME_MENUS = \[[\s\S]*\];/,
        'export const CHROME_MENUS = build();'
      ),
      MENUS.replace("entries: [item('file.open'), item('file.save', 'Mod+S')]", 'entries: build()'),
      MENUS.replace("{ id: 'file',", '{ id: FILE_ID,'),
    ]) {
      const head = inv('head', { [MENUS_PATH]: text });
      expect(head.complete).toBe(false);
      expect(verdict(base, head).verdict).toBe('fail');
    }
  });

  const rows = (n: number): string =>
    `const item = (slot: string) => ({ kind: 'item', slot });\nexport const CHROME_MENUS = [{ id: 'm', entries: [${Array.from(
      { length: n },
      (_, i) => `item('s.r${i}')`
    ).join(', ')}] }];\n`;

  test(`${REGISTRY_LIMIT} rows are complete; one more is incomplete, never a silent slice`, () => {
    const atLimit = inv('base', { [MENUS_PATH]: rows(REGISTRY_LIMIT) });
    expect(atLimit.complete).toBe(true);
    expect(routeIds(atLimit, 'menu')).toHaveLength(REGISTRY_LIMIT);
    const over = inv('head', { [MENUS_PATH]: rows(REGISTRY_LIMIT + 1) });
    expect(over.complete).toBe(false);
    expect(over.skipped).toEqual([{ path: MENUS_PATH, reason: 'parse-limit' }]);
  });
});

describe('the shared flow of a slot dispatcher', () => {
  const COMMANDS = 'packages/core/src/editor/commands.ts';
  const TWO = `export const CHROME_GROUPS = [{ id: 'font', controls: [{ id: 'bold' }, { id: 'italic' }] }];\n`;
  const tree = (pre: string, bold = "toggle(editor, 'bold')", ready = 'editor.ready'): Inventory =>
    inv('d', {
      [CONTROLS]: TWO,
      [COMMANDS]: `
function toggle(editor: any, which: string): void { editor.toggle(which); }
function available(editor: any): boolean { return ${ready}; }
export function runSlot(editor: any, id: string): void {
  ${pre}
  switch (id) {
    case 'font.bold':
      return ${bold};
    case 'font.italic':
      return toggle(editor, 'italic');
  }
}`,
    });
  const changed = (a: Inventory, b: Inventory): string[] =>
    b.routes
      .filter((r) => a.routes.find((x) => x.id === r.id)?.fingerprint !== r.fingerprint)
      .map((r) => r.id);

  test('control: a changed case changes the route of its slot only', () => {
    expect(changed(tree(''), tree('', "toggle(editor, 'other')"))).toEqual(['toolbar:font.bold']);
    const guard = 'if (!available(editor)) return;';
    expect(changed(tree(guard), tree(guard, "toggle(editor, 'other')"))).toEqual([
      'toolbar:font.bold',
    ]);
  });

  test('an early return before the switch changes every slot of the dispatcher', () => {
    expect(changed(tree(''), tree("if (id === 'font.bold') return;"))).toEqual([
      'toolbar:font.bold',
      'toolbar:font.italic',
    ]);
  });

  test('a helper of the shared flow is a handler, and its body is a dependency', () => {
    const guard = 'if (!available(editor)) return;';
    const before = tree(guard);
    expect(before.routes.find((r) => r.id === 'toolbar:font.italic')!.handlers).toEqual([
      `${COMMANDS}#available`,
      `${COMMANDS}#runSlot`,
      `${COMMANDS}#toggle`,
    ]);
    expect(changed(before, tree(guard, undefined, '!editor.busy'))).toEqual([
      'toolbar:font.bold',
      'toolbar:font.italic',
    ]);
  });
});

describe('the namespace of an automation member', () => {
  const api = (entry: Record<string, unknown>): Inventory =>
    inv('api', { [MANIFEST_PATH]: manifest({ Range: { ...entry, members: ['select'] } }) });
  const fp = (i: Inventory): string =>
    i.routes.find((r) => r.id === 'automation:Range#select')!.fingerprint;

  test('a changed namespace changes the fingerprint', () => {
    expect(fp(api({ namespace: 'other' }))).not.toBe(fp(api({ namespace: 'workbook' })));
  });

  test('control: the default namespace keeps the fingerprint of a member with none', () => {
    expect(fp(api({ namespace: 'workbook' }))).toBe(fp(api({})));
  });
});
