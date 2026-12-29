// A typed entry never replaces a value that the user does not see. A sheet opens with a cell that
// shows as its active cell, also when `x:selection/@activeCell` (`CT_Selection`, ECMA-376 Part 1,
// 18.3.1.78) names a cell in a hidden row or column (`x:row/@hidden`, 18.3.1.73, and `x:col/@hidden`,
// 18.3.1.13), and an entry in a hidden active cell is refused with `hidden-entry`. Each case saves the
// workbook and reads the cells again.

import { afterEach, describe, expect, test } from 'bun:test';
import { buildXlsx, c, row, type FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import {
  connectEditor,
  refusalText,
  type ClientMessage,
  type XlsxEditorInstance,
} from '../index.ts';
import {
  attr,
  child,
  formatCellRef,
  parseCellRef,
  readXlsx,
  sheetIndex,
  workbookIndex,
  WorkbookDocumentStore,
  writeXlsx,
  xmlPartOf,
} from '../../store/index.ts';
import type { Element } from '../../store/package/tree.ts';
import { indexTree } from '../../store/workbook/sheet-index.ts';
import { ManualScheduler, opened } from '../connection/__tests__/harness.ts';
import { readZip, strFromU8 } from '../../../../ooxml-core/src/zip.ts';
import { nextShownRow } from '../hidden-rows.ts';
import { shownPlace } from '../shown-cells.ts';
import { flushEditor } from './flush-editor.ts';
import { mountConnected } from './connected-mount.ts';
import en from '../../../../i18n/en.json';

let viewers: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const v of viewers) v.destroy();
  viewers = [];
});

const HIDDEN = 'hidden="1"';
const at = (ref: string) => {
  const { row: r, col } = parseCellRef(ref)!;
  return { row: r, col };
};

interface Lines {
  /** The hidden rows, 1-based, with their `x:row` attributes. */
  readonly rows?: Readonly<Record<number, string>>;
  readonly cols?: string;
  readonly view?: string;
  readonly more?: Partial<FixtureSheet>;
}

/** Rows 1 to 12 of columns A to D: each cell holds its row times 10 plus its column. */
const sheet = ({ rows = {}, cols, view, more }: Lines, name = 'Log'): FixtureSheet => ({
  name,
  headings: true,
  cols,
  viewChildren: view,
  rows: Array.from({ length: 12 }, (_, i) => i + 1)
    .map((r) =>
      row(
        r,
        ['A', 'B', 'C', 'D'].map((col, i) => c(`${col}${r}`, r * 10 + i)),
        rows[r] ?? ''
      )
    )
    .join(''),
  ...more,
});

/** A log with a frozen header in row 5. A filter keeps rows 9 and 11. */
const FILTERED: Lines = {
  rows: { 6: HIDDEN, 7: HIDDEN, 8: HIDDEN, 10: HIDDEN, 12: HIDDEN },
  view:
    '<pane ySplit="5" topLeftCell="A6" activePane="bottomLeft" state="frozen"/>' +
    '<selection pane="bottomLeft" activeCell="A6" sqref="A6"/>',
  more: {
    beforeMerges:
      '<autoFilter ref="A5:D12"><filterColumn colId="0"><filters><filter val="90"/><filter val="110"/></filters></filterColumn></autoFilter>',
  },
};
const select = (active: string, sqref = active) =>
  `<selection activeCell="${active}" sqref="${sqref}"/>`;
const ALL_HIDDEN: Lines = {
  rows: {},
  view: select('A6'),
  more: { rows: row(6, [c('A6', 60)], HIDDEN), formatPr: 'defaultRowHeight="0" customHeight="1"' },
};

async function open(...sheets: FixtureSheet[]) {
  const bytes = buildXlsx({ sheets });
  const m = await mountConnected(viewers, bytes);
  const v = m.viewer;
  const W = m.win as unknown as typeof globalThis;
  const fire = (el: HTMLElement, type: 'keydown', init: KeyboardEventInit) =>
    el.dispatchEvent(new W.KeyboardEvent(type, { bubbles: true, cancelable: true, ...init }));
  /** Press a key where the keyboard is: in the open cell editor, else on the grid. */
  const key = (k: string, init: KeyboardEventInit = {}) => {
    fire(v.snapshot().editing ? m.input : m.scroller, 'keydown', { key: k, ...init });
    flushEditor(v);
  };
  const live = () =>
    m.scroller.ownerDocument.querySelector('[aria-live]')?.textContent?.trim() ?? '';
  return { ...m, v, W, bytes, key, live, ref: () => v.snapshot().selectionRef };
}

/** The value of each cell of a saved workbook, as `Sheet!A1`. */
function values(bytes: Uint8Array): Record<string, string> {
  const r = readXlsx(bytes);
  if (!r.ok) throw new Error('the saved file did not open');
  const out: Record<string, string> = {};
  for (const s of workbookIndex(r.pkg)!.sheets)
    for (const e of sheetIndex(xmlPartOf(r.pkg, s.partName)!).cells.values()) {
      const text = child(e.el, 'x:v')?.children[0];
      out[`${s.name}!${formatCellRef(e)}`] = text?.type === 'text' ? text.value : '';
    }
  return out;
}

/** The cells that the workbook of the editor holds in another way than `bytes`. */
function changes(v: XlsxEditorInstance, bytes: Uint8Array): Record<string, string | undefined> {
  const [before, after] = [values(bytes), values(v.save()!)];
  const refs = new Set([...Object.keys(before), ...Object.keys(after)]);
  return Object.fromEntries(
    [...refs].filter((ref) => before[ref] !== after[ref]).map((ref) => [ref, after[ref]])
  );
}

/** The text of each part of a package. */
const partsOf = (bytes: Uint8Array) => {
  const r = readZip(bytes);
  if (!r.ok) throw new Error(r.reason);
  return Object.fromEntries([...r.entries].map(([name, part]) => [name, strFromU8(part)]));
};

/** The parts that a save with no edit writes, straight from the store. */
const untouched = (bytes: Uint8Array) => {
  const r = readXlsx(bytes);
  if (!r.ok) throw new Error('the workbook did not open');
  return partsOf(writeXlsx(r.pkg));
};

const refused = (v: XlsxEditorInstance) => v.snapshot().refusal?.code;

describe('the active cell that a sheet opens with', () => {
  test('a filtered log takes the next record that shows, and the typed value goes there', async () => {
    const s = await open(sheet(FILTERED));
    expect(s.ref()).toBe('A9');
    expect(s.v.snapshot().activeCell).toEqual({ ref: 'A9', content: '90' });
    s.key('7');
    s.key('Enter');
    expect(changes(s.v, s.bytes)).toEqual({ 'Log!A9': '7' });
    expect(s.ref()).toBe('A11');
    // The undo selects the cell of the entry again, not the hidden cell of the file.
    expect(s.v.undo().ok).toBe(true);
    expect(s.ref()).toBe('A9');
    expect(changes(s.v, s.bytes)).toEqual({});
  });

  test('an open changes nothing: no undo step, and the file keeps its selection', async () => {
    const s = await open(sheet(FILTERED));
    const { canUndo, revision } = s.v.snapshot();
    expect([canUndo, revision]).toEqual([false, 0]);
    const saved = partsOf(s.v.save()!);
    expect(saved).toEqual(untouched(s.bytes));
    expect(saved['/xl/worksheets/sheet1.xml']).toContain('activeCell="A6" sqref="A6"');
  });

  test('a change of the sheet does the same, and a later one keeps the selection', async () => {
    const s = await open(sheet({}, 'First'), sheet(FILTERED));
    expect(s.v.setActiveSheet(1)).toBe(true);
    expect(s.ref()).toBe('A9');
    s.key('7');
    s.key('Enter');
    expect(changes(s.v, s.bytes)).toEqual({ 'Log!A9': '7' });
    s.v.select(at('B11'));
    s.v.setActiveSheet(0);
    s.v.setActiveSheet(1);
    expect(s.ref()).toBe('B11');
  });

  const COLS = '<cols><col min="1" max="2" width="9" hidden="1"/></cols>';
  const cases: readonly (readonly [string, Lines, string, string])[] = [
    [
      'a row of height 0',
      { rows: { 6: 'ht="0" customHeight="1"' }, view: select('A6') },
      'A7',
      'A7',
    ],
    ['a hidden column', { cols: COLS, view: select('A6') }, 'C6', 'C6'],
    [
      'a column of width 0',
      { cols: '<cols><col min="1" max="1" width="0" customWidth="1"/></cols>', view: select('A6') },
      'B6',
      'B6',
    ],
    [
      'a hidden row and column',
      { rows: { 6: HIDDEN }, cols: COLS, view: select('B6') },
      'C7',
      'C7',
    ],
    [
      'the last column',
      { cols: '<cols><col min="4" max="16384" width="9" hidden="1"/></cols>', view: select('D6') },
      'C6',
      'C6',
    ],
    ['no x:selection, with row 1 hidden', { rows: { 1: HIDDEN } }, 'A2', 'A2'],
    [
      'a range with a cell that shows',
      { rows: { 6: HIDDEN }, view: select('A6', 'A6:B8') },
      'A7',
      'A6:B8',
    ],
    [
      'a range that shows only before it',
      { rows: { 6: HIDDEN }, view: select('A6', 'A4:A6') },
      'A5',
      'A4:A6',
    ],
    [
      'a range that shows no cell',
      { rows: { 6: HIDDEN, 7: HIDDEN }, view: select('A6', 'A6:B7') },
      'A8',
      'A8',
    ],
    [
      'several ranges, the active one with a cell that shows',
      {
        rows: { 6: HIDDEN },
        view: '<selection activeCell="A6" activeCellId="1" sqref="C2 A6:A7 D9"/>',
      },
      'A7',
      'C2 A6:A7 D9',
    ],
    [
      'a frozen band whose first row is hidden',
      {
        rows: { 3: HIDDEN },
        view:
          '<pane ySplit="2" topLeftCell="A8" activePane="topLeft" state="frozen"/>' + select('A1'),
        more: { viewAttrs: 'topLeftCell="A3"' },
      },
      'A4',
      'A4',
    ],
    [
      'a merged range whose first row is hidden, which shows',
      { rows: { 6: HIDDEN }, view: select('A6', 'A6:B7'), more: { merges: ['A6:B7'] } },
      'A6',
      'A6:B7',
    ],
    ['a cell that shows', { rows: { 6: HIDDEN }, view: select('B9', 'B6:B9') }, 'B9', 'B6:B9'],
  ];
  for (const [name, lines, active, ref] of cases)
    test(`${name}: ${active} is active`, async () => {
      const s = await open(sheet(lines));
      expect([s.v.snapshot().activeCell?.ref, s.ref()]).toEqual([active, ref]);
      s.key('7');
      s.key('Enter');
      expect(changes(s.v, s.bytes)).toEqual({ [`Log!${active}`]: '7' });
    });
});

describe('an entry in a hidden active cell', () => {
  test('with no cell that shows, each way to type is refused, and nothing changes', async () => {
    const s = await open(sheet(ALL_HIDDEN));
    expect(s.ref()).toBe('A6');
    for (const k of ['7', '=', 'Backspace', 'F2', 'Process']) {
      s.v.dismissRefusal();
      s.key(k);
      expect([k, refused(s.v), s.v.snapshot().editing]).toEqual([k, 'hidden-entry', false]);
    }
    s.v.dismissRefusal();
    s.scroller.dispatchEvent(new s.W.Event('compositionstart', { bubbles: true }));
    expect(refused(s.v)).toBe('hidden-entry');
    for (const enter of [() => s.v.beginEdit('7'), () => s.v.setEditText('7')]) {
      const r = enter();
      expect(r.ok ? null : r.refusal).toEqual({ code: 'hidden-entry', subject: 'A6' });
    }
    // A move after the refused entry is refused too (`held-entry.ts`).
    expect(s.v.commitEdit('down')).toEqual({
      ok: false,
      refusal: { code: 'hidden-entry', subject: 'A6' },
    });
    expect(s.v.snapshot().canUndo).toBe(false);
    expect(partsOf(s.v.save()!)).toEqual(untouched(s.bytes));
  });

  test('the refusal names the cell, and repeated keys say it once', async () => {
    const s = await open(sheet(ALL_HIDDEN));
    s.key('7');
    const said = en.editing.refused['hidden-entry'].replace('{subject}', 'A6');
    expect(s.live()).toBe(said);
    const first = s.scroller.ownerDocument.querySelector('[aria-live]')!.textContent;
    s.key('8');
    expect(s.scroller.ownerDocument.querySelector('[aria-live]')!.textContent).toBe(first);
    const t = (key: string) =>
      key.split('.').reduce<unknown>((o, k) => (o as Record<string, unknown>)[k], en) as string;
    expect(refusalText({ code: 'hidden-entry' }, t)).toBe(
      en.editing.refusedUnnamed['hidden-entry']
    );
  });

  test('view mode keeps its own refusal', async () => {
    const s = await open(sheet(ALL_HIDDEN));
    s.v.setMode('view');
    s.key('7');
    expect(refused(s.v)).toBe('view-mode');
  });

  test('a selection by reference or from code keeps the hidden cell, and an arrow leaves it', async () => {
    const s = await open(sheet(FILTERED));
    for (const go of [() => s.v.selectReference('A7').ok, () => s.v.select(at('A7'))]) {
      expect(go()).toBe(true);
      expect(s.ref()).toBe('A7');
      s.key('7');
      expect([refused(s.v), s.v.snapshot().editing]).toEqual(['hidden-entry', false]);
      s.key('ArrowDown');
      expect([s.ref(), refused(s.v)]).toEqual(['A9', undefined]);
    }
    expect(partsOf(s.v.save()!)).toEqual(untouched(s.bytes));
    // A range from code keeps its first corner as the active cell.
    s.v.select(at('A7'), at('A9'));
    expect([s.ref(), s.v.snapshot().activeCell?.ref]).toEqual(['A7:A9', 'A7']);
    // A write from code names its cell, so it is no typed entry.
    s.v.select(at('A7'));
    expect(s.v.enterValue('1').ok).toBe(true);
    expect(s.v.enterValue('2', at('A8')).ok).toBe(true);
    expect(changes(s.v, s.bytes)).toEqual({ 'Log!A7': '1', 'Log!A8': '2' });
  });

  test('a refused entry keeps a pending cut, and the paste moves the cells', async () => {
    const s = await open(sheet(FILTERED));
    const cut = s.v.cut();
    if (!cut.ok) throw new Error(cut.refusal.code);
    s.v.select(at('B7'));
    s.key('7');
    expect(refused(s.v)).toBe('hidden-entry');
    s.v.select(at('F9'));
    expect(s.v.paste(cut.content).ok).toBe(true);
    expect(changes(s.v, s.bytes)).toEqual({ 'Log!A9': undefined, 'Log!F9': '90' });
  });

  test('a row that a delete or a new height hides under the active cell refuses the entry', async () => {
    const s = await open(sheet({ rows: { 6: HIDDEN }, view: select('A5') }));
    expect(s.v.deleteRows().ok).toBe(true);
    // Row 6 is now row 5, still hidden, and row 5 is still active.
    expect(s.ref()).toBe('A5');
    s.key('7');
    expect(refused(s.v)).toBe('hidden-entry');
    s.v.undo();
    expect(s.v.snapshot().activeCell?.content).toBe('50');
    expect(s.v.setRowHeight(4, 4, 0).ok).toBe(true);
    s.key('7');
    expect(refused(s.v)).toBe('hidden-entry');
    s.v.undo();
    s.key('7');
    s.key('Enter');
    expect(changes(s.v, s.bytes)).toEqual({ 'Log!A5': '7' });
  });

  test('an undo that selects a hidden cell again refuses the next entry', async () => {
    const s = await open(sheet({ view: select('A5') }));
    s.key('7');
    s.key('Enter');
    s.v.select(at('B5'));
    expect(s.v.setRowHeight(4, 4, 0).ok).toBe(true);
    s.v.select(at('B8'));
    s.v.undo();
    s.v.redo();
    expect(s.ref()).toBe('B5');
    s.key('9');
    expect(refused(s.v)).toBe('hidden-entry');
    expect(changes(s.v, s.bytes)).toEqual({ 'Log!A5': '7' });
  });
});

describe('whole rows, whole columns, and the whole sheet', () => {
  const LINES: Lines = {
    rows: { 1: HIDDEN },
    cols: '<cols><col min="1" max="1" width="9" hidden="1"/></cols>',
    view: select('C3'),
  };
  const bands = [
    ['Mod+A', (s: Awaited<ReturnType<typeof open>>) => s.key('a', { ctrlKey: true }), 'B2'],
    ['C:D', (s: Awaited<ReturnType<typeof open>>) => s.v.selectReference('C:D'), 'C2'],
    ['3:4', (s: Awaited<ReturnType<typeof open>>) => s.v.selectReference('3:4'), 'B3'],
  ] as const;
  for (const [name, go, active] of bands)
    test(`${name}: the active cell is the first one that shows, ${active}`, async () => {
      const s = await open(sheet(LINES));
      go(s);
      expect(s.v.snapshot().activeCell?.ref).toBe(active);
      s.key('7');
      s.key('Enter');
      expect(changes(s.v, s.bytes)).toEqual({ [`Log!${active}`]: '7' });
    });
});

test('a connected editor sends nothing at the open or for a refused entry', async () => {
  const s = await open(sheet(FILTERED));
  const sent: ClientMessage[] = [];
  const r = connectEditor(s.v, {
    transport: { send: (m) => sent.push(m) },
    scheduler: new ManualScheduler(),
  });
  if (!r.ok) throw new Error(r.code);
  r.connection.receive(opened(1));
  const commands = () =>
    sent.flatMap((m) => (m.kind === 'command' && m.command.kind === 'edit' ? m.command.ops : []));
  expect(s.ref()).toBe('A9');
  s.v.select(at('A6'));
  s.key('7');
  expect(refused(s.v)).toBe('hidden-entry');
  expect(commands()).toEqual([]);
  s.key('ArrowDown');
  s.key('7');
  s.key('Enter');
  expect(commands()).toEqual([
    { op: 'setCellValue', sheet: 'Log', ref: 'A9', value: { type: 'number', value: 7 } },
  ]);
});

describe('the cost of the search', () => {
  const load = (fixture: Partial<FixtureSheet>) => {
    const r = readXlsx(buildXlsx({ sheets: [{ name: 'S', rows: '', ...fixture }] }));
    if (!r.ok) throw new Error('the workbook did not open');
    return new WorkbookDocumentStore(r.pkg);
  };
  const partOf = ({ package: pkg }: WorkbookDocumentStore) =>
    xmlPartOf(pkg, workbookIndex(pkg)!.sheets[0]!.partName)!;
  const hiddenRows = (n: number, from = 2) =>
    Array.from({ length: n }, (_, i) => row(from + i, [], HIDDEN)).join('');
  /** The first shown row (1-based) from row `from` on, and the records that the search reads. */
  function search(store: WorkbookDocumentStore, from: number, dir: 1 | -1 = 1, byDefault = false) {
    const work = { rows: 0 };
    const rule = { byDefault, hides: (el: Element) => attr(el, 'hidden') === '1' };
    const { tree } = indexTree(sheetIndex(partOf(store)))!;
    const found = nextShownRow(tree, rule, from - 1, dir, work);
    return { found: found === undefined ? undefined : found + 1, rows: work.rows };
  }

  test('it reads each stored hidden row once, and then only the rows near an edit', () => {
    const store = load({ rows: row(1, [c('A1', 1)]) + hiddenRows(200_000) });
    const first = search(store, 2);
    expect(first.found).toBe(200_002);
    expect(first.rows).toBeLessThanOrEqual(200_100);
    // The first and the last leaf of the run hold a shown row, so only they are read again.
    expect(search(store, 2)).toEqual({ found: 200_002, rows: expect.any(Number) });
    expect(search(store, 2).rows).toBeLessThanOrEqual(64);
    expect(search(store, 200_001, -1).found).toBe(1);
    expect(search(store, 200_001, -1).rows).toBeLessThanOrEqual(64);
    for (const ref of ['A1', 'A100000', 'A200002']) {
      const value = { type: 'number', value: 2 } as const;
      expect(store.transact([{ op: 'setCellValue', sheet: 'S', ref, value }]).ok).toBe(true);
      const again = search(store, 2);
      expect(again.found).toBe(200_002);
      expect(again.rows).toBeLessThanOrEqual(128);
    }
  });

  test('rows that no x:row states are passed in one step', () => {
    const store = load({ rows: row(900_000, []) });
    for (const [from, dir] of [
      [2, 1],
      [1_048_576, -1],
    ] as const) {
      const { found, rows } = search(store, from, dir, true);
      expect(found).toBe(900_000);
      expect(rows).toBeLessThanOrEqual(2);
    }
    expect(search(store, 900_001, 1, true)).toEqual({ found: undefined, rows: 0 });
    expect(search(store, 2)).toEqual({ found: 2, rows: 0 });
  });

  test('it equals a walk over the lines, in both directions', () => {
    let seed = 7;
    const next = () => (seed = (seed * 1103515245 + 12345) % 2 ** 31) / 2 ** 31;
    for (const byDefault of [false, true]) {
      const state = Array.from({ length: 1200 }, (_, i) =>
        next() < (Math.floor(i / 150) % 2 ? 0.97 : 0.2) ? (next() < 0.6 ? 'hidden' : 'none') : 'row'
      );
      const store = load({
        rows: state
          .map((kind, i) =>
            kind === 'none' ? '' : row(i + 1, [], kind === 'hidden' ? HIDDEN : '')
          )
          .join(''),
      });
      const shows = (r: number) =>
        r > state.length
          ? !byDefault
          : state[r - 1] === 'row' || (state[r - 1] === 'none' && !byDefault);
      for (let r = 1; r <= state.length + 3; r += 1)
        for (const dir of [1, -1] as const) {
          let want: number | undefined = r;
          while (want >= 1 && want <= state.length + 3 && !shows(want)) want += dir;
          if (want < 1 || want > state.length + 3) want = undefined;
          expect([r, dir, search(store, r, dir, byDefault).found]).toEqual([r, dir, want]);
        }
    }
  });

  test('the place of a hidden cell is the next one that shows, else the last one before', () => {
    const formatPr = 'defaultRowHeight="0" customHeight="1"';
    const place = (rows: string, ref: string) => {
      const found = shownPlace(partOf(load({ rows, formatPr })))!(at(ref));
      return found && formatCellRef(found);
    };
    const far = row(900_000, [], 'ht="15" customHeight="1"');
    expect(place(far, 'A2')).toBe('A900000');
    expect(place(far, 'A1000000')).toBe('A900000');
    expect(place(hiddenRows(3), 'A2')).toBeUndefined();
  });
});
