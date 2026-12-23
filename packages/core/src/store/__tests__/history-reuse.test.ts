// The charge that an immediate undo or redo reuses (change `workbook-action-performance`, task
// 4.3). A commit charges its entry in both directions. While the package is the one that this
// charge read, a move of that entry swaps the directions and reads no node (`KnownCharge`,
// `history-record.ts`). Each reused charge here equals a new charge of the moved entry, in each
// field. Every other move charges the entry again: an older entry, an entry after another edit,
// and an entry that is not exact (`HistoryCharge.exact`), because its moves make copies or because
// it keeps room for the stale flag. A move that removes a row numbers each row without `@r` in a
// copy, so an entry that holds such a row can be charged again too.
//
// The content, by ECMA-376 Part 1: `x:row` (`CT_Row`, 18.3.1.73) in `x:sheetData`
// (`CT_SheetData`, 18.3.1.80), the shared string table `x:sst` (`CT_Sst`, 18.4.9), the styles part
// `x:styleSheet` (`CT_Stylesheet`, 18.8.39), `x:calcPr/@fullCalcOnLoad` (`CT_CalcPr`, 18.2.2) and
// extension content in `x:extLst` (`CT_ExtensionList`, 18.2.10).

import { afterEach, describe, expect, test } from 'bun:test';
import {
  buildXlsx,
  c,
  row,
  type FixtureWorkbook,
} from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx, type XlsxPackage } from '../package/package.ts';
import { serializeXmlPart } from '../package-write/serialize.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import { inverseCharge } from '../store/history-charge.ts';
import { KnownCharge, type ChargeReuse, type HistoryCharge } from '../store/history-record.ts';
import { applyOps, type WorkbookOp } from '../store/ops.ts';
import { workbookIndex } from '../workbook/workbook-index.ts';
import { workProbeTestRecorder } from '../work-probe.ts';
import { block, history, sheetText, value, workbook } from './history-charge-helpers.ts';
import { items, reapply, set, clear, NAME } from './table-edit-filter-helpers.ts';

const probe = workProbeTestRecorder();
afterEach(() => {
  history.reuse(undefined);
  history.grow(0);
});

/** Collects garbage until no `refs` hold, for ten turns at most; tells which ones still hold. */
async function stillHeld(refs: readonly WeakRef<object>[]): Promise<boolean[]> {
  for (let i = 0; i < 10 && refs.some((r) => r.deref()); i += 1) {
    await Bun.sleep(0);
    Bun.gc(true);
  }
  return refs.map((r) => r.deref() !== undefined);
}

type Move = 'undo' | 'redo';
const ROUNDS: readonly Move[] = ['undo', 'redo', 'undo', 'redo'];

function read(book: FixtureWorkbook): XlsxPackage {
  const r = readXlsx(buildXlsx(book));
  if (!r.ok) throw new Error('the workbook did not read');
  return r.pkg;
}

/** Sheets S and T with numbers and a formula; `more` adds or replaces workbook content. */
const book = (more: Partial<FixtureWorkbook> = {}): XlsxPackage =>
  read({
    sheets: ['S', 'T'].map((name) => ({
      name,
      dimension: 'A1:C3',
      rows: [1, 2, 3]
        .map((r) => row(r, [c(`A${r}`, r), c(`B${r}`, r * 2, { f: `A${r}*2` }), c(`C${r}`, 7)]))
        .join(''),
    })),
    ...more,
  });

/** The same sheets with no `@r` on a row or a cell (`CT_Row`, 18.3.1.73; `CT_Cell`, 18.3.1.4). */
const IMPLICIT: FixtureWorkbook['sheets'] = ['S', 'T'].map((name) => ({
  name,
  dimension: 'A1:C3',
  rows: [1, 2, 3]
    .map((r) => `<row><c><v>${r}</v></c><c><f>A${r}*2</f><v>${r * 2}</v></c><c><v>7</v></c></row>`)
    .join(''),
}));

const FLAGGED = { calcPr: 'calcId="191029" fullCalcOnLoad="1"' };

/** `pkg` with no styles part: no relationship and no content type names one. */
function withoutStyles(pkg: XlsxPackage): XlsxPackage {
  const r = applyOps(pkg, [{ op: 'restoreStyles', part: null }], true);
  if (!r.ok || workbookIndex(r.pkg)!.stylesPart) throw new Error('the styles part stayed');
  return r.pkg;
}

/** The content of each part, except the parts named in `skip`. */
const contentOf = (pkg: XlsxPackage, ...skip: string[]): Map<string, string | Uint8Array> =>
  new Map(
    [...pkg.parts]
      .filter(([name]) => !skip.includes(name))
      .map(([name, p]) => [name, p.kind === 'xml' ? serializeXmlPart(p.xml) : p.bytes])
  );

/**
 * Makes one move. `reused` tells that the move reused a charge, and then the move read no node
 * and no slot for its charge, and the charge equals a new one in each field.
 */
function step(
  store: WorkbookDocumentStore,
  move: Move
): { readonly reused: boolean; readonly read: number; readonly charge?: number } {
  const seen: ChargeReuse[] = [];
  history.reuse((r) => seen.push(r));
  probe.reset();
  const result = store[move]();
  const work = probe.snapshot();
  history.reuse(undefined);
  expect(result).toMatchObject({ ok: true });
  expect(work.historyChargeReuses).toBe(seen.length);
  const read = work.historyChargeNodes + work.historyChargeSlots;
  if (seen.length === 0) return { reused: false, read };
  expect([seen.length, read]).toEqual([1, 0]);
  const { inverse, after, meta, charge } = seen[0]!;
  expect(after).toBe(store.package);
  expect(charge).toEqual(inverseCharge(inverse, after, meta));
  return { reused: true, read, charge: charge.undo };
}

/** Whether each move reused a charge; a move that did not read nodes or slots for a new one. */
const reuses = (store: WorkbookDocumentStore, moves: readonly Move[]): boolean[] =>
  moves.map((move) => {
    const { reused, read } = step(store, move);
    expect(read > 0).toBe(!reused);
    return reused;
  });

function chargeAt(pkg: XlsxPackage, ops: readonly WorkbookOp[]): HistoryCharge {
  const r = applyOps(pkg, ops);
  if (!r.ok) throw new Error(`refused: ${r.rejection.code}`);
  return inverseCharge(r.inverse, r.pkg);
}

const bold = (ref: string): WorkbookOp => ({
  op: 'applyFormat',
  sheet: 'S',
  ref,
  patch: { bold: true },
});
const formula = (ref: string, text: string): WorkbookOp => ({
  op: 'setCellValue',
  sheet: 'S',
  ref,
  value: { type: 'formula', text },
});
const insert: WorkbookOp = { op: 'insertRows', sheet: 'S', start: 2, count: 1 };
const merge: WorkbookOp = { op: 'mergeCells', sheet: 'S', ref: 'E1:F2' };
const addN: WorkbookOp = { op: 'addSheet', name: 'N', index: 1 };

describe('an immediate undo and redo', () => {
  const EDITS: readonly [string, WorkbookOp[]][] = [
    ['a number', [value('A1', 5)]],
    ['a far number, which widens the dimension', [value('J40', 5)]],
    ['the first text, or a new one', [value('A1', 'new')]],
    ['a text that the table can hold', [value('A1', 's0')]],
    ['texts, numbers and formulas', [value('A1', 'new'), value('B9', 1), formula('C9', 'A1&"x"')]],
    ['a clear of a formula', [{ op: 'clearValues', sheet: 'S', ref: 'B1:B3' }]],
    ['a format', [bold('A1:C2')]],
    ['a row insert', [insert]],
    ['a merge', [merge]],
    ['a column width', [{ op: 'setColumnWidth', sheet: 'S', first: 1, last: 2, width: 20 }]],
  ];
  const unknown = new TextEncoder().encode('<u:data xmlns:u="urn:unknown"><u:a b="1"/></u:data>');
  const BOOKS: readonly [string, () => XlsxPackage][] = [
    ['no shared string table', () => book()],
    ['a shared string table', () => book({ strings: ['s0', 's1'] })],
    ['the stale flag', () => book({ strings: ['s0'], ...FLAGGED })],
    [
      'unknown parts and extension content',
      () =>
        book({
          strings: ['s0'],
          extraParts: [
            ['xl/unknown/data.xml', 'application/xml', unknown, 'urn:unknown:data'],
            [
              'xl/unknown/data.bin',
              'application/octet-stream',
              new Uint8Array(64),
              'urn:unknown:b',
            ],
          ],
          sheets: [
            {
              name: 'S',
              rows:
                row(1, [c('A1', 1), c('B1', 2, { f: 'A1*2' })]) +
                '<row r="3"><c r="A3"><v>4</v></c><extLst><ext uri="{0}"/></extLst></row>',
              ext: '<ext uri="{1}"><u:x xmlns:u="urn:unknown" y="2"/></ext>',
            },
          ],
        }),
    ],
  ];
  for (const [name, make] of BOOKS)
    test(`reuses the charge in each direction, and gives the content back: ${name}`, () => {
      const pkg = make();
      let committed = 0;
      for (const [edit, ops] of EDITS) {
        const store = new WorkbookDocumentStore(pkg);
        const done = store.transact(ops, { label: edit });
        // A row that holds extension content refuses a structural edit.
        if (!done.ok) continue;
        committed += 1;
        // An undo keeps the strings that the edit appended to the table, and a move can set the
        // stale flag of the workbook part. Every other part comes back.
        const main = '/xl/workbook.xml';
        const table = '/xl/sharedStrings.xml';
        const before = contentOf(pkg, main, table);
        const after = contentOf(store.package, main);
        for (const move of ROUNDS) {
          const { reused, charge } = step(store, move);
          expect({ edit, move, reused }).toEqual({ edit, move, reused: true });
          // The history holds one entry: its bytes are the reused charge.
          expect(history.of(store)).toMatchObject({ bytes: charge, entries: 1 });
          if (move === 'undo') expect(contentOf(store.package, main, table)).toEqual(before);
          else expect(contentOf(store.package, main)).toEqual(after);
        }
      }
      expect(committed).toBeGreaterThanOrEqual(EDITS.length - 1);
    });

  test('reuses the charge of an entry that creates the styles part', () => {
    // The undo puts the part and its links back whole, so the moved entry holds them.
    // With a second format, the redo entry holds two revisions of a part that the package lacks.
    const italic: WorkbookOp = { ...bold('A2'), patch: { italic: true } } as WorkbookOp;
    for (const ops of [[bold('A1')], [bold('A1'), italic], [bold('A1'), value('B9', 1), italic]]) {
      const pkg = withoutStyles(book(FLAGGED));
      const charge = chargeAt(pkg, ops);
      expect([charge.undo, charge.redo]).toEqual([charge.again, charge.redoAgain]);
      expect([charge.staleRoom, charge.exact]).toEqual([0, true]);
      const store = new WorkbookDocumentStore(pkg);
      expect(store.transact(ops).ok).toBe(true);
      expect(step(store, 'undo')).toMatchObject({ reused: true, charge: charge.redo });
      expect(history.of(store).bytes).toBe(charge.redo);
      expect(reuses(store, ['redo', 'undo', 'redo'])).toEqual([true, true, true]);
    }
  });

  test('of 1,200 rows of numbers and texts read no node for the charge', () => {
    // The charge of the commit reads the new rows in both directions; the moves read none.
    const store = new WorkbookDocumentStore(workbook(3, 0));
    const ops = block(10, 1_200, 1).map((op, i) =>
      i % 2 && op.op === 'setCellValue' ? value(op.ref, `t${i}`) : op
    );
    probe.reset();
    expect(store.transact(ops).ok).toBe(true);
    expect(probe.snapshot().historyChargeNodes).toBeGreaterThan(12_000);
    expect(reuses(store, ROUNDS)).toEqual([true, true, true, true]);
  });

  test('keeps the selections, the label and the reference edit in the charge', () => {
    const at = { row: 0, col: 0 };
    const selection = {
      sheet: 'S',
      range: [0, 0, 0, 0] as const,
      active: at,
      anchor: at,
      focus: at,
    };
    const store = new WorkbookDocumentStore(book(FLAGGED));
    const options = {
      label: 'x'.repeat(400),
      selectionBefore: selection,
      selectionAfter: selection,
    };
    expect(store.transact([insert], options).ok).toBe(true);
    expect(reuses(store, ROUNDS)).toEqual([true, true, true, true]);
  });

  test('a refused edit, a dry run and an empty edit keep the charge: the package is the same', () => {
    const store = new WorkbookDocumentStore(book());
    expect(store.transact([value('A1', 5)]).ok).toBe(true);
    expect(store.transact([formula('A1', 'SUM(')]).ok).toBe(false);
    expect(store.dryRun([value('A2', 5)]).ok).toBe(true);
    expect(store.transact([]).ok).toBe(true);
    expect(store.transact([value('A1', 5)]).ok).toBe(true);
    expect(step(store, 'undo').reused).toBe(true);
  });

  test('an edit from a listener of the undo makes the charge stale', () => {
    // The listener runs while the undo publishes: its edit replaces the package of the charge.
    const store = new WorkbookDocumentStore(book());
    expect(store.transact([value('A1', 5)]).ok).toBe(true);
    let once = true;
    store.subscribe(() => {
      if (!once) return;
      once = false;
      expect(store.transact([value('C3', 9)]).ok).toBe(true);
    });
    expect(store.undo().ok).toBe(true);
    // The edit dropped the redo entry, and its own entry reuses its own charge.
    expect(store.canRedo).toBe(false);
    expect(reuses(store, ROUNDS)).toEqual([true, true, true, true]);
  });
});

describe('a move that charges its entry again', () => {
  test('a kept charge holds for its package and its entry only', () => {
    const [pkg, other] = [workbook(1), workbook(1)];
    const [id, meta] = [{}, {}];
    const step = { inverse: [], after: other, meta };
    const charge = { undo: 1, redo: 2, again: 1, redoAgain: 2, staleRoom: 0, exact: true };
    const known = new KnownCharge();
    known.keep(pkg, id, charge);
    expect(known.moved(other, id, step)).toBeUndefined();
    expect(known.moved(pkg, {}, step)).toBeUndefined();
    expect(known.moved(pkg, id, step)).toEqual({
      ...charge,
      undo: 2,
      redo: 1,
      again: 2,
      redoAgain: 1,
    });
    known.keep(pkg, id, { ...charge, exact: false });
    expect(known.moved(pkg, id, step)).toBeUndefined();
    known.keep(pkg, id, charge);
    known.clear();
    expect(known.moved(pkg, id, step)).toBeUndefined();
  });

  test('an older entry: only the newest commit has a charge against the package', () => {
    const store = new WorkbookDocumentStore(book({ strings: ['s0'] }));
    for (const v of [5, 'two', 7]) expect(store.transact([value('A1', v)]).ok).toBe(true);
    expect(reuses(store, ['undo', 'undo', 'undo'])).toEqual([true, false, false]);
    expect(reuses(store, ['redo', 'redo', 'redo'])).toEqual([false, false, false]);
    expect(reuses(store, ['undo', 'redo'])).toEqual([false, false]);
  });

  test('the entry before a new branch: the new entry reuses its own charge only', () => {
    const store = new WorkbookDocumentStore(book({ strings: ['s0'] }));
    expect(store.transact([value('A1', 5)]).ok).toBe(true);
    expect(store.transact([value('B2', 'left')]).ok).toBe(true);
    expect(step(store, 'undo').reused).toBe(true);
    expect(store.transact([value('C3', 'right')]).ok).toBe(true);
    expect(store.canRedo).toBe(false);
    expect(reuses(store, ['undo', 'redo', 'undo', 'undo'])).toEqual([true, true, true, false]);
  });

  test('an edit outside the history drops the entry and its charge', () => {
    const store = new WorkbookDocumentStore(book());
    expect(store.transact([value('A1', 5)]).ok).toBe(true);
    expect(store.transact([value('A2', 5)], { recordsHistory: false }).ok).toBe(true);
    expect([store.canUndo, store.canRedo]).toEqual([false, false]);
    expect(store.transact([value('A3', 5)]).ok).toBe(true);
    expect(step(store, 'undo').reused).toBe(true);
  });

  test('an entry that keeps room for the stale flag', () => {
    // An added sheet restores the workbook part. A later edit can set the flag in it.
    const pkg = workbook(3);
    const charge = chargeAt(pkg, [addN]);
    expect(charge.staleRoom).toBeGreaterThan(0);
    // The four weights alone do not show it.
    expect([charge.undo, charge.redo]).toEqual([charge.again, charge.redoAgain]);
    expect(charge.exact).toBe(false);
    const store = new WorkbookDocumentStore(pkg);
    expect(store.transact([addN]).ok).toBe(true);
    expect(reuses(store, ROUNDS)).toEqual([false, false, false, false]);
    // With the flag in the workbook, no later edit can add it.
    const flagged = new WorkbookDocumentStore(book(FLAGGED));
    expect(flagged.transact([addN]).ok).toBe(true);
    expect(reuses(flagged, ROUNDS)).toEqual([true, true, true, true]);
  });

  test('an entry whose moves make copies or drop an op', () => {
    const cases: [string, WorkbookOp[]][] = [
      ['a part restored whole and by rows', [value('A1', 5), merge]],
      ['a part restored by rows after its merge', [merge, value('A1', 5)]],
      ['a clear of a row and a merge', [{ op: 'clearValues', sheet: 'S', ref: 'A1:C1' }, merge]],
      ['one row restored twice', [value('A1', 5), bold('A1'), value('A1', 6)]],
    ];
    for (const [name, ops] of cases) {
      const store = new WorkbookDocumentStore(book(FLAGGED));
      expect(chargeAt(store.package, ops).exact).toBe(false);
      expect(store.transact(ops).ok).toBe(true);
      expect({ name, reused: reuses(store, ROUNDS) }).toEqual({
        name,
        reused: [false, false, false, false],
      });
    }
  });
});

describe('the shared string table, the limits and the reused charge', () => {
  test('the redo of the entry that created the table is charged whole once, then reused', () => {
    // The undo of a later text keeps its item, so the first entry then holds the longer table.
    // Its redo charges both directions for the reserve of the table, and the next moves reuse them.
    const store = new WorkbookDocumentStore(workbook(3, 0));
    expect(store.transact([value('A1', 'first')]).ok).toBe(true);
    expect(store.transact([value('B1', 'b'.repeat(300))]).ok).toBe(true);
    expect(reuses(store, ['undo', 'undo', 'redo'])).toEqual([true, false, false]);
    expect(reuses(store, ['undo', 'redo', 'undo'])).toEqual([true, true, true]);
  });

  test('a reused redo reserves the table as a new charge does', () => {
    // Two stores make the same edits. An edit and its undo before the redo make one store charge
    // the entry again. A later text then drops the entry in both at the same limits.
    const kept: [boolean, boolean][] = [];
    for (let limit = 2_000; limit <= 9_000; limit += 250) {
      const run = (again: boolean): boolean => {
        const pkg = workbook(3, 0);
        const store = new WorkbookDocumentStore(pkg, { historyByteLimit: limit });
        if (!store.transact([value('A1', 'first')]).ok) return false;
        if (again) {
          expect(store.transact([value('C3', 1)]).ok).toBe(true);
          expect(store.undo().ok).toBe(true);
        }
        expect(reuses(store, ['undo', 'redo'])).toEqual(again ? [false, false] : [true, true]);
        if (!store.transact([value('B1', 'b'.repeat(900))]).ok) return false;
        expect(store.undo().ok).toBe(true);
        return store.canUndo;
      };
      kept.push([run(false), run(true)]);
    }
    expect(kept.filter(([a, b]) => a !== b)).toEqual([]);
    expect(new Set(kept.map(([a]) => a))).toEqual(new Set([true, false]));
  });

  test('a reused charge drops the oldest entries as a new charge does', () => {
    // A paste into empty rows grows on undo, past the limit: three small entries wait below it.
    const pkg = workbook(5);
    const paste = block(20, 10, 1);
    const { undo, redo } = chargeAt(pkg, paste);
    // The newest entries that fit beside the grown one stay.
    const small = [1, 2, 3].map((r) => chargeAt(pkg, [value(`A${r}`, 0)]).undo);
    expect(redo).toBeGreaterThan(undo + small[0]! + small[1]! + small[2]!);
    for (const entries of [1, 2, 3, 4]) {
      const bytes = small.slice(4 - entries).reduce((sum, b) => sum + b, redo);
      const store = new WorkbookDocumentStore(pkg, { historyByteLimit: bytes });
      for (let i = 0; i < 3; i += 1) expect(store.transact([value(`A${i + 1}`, 0)]).ok).toBe(true);
      expect(store.transact(paste).ok).toBe(true);
      const { reused, charge } = step(store, 'undo');
      expect({ reused, charge }).toEqual({ reused: true, charge: redo });
      expect(history.of(store)).toMatchObject({ bytes, entries, evicted: 4 - entries });
      expect(step(store, 'redo').reused).toBe(true);
    }
  });

  test('a moved entry that the limit drops leaves no charge for another entry', () => {
    // The test growth makes the moved entry hold more than its charge.
    const pkg = workbook(3);
    const store = new WorkbookDocumentStore(pkg, { historyByteLimit: 20_000 });
    expect(store.transact([value('A1', 1)]).ok).toBe(true);
    expect(store.transact([value('A2', 2)]).ok).toBe(true);
    history.grow(30_000);
    expect(step(store, 'undo').reused).toBe(true);
    expect([store.canUndo, store.canRedo]).toEqual([true, false]);
    history.grow(0);
    expect(step(store, 'undo').reused).toBe(false);
    expect(sheetText(store.package)).toBe(sheetText(pkg));
  });

  test('the charge keeps no earlier package alive', async () => {
    const store = new WorkbookDocumentStore(workbook(3));
    const refs = (() => {
      const out: WeakRef<object>[] = [];
      expect(store.transact([value('A1', 1)]).ok).toBe(true);
      for (const move of ROUNDS) {
        out.push(new WeakRef(store.package));
        expect(store[move]().ok).toBe(true);
      }
      // An entry that is not exact keeps no charge, and it releases the charge before it.
      out.push(new WeakRef(store.package));
      expect(store.transact([addN]).ok).toBe(true);
      return out;
    })();
    expect(await stillHeld(refs)).toEqual(refs.map(() => false));
    expect(reuses(store, ['undo', 'undo'])).toEqual([false, false]);
  });

  test('an edit outside the history releases the package of the charge', async () => {
    // The store clears the charge with the history. No recorded edit follows, because the charge
    // of a recorded edit would replace the kept one and hide a charge that was not cleared.
    const store = new WorkbookDocumentStore(workbook(3));
    const ref = (() => {
      expect(store.transact([value('A1', 1)]).ok).toBe(true);
      const charged = new WeakRef<object>(store.package);
      expect(store.transact([value('A2', 2)], { recordsHistory: false }).ok).toBe(true);
      return charged;
    })();
    expect(await stillHeld([ref])).toEqual([false]);
    expect([store.canUndo, store.canRedo]).toEqual([false, false]);
  });
});

describe('table edits and cell edits together', () => {
  const at = (ref: string, v: number | string): WorkbookOp => ({
    op: 'setCellValue',
    sheet: 'Data',
    ref,
    value: typeof v === 'number' ? { type: 'number', value: v } : { type: 'string', value: v },
  });
  const TABLE = { sheet: 'Data', table: 'Items' } as const;
  const TABLE_EDITS: readonly (readonly [string, readonly WorkbookOp[], boolean])[] = [
    ['a filter', [set(NAME, ['pear', 'plum'])], true],
    ['a sort', [{ op: 'sortTable', ...TABLE, keys: [{ column: NAME }] }], true],
    ['a table name', [{ op: 'renameTable', ...TABLE, name: 'Stock' }], true],
    ['two new records', [{ op: 'appendTableRows', ...TABLE, count: 2 }], true],
    // The undo puts back the worksheet part whole, and the row of the cell too.
    ['a filter and a cell', [set(NAME, ['pear']), at('B2', 'grape')], false],
  ];
  for (const [name, ops, exact] of TABLE_EDITS)
    test(`${name}: each move holds the charge of a new walk`, () => {
      const pkg = items();
      const store = new WorkbookDocumentStore(pkg);
      expect(store.transact(ops, { label: name }).ok).toBe(true);
      const states = [sheetText(store.package), sheetText(pkg)];
      expect(states[0] === states[1]).toBe(name === 'a table name' || name === 'two new records');
      const strings = '/xl/sharedStrings.xml';
      const [before, after] = [contentOf(pkg, strings), contentOf(store.package, strings)];
      for (const move of ROUNDS) {
        expect({ move, reused: reuses(store, [move]) }).toEqual({ move, reused: [exact] });
        expect(contentOf(store.package, strings)).toEqual(move === 'undo' ? before : after);
      }
    });

  test('filters and cell edits by turns: only the newest entry reuses its charge', () => {
    const store = new WorkbookDocumentStore(items());
    const states = [sheetText(store.package)];
    for (const op of [set(NAME, ['pear']), at('B3', 'pear'), reapply, at('C2', 9), clear()]) {
      expect(store.transact([op]).ok).toBe(true);
      states.push(sheetText(store.package));
    }
    expect(reuses(store, ['undo', 'redo', 'undo'])).toEqual([true, true, true]);
    for (const state of [states[3], states[2], states[1], states[0]]) {
      expect(reuses(store, ['undo'])).toEqual([false]);
      expect(sheetText(store.package)).toBe(state!);
    }
    for (const state of states.slice(1)) {
      expect(reuses(store, ['redo'])).toEqual([false]);
      expect(sheetText(store.package)).toBe(state);
    }
  });
});

describe('rows without @r', () => {
  // `@r` is optional (CT_Row, ECMA-376 Part 1, 18.3.1.73). A row without it takes the number after
  // the row before it, so a move that removes a row writes the number of each other row, in a copy.
  const clearCell = (ref: string): WorkbookOp => ({
    op: 'setCellValue',
    sheet: 'S',
    ref,
    value: { type: 'empty' },
  });
  /** Sheet S with one number in each row; the row numbers in `implicit` have no `@r`. */
  const rowsBook = (rows: number, implicit: (row: number) => boolean): XlsxPackage =>
    read({
      sheets: [
        {
          name: 'S',
          rows: Array.from({ length: rows }, (_, i) =>
            implicit(i + 1) ? `<row><c><v>${i}</v></c></row>` : row(i + 1, [c(`A${i + 1}`, i)])
          ).join(''),
        },
        { name: 'T', rows: row(1, [c('A1', 1)]) },
      ],
    });
  /** The bytes that the entry of `ops` holds after each move, each from a new charge. */
  const newCharges = (pkg: XlsxPackage, ops: readonly WorkbookOp[]): number[] => {
    let at = applyOps(pkg, ops);
    return ROUNDS.map(() => {
      if (at.ok) at = applyOps(at.pkg, at.inverse, true);
      if (!at.ok) throw new Error(`refused: ${at.rejection.code}`);
      return inverseCharge(at.inverse, at.pkg).undo;
    });
  };
  /** Which moves reuse a charge; the history holds the bytes of a new charge after each move. */
  const check = (pkg: XlsxPackage, ops: readonly WorkbookOp[]): boolean[] => {
    const store = new WorkbookDocumentStore(pkg);
    expect(store.transact(ops).ok).toBe(true);
    const bytes: number[] = [];
    const reused = ROUNDS.map((move) => {
      const [was] = reuses(store, [move]);
      bytes.push(history.of(store).bytes);
      return was!;
    });
    expect({ ops, bytes }).toEqual({ ops, bytes: newCharges(pkg, ops) });
    return reused;
  };
  const all = () => true;
  const none = () => false;
  const ROWS = 40;
  // Each edit adds the row after the data, which its undo removes.
  const added: readonly [string, WorkbookOp[]][] = [
    ['a format', [bold(`A1:A${ROWS + 1}`)]],
    ['a paste', Array.from({ length: ROWS + 1 }, (_, i) => value(`A${i + 1}`, i * 3))],
  ];

  for (const [name, ops] of added)
    test(`${name} past the data: the undo numbers the rows, so each move charges again`, () => {
      const pkg = rowsBook(ROWS, all);
      expect(chargeAt(pkg, ops).exact).toBe(false);
      expect(check(pkg, ops)).toEqual([false, false, false, false]);
      // One such row is enough. With `@r` on each row, no move makes a copy.
      expect(
        check(
          rowsBook(ROWS, (r) => r === 1),
          ops
        )
      ).toEqual([false, false, false, false]);
      expect(check(rowsBook(ROWS, none), ops)).toEqual([true, true, true, true]);
    });

  test('a redo that removes a row while the undo removes none', () => {
    // The edit drops row 3 and keeps rows 1 and 2 without `@r`. Its undo removes no row; its redo
    // removes row 3 again. Sheet T has the format, so no styles restore is in the entry.
    const pkg = rowsBook(4, (r) => r < 3);
    const styled = applyOps(pkg, [{ ...bold('A1'), sheet: 'T' } as WorkbookOp]);
    if (!styled.ok) throw new Error('the format was refused');
    const ops = [clearCell('A3'), value('A4', 9), bold('A1:A2')];
    const done = applyOps(styled.pkg, ops);
    if (!done.ok) throw new Error('the edit was refused');
    const undone = applyOps(done.pkg, done.inverse, true);
    if (!undone.ok) throw new Error('the undo was refused');
    const removes = (list: typeof done.inverse) =>
      list.some((op) => op.op === 'restoreRow' && op.node === null);
    expect([removes(done.inverse), removes(undone.inverse)]).toEqual([false, true]);
    expect(chargeAt(styled.pkg, ops).exact).toBe(false);
    expect(check(styled.pkg, ops)).toEqual([false, false, false, false]);
  });

  test('a move that copies no row of its entry reuses the charge', () => {
    const cases: [string, WorkbookOp[]][] = [
      ['a number', [value('A2', 9)]],
      ['a format', [bold(`A1:A${ROWS}`)]],
      // The undo numbers rows that the entry does not hold.
      ['a row past the data', [value(`A${ROWS + 5}`, 9)]],
      // The redo removes rows, and each row that it puts back has `@r`.
      ['a clear', [{ op: 'clearValues', sheet: 'S', ref: `A1:A${ROWS}` }]],
      ['a clear and a number', [clearCell('A2'), value('A3', 9)]],
    ];
    for (const [name, ops] of cases)
      expect({ name, reused: check(rowsBook(ROWS, all), ops) }).toEqual({
        name,
        reused: [true, true, true, true],
      });
  });

  test('the history stays in its byte limit after a move that numbers rows', () => {
    const ops = added[0]![1];
    const run = (pkg: XlsxPackage, limit: number) => {
      const store = new WorkbookDocumentStore(pkg, { historyByteLimit: limit });
      expect(store.transact(ops).ok).toBe(true);
      expect(store.undo().ok).toBe(true);
      const { bytes, entries } = history.of(store);
      expect(bytes).toBeLessThanOrEqual(limit);
      return { bytes, entries, canRedo: store.canRedo };
    };
    const pkg = rowsBook(ROWS, all);
    const admitted = chargeAt(pkg, ops).redo;
    const held = newCharges(pkg, ops)[0]!;
    // The copies make the entry hold more than its commit charge, so it does not fit at that limit.
    expect(held).toBeGreaterThan(admitted);
    expect(run(pkg, admitted)).toEqual({ bytes: 0, entries: 0, canRedo: false });
    expect(run(pkg, held - 1)).toEqual({ bytes: 0, entries: 0, canRedo: false });
    expect(run(pkg, held)).toEqual({ bytes: held, entries: 1, canRedo: true });
    // With `@r` on each row, the commit charge is what the entry holds.
    const numbered = rowsBook(ROWS, none);
    const exact = chargeAt(numbered, ops).redo;
    expect(run(numbered, exact)).toEqual({ bytes: exact, entries: 1, canRedo: true });
  });
});

describe('seeded edits, undos and redos', () => {
  test('each reused charge equals a new one, and each kind of move occurs', () => {
    let seed = 23;
    const next = (n: number) => {
      // A 32-bit generator in integer arithmetic; the high bits choose.
      seed = (Math.imul(seed, 1103515245) + 12345) >>> 0;
      return Math.floor((seed / 2 ** 32) * n);
    };
    const opOf = (): WorkbookOp => {
      const top = 1 + next(4);
      const ref = `${'ABCDEF'[next(6)]}${1 + next(12)}`;
      switch (next(9)) {
        case 0:
          return { op: 'clearValues', sheet: 'S', ref: `A${top}:B${top + 1}` };
        case 1:
          return bold(`A${top}:C${top + next(2)}`);
        case 2:
          return { op: 'insertRows', sheet: 'S', start: top, count: 1 };
        case 3:
          return { op: 'deleteRows', sheet: 'S', start: top, count: 1 };
        case 4:
          return formula(ref, `A1+${next(9)}`);
        case 5:
          return next(2) ? addN : { op: 'renameSheet', sheet: 'T', name: 'U' };
        case 6:
          return value(ref, next(999));
        default:
          return value(ref, `t${next(20)}`);
      }
    };
    const seen = { reused: 0, walked: 0 };
    for (let run = 0; run < 60; run += 1) {
      const more = run % 3 === 0 ? {} : run % 3 === 1 ? { strings: ['t1'] } : FLAGGED;
      const start = run % 5 ? book(more) : book({ ...more, sheets: IMPLICIT });
      const store = new WorkbookDocumentStore(run % 4 ? start : withoutStyles(start), {
        historyByteLimit: run % 2 ? 40_000 : 2 ** 30,
      });
      for (let i = 0; i < 16; i += 1) {
        const kind = next(5);
        if (kind < 2) store.transact(Array.from({ length: 1 + next(3) }, opOf));
        else {
          const move: Move = kind === 3 ? 'redo' : 'undo';
          if (!(move === 'undo' ? store.canUndo : store.canRedo)) continue;
          seen[step(store, move).reused ? 'reused' : 'walked'] += 1;
        }
      }
    }
    expect(seen.reused).toBeGreaterThan(80);
    expect(seen.walked).toBeGreaterThan(80);
  });
});
