// The moves of history entries (change `workbook-action-performance`, task 4.3). After each undo
// and redo, an entry holds the charge that the model gave it at commit, also when the undo of a
// later entry copies what it shares, when a batch renames or deletes the sheet that it edits,
// and when a used-range restore puts back a longer reference. Seeded sequences mix values,
// formats, merges, widths, row and column inserts and deletes, and sheet ops, and check each
// charge against an independent bound (`history-charge-helpers.ts`). An undo or a redo is never
// refused: a moved entry that no longer fits is dropped.
//
// The content, by ECMA-376 Part 1: `x:row` (`CT_Row`, 18.3.1.73) and `x:c` (`CT_Cell`,
// 18.3.1.4) in `x:sheetData` (`CT_SheetData`, 18.3.1.80), shared string items `x:si` (`CT_Rst`,
// 18.4.8) and `x:mergeCell` (`CT_MergeCell`, 18.3.1.54).

import { afterEach, describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx, xmlPartOf, type XlsxPackage } from '../package/package.ts';
import { serializeXmlPart } from '../package-write/serialize.ts';
import type { XmlPart } from '../package/tree.ts';
import { withFullCalcOnLoad, withFullCalcOnLoadPart } from '../store/calc.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import type { HistoryOp, WorkbookOp } from '../store/ops.ts';
import { applyOps } from '../store/ops.ts';
import { inverseCharge, sharedStringsGrowth } from '../store/history-charge.ts';
import { workbookIndex } from '../workbook/workbook-index.ts';
import {
  boundOf,
  chargeOf,
  COLS,
  history,
  movesOf,
  oneColumn,
  sheetText,
  value,
  workbook,
} from './history-charge-helpers.ts';

afterEach(() => {
  history.limit(undefined);
  history.grow(0);
});

describe('the moves of history entries', () => {
  test('an entry keeps its charge when the undo of a later entry copies what it shares', () => {
    // A merge holds the earlier sheet root, which shares `x:sheetData` with the package. The undo
    // of a later write copies `x:sheetData`, so the merge entry then holds the only reference
    // to the earlier one. The shells of the root and of `x:sheetData` are charged from the
    // start, so the merge moves with the charge that admitted it, on any number of rows.
    for (const rows of [10, 200, 500]) {
      const pkg = oneColumn(rows);
      const merge: WorkbookOp[] = [{ op: 'mergeCells', sheet: 'S', ref: 'D1:E1' }];
      const first = chargeOf(pkg, merge);
      const write = chargeOf(first.after, [value('A1', 91)]);
      const store = new WorkbookDocumentStore(pkg, { historyByteLimit: 2 ** 30 });
      expect(store.transact(merge).ok).toBe(true);
      expect(store.transact([value('A1', 91)]).ok).toBe(true);
      const bytes = [history.of(store).bytes];
      for (const move of ['undo', 'undo', 'redo', 'redo', 'undo', 'undo'] as const) {
        expect({ rows, move, ok: store[move]().ok }).toEqual({ rows, move, ok: true });
        bytes.push(history.of(store).bytes);
      }
      const m = [first.charge, first.redo, first.again];
      const w = [write.charge, write.redo, write.again];
      expect({ rows, bytes }).toEqual({
        rows,
        bytes: [
          m[0]! + w[0]!,
          m[0]! + w[1]!,
          m[1]! + w[1]!,
          m[2]! + w[1]!,
          m[2]! + w[2]!,
          m[2]! + w[1]!,
          m[1]! + w[1]!,
        ],
      });
      // With a limit below the charge of the merge, the merge is refused before it applies,
      // never at its undo.
      const tight = new WorkbookDocumentStore(pkg, {
        historyByteLimit: Math.max(first.charge, first.redo, first.again) - 1,
      });
      expect(tight.transact(merge)).toMatchObject({
        ok: false,
        rejection: { code: 'history-limit' },
      });
      expect(tight.package).toBe(pkg);
    }
  });

  test('an entry that holds one part several times keeps its charge when a later undo copies it', () => {
    // A width, a column insert that moves no cell and a merge: three part restores of one sheet
    // whose roots share one `x:sheetData`. The undo of a later write and column insert copies
    // `x:sheetData` in the root that the package holds then, not in the two older roots. Each
    // root is charged for the shell of its `x:sheetData`, so the split changes no charge.
    for (const sheet of ['S', 'T']) {
      const pkg = oneColumn(6, ['s0']);
      const first: WorkbookOp[] = [
        { op: 'setColumnWidth', sheet, first: 1, last: 4, width: 6 },
        { op: 'insertColumns', sheet, start: 3, count: 1 },
        { op: 'mergeCells', sheet, ref: 'D29:E29' },
      ];
      const later: WorkbookOp[] = [
        { op: 'setCellValue', sheet, ref: 'A3', value: { type: 'number', value: 1 } },
        { op: 'insertColumns', sheet, start: 2, count: 1 },
      ];
      const one = chargeOf(pkg, first);
      const two = chargeOf(one.after, later);
      const store = new WorkbookDocumentStore(pkg, { historyByteLimit: 2 ** 30 });
      expect(store.transact(first).ok).toBe(true);
      expect(store.transact(later).ok).toBe(true);
      const bytes = [history.of(store).bytes];
      for (const move of ['undo', 'undo', 'redo', 'redo'] as const) {
        expect({ sheet, move, ok: store[move]().ok }).toEqual({ sheet, move, ok: true });
        bytes.push(history.of(store).bytes);
      }
      const expected = [
        one.charge + two.charge,
        one.charge + two.redo,
        one.redo + two.redo,
        one.again + two.redo,
        one.again + two.again,
      ];
      // The reference edits of the entries are charged the same after each move; the store
      // rounds each up with the content, so each step can differ by 1 for each entry.
      const meta = bytes[0]! - expected[0]!;
      const off = bytes.map((b, i) => Math.abs(b - meta - expected[i]!) > 2);
      expect({ sheet, bytes, off }).toEqual({ sheet, bytes, off: off.map(() => false) });
    }
  });

  test('sheet names resolve in the workbook that each step of an undo puts back', () => {
    // A rename, a delete or an added sheet in the transaction of a paste: each row restore names
    // its sheet as the undo reaches it, after the workbook part that the undo put back. Names
    // are used again: a renamed sheet's name goes to a new sheet.
    const pkg = oneColumn(2);
    const paste = (sheet: string) =>
      Array.from({ length: 10 }, (_, i) => ({
        op: 'setCellValue' as const,
        sheet,
        ref: `${COLS[i]}3`,
        value: { type: 'number' as const, value: 62 + i },
      }));
    const rename = (sheet: string, name: string): WorkbookOp => ({
      op: 'renameSheet',
      sheet,
      name,
    });
    const add = (name: string): WorkbookOp => ({ op: 'addSheet', name, index: 1 });
    const cases: WorkbookOp[][] = [
      [...paste('S'), rename('S', 'X')],
      [rename('S', 'X'), ...paste('X')],
      [...paste('S'), { op: 'deleteSheet', sheet: 'S' }],
      [add('X'), ...paste('X')],
      [add('X'), ...paste('X'), rename('X', 'U')],
      [...paste('S'), rename('S', 'X'), add('S'), ...paste('S')],
      [rename('S', 'X'), add('S'), ...paste('S'), ...paste('X'), rename('X', 'Y')],
      [...paste('S'), rename('S', 'X'), { op: 'insertRows', sheet: 'X', start: 2, count: 1 }],
      [{ op: 'mergeCells', sheet: 'S', ref: 'D1:E1' }, ...paste('S'), rename('S', 'X')],
    ];
    for (const ops of cases) {
      const { charge, redo, again } = chargeOf(pkg, ops);
      const largest = Math.max(charge, redo, again);
      // Refused before it applies at one byte less, never at its undo.
      const tight = new WorkbookDocumentStore(pkg, { historyByteLimit: largest - 1 });
      expect({ ops, code: tight.transact(ops) }).toMatchObject({
        ops,
        code: { ok: false, rejection: { code: 'history-limit' } },
      });
      movesOf(pkg, ops);
    }
  });

  test('an undo that sets the stale flag is charged for the flagged workbook part that it puts back', () => {
    // An edit of a value with a formula in the workbook sets `x:calcPr/@fullCalcOnLoad`
    // (CT_CalcPr, ECMA-376 Part 1, 18.2.2) with no inverse. A rename in the same entry holds the
    // workbook part without the flag; its undo keeps the flag in a copy, which the redo entry
    // then holds. With two renames, the redo entry also holds the copy that the first undo step
    // made. A clear of the only formula sets no flag, so its undo sets the flag at its end, in the
    // part that it put back. Each move holds the predicted charge, which fits the bound.
    const formulas = (all: boolean) => {
      const read = readXlsx(
        buildXlsx({
          sheets: ['S', 'T'].map((name) => ({
            name,
            rows: [1, 2, 3, 4]
              .map((r) =>
                row(r, [
                  c(`A${r}`, r),
                  all || (name === 'S' && r === 3) ? c(`B${r}`, r * 3, { f: `A${r}*3` }) : '',
                ])
              )
              .join(''),
          })),
        })
      );
      if (!read.ok) throw new Error('the workbook did not read');
      return read.pkg;
    };
    const flagOf = (pkg: XlsxPackage) => workbookIndex(pkg)?.fullCalcOnLoad;
    const cases: [boolean, WorkbookOp[], boolean][] = [
      [true, [value('A2', 7), { op: 'renameSheet', sheet: 'S', name: 'R' }], true],
      [
        true,
        [
          { op: 'renameSheet', sheet: 'T', name: 'U' },
          value('A2', 7),
          { op: 'renameSheet', sheet: 'S', name: 'R' },
        ],
        true,
      ],
      [
        false,
        [
          { op: 'clearValues', sheet: 'S', ref: 'B3' },
          { op: 'renameSheet', sheet: 'S', name: 'R' },
        ],
        false,
      ],
    ];
    for (const [all, ops, flagged] of cases) {
      const pkg = formulas(all);
      const r = applyOps(pkg, ops);
      if (!r.ok) throw new Error('refused');
      const undone = applyOps(r.pkg, r.inverse, true);
      if (!undone.ok) throw new Error('the undo was refused');
      const redone = applyOps(undone.pkg, undone.inverse, true);
      if (!redone.ok) throw new Error('the redo was refused');
      expect({ ops, flags: [flagOf(r.pkg), flagOf(undone.pkg)] }).toEqual({
        ops,
        flags: [flagged, true],
      });
      const { charge, redo, again, redoAgain } = chargeOf(pkg, ops);
      // The redo puts back a copy with the flag, which the entry did not hold before. After a
      // flag that the undo set at its end, the second undo holds the flagged renamed part too.
      expect(again).toBeGreaterThan(charge);
      expect({ ops, later: redoAgain > redo }).toEqual({ ops, later: !flagged });
      const undoneAgain = applyOps(redone.pkg, redone.inverse, true);
      if (!undoneAgain.ok) throw new Error('the second undo was refused');
      const bounds = [
        boundOf(r.inverse, r.pkg),
        boundOf(undone.inverse, undone.pkg),
        boundOf(redone.inverse, redone.pkg),
        boundOf(undoneAgain.inverse, undoneAgain.pkg),
      ];
      expect({
        ops,
        within: [charge, redo, again, redoAgain].map((b, i) => b <= bounds[i]!),
      }).toEqual({ ops, within: [true, true, true, true] });
      movesOf(pkg, ops);
    }
  });

  test('the charge copies the workbook part with the stale flag as the store does', () => {
    // `withFullCalcOnLoadPart` makes the edit of `withFullCalcOnLoad` on the part alone: with an
    // `x:calcPr` and without one, the two parts serialize the same and take the same next id.
    const pkg = oneColumn(2);
    const main = workbookIndex(pkg)!.mainPart;
    const part = xmlPartOf(pkg, main)!;
    const without: XmlPart = {
      ...part,
      root: {
        ...part.root,
        children: part.root.children.filter((k) => k.type !== 'element' || k.local !== 'calcPr'),
      },
    };
    for (const xml of [part, without]) {
      const parts = new Map(pkg.parts).set(main, { kind: 'xml', partName: main, xml });
      const flagged = xmlPartOf(withFullCalcOnLoad({ parts })!, main)!;
      const copy = withFullCalcOnLoadPart(xml)!;
      expect([serializeXmlPart(copy), copy.nextId]).toEqual([
        serializeXmlPart(flagged),
        flagged.nextId,
      ]);
      expect(withFullCalcOnLoadPart(flagged)).toBeUndefined();
    }
  });

  test('a used-range restore is charged by the reference that it puts back', () => {
    // A write far outside `x:dimension` widens it; the undo puts the narrow reference back and
    // holds the wide one, and copies the root and `x:dimension` of a part that a merge holds.
    const pkg = oneColumn(2);
    const far = (ref: string): WorkbookOp => value(ref, 42);
    const cases: WorkbookOp[][] = [
      [far('A3')],
      [far('M12345')],
      [far('XFD1048576')],
      [{ op: 'applyFormat', sheet: 'S', ref: 'M12345', patch: { bold: true } }],
      [{ op: 'mergeCells', sheet: 'S', ref: 'D1:E1' }, far('M12345')],
      [far('M12345'), { op: 'mergeCells', sheet: 'S', ref: 'D1:E1' }],
      [far('M12345'), far('A2'), far('Z99')],
    ];
    for (const ops of cases) movesOf(pkg, ops);
    // An inverse list whose second used-range restore puts back the reference that the first
    // one set: it changes nothing and has no inverse, so the redo entry holds the first only.
    const inverse: HistoryOp[] = [
      { op: 'setDimension', sheet: 'S', ref: 'A1:M100' },
      { op: 'setDimension', sheet: 'S', ref: 'A1:M100' },
    ];
    const undone = applyOps(pkg, inverse, true);
    if (!undone.ok) throw new Error('the undo was refused');
    expect(undone.inverse).toHaveLength(1);
    expect(inverseCharge(inverse, pkg).redo).toBe(inverseCharge(undone.inverse, undone.pkg).undo);
  });

  test('an undo or a redo is never refused: a moved entry that no longer fits is dropped', () => {
    // The charges are exact, so a test makes each moved entry hold more than its estimate.
    const pkg = workbook(20);
    const store = new WorkbookDocumentStore(pkg, { historyByteLimit: 20_000 });
    const states: string[] = [];
    for (const ref of ['A1', 'A2', 'A3']) {
      expect(store.transact([value(ref, 1)]).ok).toBe(true);
      states.push(sheetText(store.package));
    }
    expect(store.undo().ok).toBe(true);
    history.grow(30_000);
    // The undo applies; the moved entry and the redo entry beyond it are dropped.
    expect(store.undo().ok).toBe(true);
    expect(sheetText(store.package)).toBe(states[0]!);
    expect(store.canRedo).toBe(false);
    expect(store.canUndo).toBe(true);
    expect(history.of(store)).toMatchObject({ entries: 1 });
    // A redo that no longer fits applies too, and drops the undo stack that it would join.
    history.grow(0);
    expect(store.undo().ok).toBe(true);
    expect(store.redo().ok).toBe(true);
    expect(store.transact([value('A2', 1)]).ok).toBe(true);
    expect(store.undo().ok).toBe(true);
    history.grow(30_000);
    expect(store.redo().ok).toBe(true);
    expect(sheetText(store.package)).toBe(states[1]!);
    expect(store.canUndo).toBe(false);
    expect(history.of(store)).toMatchObject({ bytes: 0, entries: 0 });
  });

  test('seeded sequences of edits, undos and redos hold the predicted charge after each move', () => {
    // Transactions of values, far writes, clears, formats, merges, widths, row and column inserts
    // and deletes, and sheet ops that rename, add, delete and move sheets and use their names
    // again, between undos and redos. Each entry is within the independent bound. After each
    // move, the history holds the charge that the model gave the moved entry when it was
    // admitted: `redo` after an undo, `again` after a redo. With a tight limit, no undo or redo
    // is refused while the store reports one.
    let seed = 11;
    const next = (n: number) => {
      // A 32-bit generator in integer arithmetic; the high bits choose.
      seed = (Math.imul(seed, 1103515245) + 12345) >>> 0;
      return Math.floor((seed / 2 ** 32) * n);
    };
    const NAMES = ['S', 'T', 'X', 'U'];
    const opOf = (pkg: XlsxPackage): WorkbookOp => {
      const sheets = workbookIndex(pkg)!.sheets.map((e) => e.name);
      const sheet = sheets[next(sheets.length)]!;
      const free = NAMES.filter((n) => !sheets.includes(n));
      const top = 1 + next(3);
      switch (next(14)) {
        case 11:
          return { op: 'deleteRows', sheet, start: top, count: 1 + next(2) };
        case 12:
          return { op: 'insertColumns', sheet, start: 1 + next(3), count: 1 };
        case 13:
          return { op: 'deleteColumns', sheet, start: 1 + next(3), count: 1 + next(2) };
        case 0:
          return free.length > 0
            ? { op: 'renameSheet', sheet, name: free[next(free.length)]! }
            : value('A1', 1);
        case 1:
          return free.length > 0
            ? { op: 'addSheet', name: free[next(free.length)]!, index: next(sheets.length + 1) }
            : value('A1', 1);
        case 2:
          return sheets.length > 1 ? { op: 'deleteSheet', sheet } : value('A1', 1);
        case 3:
          return { op: 'moveSheet', sheet, index: next(sheets.length) };
        case 4: {
          const r = 10 + next(20);
          return { op: 'mergeCells', sheet, ref: `D${r}:E${r}` };
        }
        case 5:
          return { op: 'insertRows', sheet, start: top, count: 1 };
        case 6:
          return { op: 'clearValues', sheet, ref: `A${top}:B${top + 1}` };
        case 7:
          return { op: 'applyFormat', sheet, ref: `B${top}:C${top}`, patch: { bold: true } };
        case 8:
          return { op: 'setColumnWidth', sheet, first: 1 + next(3), last: 4, width: 5 + next(9) };
        case 9:
          return {
            op: 'setCellValue',
            sheet,
            ref: `${COLS[next(10)]}${next(2) ? 1 + next(5) : 100 + next(9000)}`,
            value: { type: 'number', value: next(999) },
          };
        default:
          return {
            op: 'setCellValue',
            sheet,
            ref: `${COLS[next(10)]}${1 + next(6)}`,
            value: { type: 'string', value: `t${next(40)}` },
          };
      }
    };
    let moves = 0;
    let named = 0;
    for (let run = 0; run < 40; run += 1) {
      // The workbook has a shared string table: see the next test for an edit that creates one.
      const pkg = oneColumn(6, ['s0']);
      const store = new WorkbookDocumentStore(pkg, { historyByteLimit: 2 ** 30 });
      const tight = new WorkbookDocumentStore(pkg, { historyByteLimit: 6000 });
      // What each entry holds now, and its charges after an undo and after a redo.
      type Held = { now: number; redo: number; again: number };
      const undos: Held[] = [];
      const redos: Held[] = [];
      for (let step = 0; step < 14; step += 1) {
        const kind = next(5);
        if (kind < 3) {
          const ops = Array.from({ length: 1 + next(4) }, () => opOf(store.package));
          const r = applyOps(store.package, ops);
          const done = store.transact(ops);
          expect({ ops, ok: done.ok }).toEqual({ ops, ok: r.ok });
          tight.transact(ops);
          if (!r.ok || !done.ok || r.pkg === store.package) continue;
          if (ops.some((op) => op.op.endsWith('Sheet'))) named += 1;
          const c = inverseCharge(r.inverse, r.pkg);
          expect({ ops, within: c.undo <= boundOf(r.inverse, r.pkg) }).toEqual({
            ops,
            within: true,
          });
          undos.push({ now: c.undo, redo: c.redo, again: c.again });
          redos.length = 0;
          continue;
        }
        const move = kind === 3 ? 'undo' : 'redo';
        const from = move === 'undo' ? undos : redos;
        const to = move === 'undo' ? redos : undos;
        const entry = from.pop();
        const before = history.of(store).bytes;
        const result = store[move]();
        expect({ move, ok: result.ok }).toEqual({ move, ok: entry !== undefined });
        if (tight[move === 'undo' ? 'canUndo' : 'canRedo'])
          expect({ move, tight: tight[move]().ok }).toEqual({ move, tight: true });
        if (!entry) continue;
        const held = move === 'undo' ? entry.redo : entry.again;
        // The label-free entries hold their reference edit too, which the store rounds up with
        // the content: 1 byte either way.
        expect(Math.abs(history.of(store).bytes - before - (held - entry.now))).toBeLessThanOrEqual(
          1
        );
        to.push({ ...entry, now: held });
        moves += 1;
      }
    }
    expect(moves).toBeGreaterThan(100);
    expect(named).toBeGreaterThan(20);
  });

  test('an entry that creates the shared string table is charged for the items that later edits append', () => {
    // The first text of a workbook creates the table, and its undo removes the whole table. A
    // later text appends to it, and the undo of that edit keeps the item. So the first entry
    // holds the grown table after its undo. Each later edit adds its items to that charge; when
    // the charge passes the limit, that edit drops the first entry as the oldest. No undo or
    // redo that the store reports is lost later.
    for (const size of [10, 1000, 2500]) {
      const pkg = oneColumn(2);
      const first: WorkbookOp[] = [value('A1', 'first')];
      const later: WorkbookOp[] = [value('B1', 'b'.repeat(size))];
      const one = chargeOf(pkg, first);
      const two = chargeOf(one.after, later);
      const grown = one.redo + sharedStringsGrowth(one.after, two.after);
      expect(grown).toBeGreaterThan(one.redo + 2 * size);
      // The charge after the undo is the reserved one.
      const free = new WorkbookDocumentStore(pkg, { historyByteLimit: 2 ** 30 });
      expect(free.transact(first).ok && free.transact(later).ok).toBe(true);
      expect(free.undo().ok).toBe(true);
      const before = history.of(free).bytes;
      expect(free.undo().ok).toBe(true);
      expect(history.of(free).bytes - before + one.charge).toBe(grown);
      // A limit that keeps both entries as admitted, and the grown first entry only when it fits.
      const limit =
        Math.max(one.charge + two.charge, one.charge + two.redo, one.redo, one.again, two.again) +
        100;
      const store = new WorkbookDocumentStore(pkg, { historyByteLimit: limit });
      expect(store.transact(first).ok && store.transact(later).ok).toBe(true);
      const fits = grown <= limit;
      expect({ size, state: history.of(store) }).toMatchObject({
        size,
        state: { entries: fits ? 2 : 1, evicted: fits ? 0 : 1 },
      });
      expect(store.undo().ok).toBe(true);
      expect(store.undo().ok).toBe(fits);
      expect({ size, canRedo: store.canRedo }).toEqual({ size, canRedo: true });
      while (store.canRedo) expect(store.redo().ok).toBe(true);
      expect(sheetText(store.package)).toBe(sheetText(two.after));
      expect(history.of(store).evicted).toBe(fits ? 0 : 1);
    }
  });

  test('the entry that created the shared string table goes with the older entries, also after a redo', () => {
    // A number, then the first text, then its undo and redo: the redo makes the entry again,
    // and it still removes the table on undo. A later long text passes its charge after the
    // undo, so the commit drops it and the number before it, which no longer undoes without it.
    const pkg = oneColumn(2);
    const first: WorkbookOp[] = [value('A1', 'first')];
    const later: WorkbookOp[] = [value('B1', 'b'.repeat(2500))];
    const one = chargeOf(pkg, first);
    const two = chargeOf(one.after, later);
    const limit = Math.max(one.redo, one.again, two.charge, two.redo) + 2000;
    expect(one.redo + sharedStringsGrowth(one.after, two.after)).toBeGreaterThan(limit);
    const store = new WorkbookDocumentStore(pkg, { historyByteLimit: limit });
    expect(store.transact([value('A2', 7)]).ok).toBe(true);
    expect(store.transact(first).ok).toBe(true);
    expect(store.undo().ok && store.redo().ok).toBe(true);
    expect(store.transact(later).ok).toBe(true);
    expect(history.of(store)).toMatchObject({ entries: 1, evicted: 2 });
    expect(store.undo().ok).toBe(true);
    expect(store.canUndo).toBe(false);
    expect(store.redo().ok).toBe(true);
    const all = applyOps(pkg, [value('A2', 7), ...first, ...later]);
    if (!all.ok) throw new Error('refused');
    expect(sheetText(store.package)).toBe(sheetText(all.pkg));
  });

  test('row and part restores of one part are charged as each move leaves them', () => {
    // Writes to row 1 between merges: each write holds a row, each merge the whole earlier part.
    const letter = (i: number) => (i >= 10 ? COLS[Math.floor(i / 10) - 1]! : '') + COLS[i % 10];
    for (const n of [4, 16]) {
      const pkg = workbook(3);
      const ops: WorkbookOp[] = [];
      for (let i = 0; i < n; i += 1)
        ops.push(value(`${letter(i)}1`, 100 + i), {
          op: 'mergeCells',
          sheet: 'S',
          ref: `A${i + 5}:B${i + 5}`,
        });
      const r = applyOps(pkg, ops);
      if (!r.ok) throw new Error('refused');
      expect(new Set(r.inverse.map((op) => op.op))).toEqual(
        new Set(['restoreRow', 'restoreParts'])
      );
      expect(inverseCharge(r.inverse, r.pkg).undo).toBeLessThanOrEqual(boundOf(r.inverse, r.pkg));
      movesOf(pkg, ops);
    }
  });

  test('a row restore charges nothing for the content that a part restore found in the package', () => {
    // Six rows of a number, 200 characters of inline text and a number. A delete of rows 4 and 5
    // numbers row 6 again as row 4, and a format of row 4 then holds that copy in a row restore.
    // After the undo, the redo entry holds the part after the delete and the formatted row 4,
    // which keeps the text of row 6 of the package. The part restore pairs row 6 with its copy, so
    // the row restore, which comes later in op order, charges nothing for that text.
    const text = 'y'.repeat(200);
    const rows = [1, 2, 3, 4, 5, 6]
      .map((r) =>
        row(r, [
          c(`A${r}`, r),
          `<c r="B${r}" t="inlineStr"><is><t>${text}${r}</t></is></c>`,
          c(`C${r}`, r * 2),
        ])
      )
      .join('');
    const read = readXlsx(buildXlsx({ sheets: [{ name: 'S', dimension: 'A1:C2', rows }] }));
    if (!read.ok) throw new Error('the workbook did not read');
    const cases: WorkbookOp[][] = [
      [
        { op: 'deleteRows', sheet: 'S', start: 4, count: 2 },
        value('C2', 352),
        { op: 'applyFormat', sheet: 'S', ref: 'A4:C4', patch: { bold: true } },
      ],
      [
        { op: 'applyFormat', sheet: 'S', ref: 'A4:C5', patch: { bold: false } },
        { op: 'deleteRows', sheet: 'S', start: 2, count: 2 },
        { op: 'applyFormat', sheet: 'S', ref: 'A2:C3', patch: { bold: true } },
        value('A5', 145),
      ],
    ];
    for (const ops of cases) {
      const r = applyOps(read.pkg, ops);
      if (!r.ok) throw new Error('refused');
      const undone = applyOps(r.pkg, r.inverse, true);
      if (!undone.ok) throw new Error('the undo was refused');
      expect(undone.inverse.map((op) => op.op)).toContain('restoreRow');
      const redone = applyOps(undone.pkg, undone.inverse, true);
      if (!redone.ok) throw new Error('the redo was refused');
      const { charge, redo, again } = chargeOf(read.pkg, ops);
      const bounds = [
        boundOf(r.inverse, r.pkg),
        boundOf(undone.inverse, undone.pkg),
        boundOf(redone.inverse, redone.pkg),
      ];
      expect({ ops, within: [charge, redo, again].map((b, i) => b <= bounds[i]!) }).toEqual({
        ops,
        within: [true, true, true],
      });
      movesOf(read.pkg, ops);
    }
  });

  test('two edits of one row in one entry are charged as each move leaves them', () => {
    // A write and a clear of the same row: one row restore after the undo holds both, so the
    // entry holds less after an undo and a redo than at commit.
    const ops: WorkbookOp[] = [value('D4', 110), { op: 'clearValues', sheet: 'S', ref: 'A4:C4' }];
    const { charge, again } = chargeOf(workbook(4), ops);
    expect(again).toBeLessThan(charge);
    movesOf(workbook(4), ops);
  });

  test('200 seeded entries hold the charge that the model gives after each move', () => {
    // Seeded edit lists of values, texts, clears, formats, merges, widths, and row and column
    // inserts and deletes on two sheets: each list mixes row restores and part restores of the
    // same parts in its own order.
    let seed = 7;
    const next = (n: number) => {
      // A 32-bit generator in integer arithmetic; the high bits choose.
      seed = (Math.imul(seed, 1103515245) + 12345) >>> 0;
      return Math.floor((seed / 2 ** 32) * n);
    };
    const two = (rows: number) => {
      const read = readXlsx(
        buildXlsx({
          sheets: ['S', 'T'].map((name) => ({
            name,
            rows: Array.from({ length: rows }, (_, r) =>
              row(
                r + 1,
                Array.from({ length: 6 }, (_, k) => c(`${COLS[k]}${r + 1}`, r * 10 + k))
              )
            ).join(''),
          })),
        })
      );
      if (!read.ok) throw new Error('the workbook did not read');
      return read.pkg;
    };
    const pkg = two(4);
    const opOf = (): WorkbookOp => {
      const sheet = next(3) ? 'S' : 'T';
      const top = 1 + next(4);
      const bottom = top + next(3);
      const cell = `${COLS[next(8)]}${1 + next(6)}`;
      switch (next(10)) {
        case 7:
          return { op: 'deleteRows', sheet, start: top, count: 1 + next(2) };
        case 8:
          return { op: 'insertColumns', sheet, start: 1 + next(4), count: 1 };
        case 9:
          return { op: 'deleteColumns', sheet, start: 1 + next(4), count: 1 + next(2) };
        case 0:
          return {
            op: 'setCellValue',
            sheet,
            ref: cell,
            value: { type: 'number', value: next(999) },
          };
        case 1:
          return {
            op: 'setCellValue',
            sheet,
            ref: cell,
            value: { type: 'string', value: `t${next(50)}` },
          };
        case 2:
          return { op: 'clearValues', sheet, ref: `A${top}:C${bottom}` };
        case 3:
          return {
            op: 'applyFormat',
            sheet,
            ref: `B${top}:D${bottom}`,
            patch: { bold: next(2) === 1 },
          };
        case 4: {
          const r = 10 + next(20);
          return { op: 'mergeCells', sheet, ref: `A${r}:B${r}` };
        }
        case 5:
          return { op: 'setColumnWidth', sheet, first: 1 + next(4), last: 5, width: 5 + next(20) };
        default:
          return { op: 'insertRows', sheet, start: 1 + next(5), count: 1 };
      }
    };
    let entries = 0;
    let larger = 0;
    while (entries < 200) {
      const ops = Array.from({ length: 2 + next(8) }, opOf);
      // A list that is refused, or that changes nothing, keeps no entry.
      const r = applyOps(pkg, ops);
      if (!r.ok || r.pkg === pkg) continue;
      entries += 1;
      expect({
        ops,
        within: inverseCharge(r.inverse, r.pkg).undo <= boundOf(r.inverse, r.pkg),
      }).toEqual({
        ops,
        within: true,
      });
      const { charge, again } = chargeOf(pkg, ops);
      if (again !== charge) larger += 1;
      movesOf(pkg, ops);
    }
    // Some of the entries hold other content after an undo and a redo.
    expect(larger).toBeGreaterThan(0);
  });
});
