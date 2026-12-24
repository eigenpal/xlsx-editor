// The executable map of movement and metadata (change `workbook-table-editing`, task 4.1, work
// check `range.move`): each kind of metadata on C3:E5 of `Data` against each structural op at
// each place, each value edit, a merge, and undo and redo. The rows and their expected outcomes
// are in `metadata-movement-cases.ts`. A refused edit writes nothing. An applied edit moves each
// reference to the range that the map states, moves the cells as row and column arithmetic in
// this file states, leaves every other item of the inventory as it was (exact text, and exact
// bytes for a part that the reader keeps as bytes), survives a save of the save copy and a
// reopen, and counts its moved references, its untouched references, its refused writes and its
// part checks exactly. The save copy differs from the live package only by `@invalid="1"` on a
// pivot cache whose source range changed (`x:pivotCacheDefinition`, `CT_PivotCacheDefinition`,
// ECMA-376 Part 1, 18.10.1.67). The sheet filter moves with some row edits and refuses the others.
// Every other blocker stays (design "Core ownership of structural edits").

import { describe, expect, test } from 'bun:test';
import { readXlsx, type XlsxPackage } from '../package/package.ts';
import type { WorkbookDocumentStore } from '../store/document-store.ts';
import { saveXlsx } from '../package-write/save.ts';
import { workProbeTestRecorder } from '../work-probe.ts';
import { moveWorkTestRecorder } from '../structure/move-work.ts';
import type { StructuralOpName, WorkbookOp } from '../store/ops.ts';
import { attr, child, children, path, textOf } from '../package/query.ts';
import { workbookIndex } from '../workbook/workbook-index.ts';
import { cell, formulaOf, refsOf, sheetRoot, storeOf } from './structure-helpers.ts';
import { c, row } from '../../../../../scripts/fixtures/builder.ts';
import {
  ABSENT_MOVEMENTS,
  BASE_ITEMS,
  KIND_ITEMS,
  METADATA,
  PLACES,
  RECORD_CELLS,
  TABLE_HEADER_CELLS,
  VALUE_EDITS,
  inventory,
  storeOfKind,
  structuralMovements,
  structuralOutcome,
  structuralOp,
  type MetadataKind,
  type Place,
} from './metadata-movement-cases.ts';

const moves = moveWorkTestRecorder();
const probe = workProbeTestRecorder();

/** The kinds whose expected structural outcome is of one form. */
const byOutcome = (form: MetadataKind['structural']['kind']) =>
  METADATA.filter((k) => k.structural.kind === form);

// ---------------------------------------------------------------- an independent cell model

const colNumber = (letters: string) =>
  [...letters].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
function colLetters(n: number): string {
  let out = '';
  for (let k = n; k > 0; k = Math.floor((k - 1) / 26))
    out = String.fromCharCode(65 + ((k - 1) % 26)) + out;
  return out;
}

/** Where a structural op puts the cell `ref`, or undefined when it deletes the cell. */
function movedCell(ref: string, name: StructuralOpName, place: Place): string | undefined {
  const [, letters, digits] = /^([A-Z]+)(\d+)$/.exec(ref)!;
  const rows = name.endsWith('Rows');
  const [start, count] = PLACES[name.startsWith('insert') ? 'insert' : 'delete'][place]!;
  let at = rows ? Number(digits) : colNumber(letters!);
  if (name.startsWith('insert')) {
    if (at >= start) at += count;
  } else {
    if (at >= start && at < start + count) return undefined;
    if (at >= start + count) at -= count;
  }
  return rows ? `${letters}${at}` : `${colLetters(at)}${digits}`;
}

function movedCells(
  cells: Readonly<Record<string, string>>,
  name: StructuralOpName,
  place: Place
): Record<string, string> {
  const out: Record<string, string> = {};
  for (const [ref, text] of Object.entries(cells)) {
    const to = movedCell(ref, name, place);
    if (to) out[to] = text;
  }
  return out;
}

/** The cells of `Data` as `value|cell format index`, without the cells that hold neither. */
function cellsOf(pkg: XlsxPackage): Record<string, string> {
  const out: Record<string, string> = {};
  for (const r of children(child(sheetRoot(pkg, 'Data'), 'x:sheetData'), 'x:row'))
    for (const el of children(r, 'x:c')) {
      const v = child(el, 'x:v');
      const text = `${v ? textOf(v) : textOf(path(el, 'x:is', 'x:t'))}|${attr(el, 's') ?? '0'}`;
      if (text !== '|0') out[attr(el, 'r')!] = text;
    }
  return out;
}

const withoutEmpty = (cells: Readonly<Record<string, string>>) =>
  Object.fromEntries(Object.entries(cells).filter(([, text]) => text !== '|0'));

const startCells = (kind: MetadataKind) =>
  kind.id === 'table' ? { ...TABLE_HEADER_CELLS, ...RECORD_CELLS } : { ...RECORD_CELLS };

const PIVOT = '/xl/pivotCache/pivotCacheDefinition1.xml';
const hex = (bytes: Uint8Array) =>
  Array.from(bytes, (b) => b.toString(16).padStart(2, '0')).join('');
const bytesOf = (pkg: XlsxPackage, name: string): Uint8Array => {
  const part = pkg.parts.get(name);
  if (part?.kind !== 'binary') throw new Error(`${name} is not kept as bytes`);
  return part.bytes;
};

/**
 * The save copy of a store (`saveCopy`), the package that a save writes. It holds the parts of the
 * live package as the same objects, apart from the pivot cache part when `invalidated`: that part
 * then has the bytes of the live part with ` invalid="1"` after the element name.
 */
function saveCopyOf(store: WorkbookDocumentStore, invalidated: boolean): XlsxPackage {
  const live = store.package;
  const copy = store.saveCopy();
  expect([...copy.parts.keys()].sort()).toEqual([...live.parts.keys()].sort());
  const differ = [...copy.parts].filter(([name, part]) => live.parts.get(name) !== part);
  expect(differ.map(([name]) => name)).toEqual(invalidated ? [PIVOT] : []);
  if (invalidated) {
    const text = new TextDecoder().decode(bytesOf(live, PIVOT));
    expect(text.startsWith('<pivotCacheDefinition xmlns=')).toBe(true);
    const want = text.replace('<pivotCacheDefinition ', '<pivotCacheDefinition invalid="1" ');
    expect(new TextDecoder().decode(bytesOf(copy, PIVOT))).toBe(want);
  }
  return copy;
}

/** Save the save copy of a store and reopen it; the reopened package must read. */
function reopen(
  store: WorkbookDocumentStore,
  invalidated: boolean
): { bytes: ReturnType<typeof saveXlsx>; pkg: XlsxPackage } {
  const bytes = saveXlsx(saveCopyOf(store, invalidated));
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error(`the saved package does not read: ${JSON.stringify(read.error)}`);
  return { bytes, pkg: read.pkg };
}

/**
 * The text of the item that a structural op changes, from its text before the op, or undefined
 * when the op removes it. Written apart from the store: a range attribute takes the moved range of
 * `MOVED_RANGE`, and the anchor takes the cell indexes and offset of `MOVED_ANCHOR` on the axis of
 * the op. Every other character stays.
 */
function ownerAfter(kind: MetadataKind, text: string, name: StructuralOpName, place: Place) {
  const expected = kind.expect!(name, place);
  if (expected === 'gone') return undefined;
  // The item of a defined name or of a formula is its text, which the map states whole.
  if (kind.id === 'defined name' || kind.id === 'formula on another sheet')
    return expected as string;
  if (Array.isArray(expected)) {
    const [from, to, toOff] = expected as readonly number[];
    const key = name.endsWith('Rows') ? 'row' : 'col';
    const at = (s: string, tag: string, index: number, off?: number) =>
      s.replace(
        new RegExp(`(<xdr:${tag}>.*?<xdr:${key}>)\\d+(</xdr:${key}><xdr:${key}Off>)(\\d+)`),
        (_m, a: string, b: string, o: string) => `${a}${index}${b}${off ?? o}`
      );
    return at(at(text, 'from', from!), 'to', to!, toOff);
  }
  expect(text.split('"C3:E5"').length).toBe(2);
  return text.replace('"C3:E5"', `"${expected as string}"`);
}

const NO_WORK = { movedReferences: 0, untouchedReferences: 0, refusedWrites: 0 };

/**
 * The children of `x:worksheet` in the order of the `CT_Worksheet` sequence (ECMA-376 Part 1,
 * 18.3.1.99; Transitional sml.xsd). Both `x:cols` and `x:conditionalFormatting` can repeat.
 */
const WORKSHEET_ORDER = [
  'sheetPr',
  'dimension',
  'sheetViews',
  'sheetFormatPr',
  'cols',
  'sheetData',
  'sheetCalcPr',
  'sheetProtection',
  'protectedRanges',
  'scenarios',
  'autoFilter',
  'sortState',
  'dataConsolidate',
  'customSheetViews',
  'mergeCells',
  'phoneticPr',
  'conditionalFormatting',
  'dataValidations',
  'hyperlinks',
  'printOptions',
  'pageMargins',
  'pageSetup',
  'headerFooter',
  'rowBreaks',
  'colBreaks',
  'customProperties',
  'cellWatches',
  'ignoredErrors',
  'smartTags',
  'drawing',
  'legacyDrawing',
  'legacyDrawingHF',
  'drawingHF',
  'picture',
  'oleObjects',
  'controls',
  'webPublishItems',
  'tableParts',
  'extLst',
];

/** The child names of the worksheet `Data`, which must follow `WORKSHEET_ORDER`. */
function expectWorksheetOrder(pkg: XlsxPackage): readonly string[] {
  const names = sheetRoot(pkg, 'Data')
    .children.filter((n) => n.type === 'element')
    .map((n) => (n.type === 'element' ? n.local : ''));
  const at = names.map((n) => WORKSHEET_ORDER.indexOf(n));
  expect(at).not.toContain(-1);
  for (let k = 1; k < at.length; k += 1) {
    const repeat =
      at[k] === at[k - 1] && (names[k] === 'cols' || names[k] === 'conditionalFormatting');
    expect(at[k]! > at[k - 1]! || repeat).toBe(true);
  }
  return names;
}

// ---------------------------------------------------------------- the lists of the map

describe('the operations and places of the map', () => {
  // Pinned apart from the cases module, so that a row that leaves the map fails here.
  test('the structural ops act at five insert places and seven delete places', () => {
    expect(PLACES).toEqual({
      insert: { past: [8, 1], ahead: [1, 1], edge: [3, 1], inside: [4, 2], 'just-after': [6, 1] },
      delete: {
        past: [8, 1],
        ahead: [1, 1],
        inside: [4, 1],
        'crosses-start': [2, 2],
        'crosses-end': [4, 3],
        covers: [3, 3],
        wider: [2, 5],
      },
    });
    const ops = ['insertRows', 'deleteRows', 'insertColumns', 'deleteColumns'];
    const places = (name: string) =>
      name.startsWith('insert')
        ? ['past', 'ahead', 'edge', 'inside', 'just-after']
        : ['past', 'ahead', 'inside', 'crosses-start', 'crosses-end', 'covers', 'wider'];
    expect(structuralMovements().map(([n, p]) => `${n} ${p}`)).toEqual(
      ops.flatMap((n) => places(n).map((p) => `${n} ${p}`))
    );
  });
  test('the value edits are a paste, a clear, a copy, a cut and a merge', () => {
    expect(
      VALUE_EDITS.map((e) => [e.id, e.ops.map((o) => `${o.op} ${'ref' in o ? o.ref : ''}`)])
    ).toEqual([
      ['paste into a record cell', ['setCellValue D4']],
      ['clear the records', ['clearValues C4:E5']],
      ['copy a record cell to the empty cell F4', ['setCellValue F4', 'setCellFormatIndex F4']],
      [
        'cut a record cell to the empty cell F4',
        ['clearValues D4', 'clearFormats D4', 'setCellValue F4', 'setCellFormatIndex F4'],
      ],
      ['clear and merge record cells', ['clearValues D4:E5', 'mergeCells D4:E5']],
    ]);
    expect(METADATA.length).toBe(21);
  });
});

// ---------------------------------------------------------------- the inventory

describe('the inventory of each workbook of the map', () => {
  test('each kind has the items that the map states', () => {
    expect(Object.keys(KIND_ITEMS).sort()).toEqual(METADATA.map((k) => k.id).sort());
    for (const kind of METADATA) {
      const want = KIND_ITEMS[kind.id]!;
      expect(Object.keys(inventory(storeOfKind(kind).package)).sort()).toEqual(
        [...BASE_ITEMS, ...want.items].sort()
      );
      // A kind that moves names the one item that a structural op may change.
      expect(want.owner !== undefined).toBe(kind.structural.kind === 'moves');
      if (want.owner && !BASE_ITEMS.includes(want.owner)) expect(want.items).toContain(want.owner);
    }
  });
  test('each workbook starts with the cells of the model', () => {
    for (const kind of METADATA)
      expect(cellsOf(storeOfKind(kind).package)).toEqual(startCells(kind));
  });
  test('each worksheet keeps the child order of CT_Worksheet', () => {
    for (const kind of METADATA) expectWorksheetOrder(storeOfKind(kind).package);
    // `x:ignoredErrors` follows `x:pageSetup` and comes before any later child.
    const names = expectWorksheetOrder(
      storeOfKind(METADATA.find((k) => k.id === 'ignored errors')!).package
    );
    expect(names.slice(names.indexOf('pageSetup'))).toEqual(['pageSetup', 'ignoredErrors']);
  });
});

// ---------------------------------------------------------------- structural ops

describe('structural ops over metadata that refuses them', () => {
  for (const kind of METADATA)
    for (const [name, place] of structuralMovements()) {
      const expected = structuralOutcome(kind, name, place);
      if (expected.kind === 'moves') continue;
      test(`${kind.id}: ${name} ${place} is refused and writes nothing`, () => {
        const store = storeOfKind(kind);
        const before = store.package;
        moves.reset();
        probe.reset();
        const r = store.transact([structuralOp(name, place)]);
        expect(r.ok).toBe(false);
        if (r.ok) return;
        if (expected.kind === 'refused')
          expect({ code: r.rejection.code, subject: r.rejection.subject }).toEqual({
            code: expected.code,
            subject: expected.subject,
          });
        else if (expected.kind === 'locked')
          expect({ code: r.rejection.code, lock: r.rejection.lock }).toEqual({
            code: 'locked',
            lock: expected.lock,
          });
        expect(store.package).toBe(before);
        expect([store.canUndo, store.canRedo]).toEqual([false, false]);
        // One refused write. A protection refusal comes before the op reads any reference
        // (`sheet-protection.ts`), and a blocker refuses before it moves any; no touched part
        // was checked.
        expect(moves.snapshot()).toEqual({ ...NO_WORK, refusedWrites: 1 });
        expect(probe.snapshot().touchedPartChecks).toBe(0);
        expect(probe.snapshot().touchedSheetParts).toBe(0);
      });
    }
});

describe('structural ops over metadata that moves with them', () => {
  for (const kind of byOutcome('moves'))
    for (const [name, place] of structuralMovements()) {
      if (structuralOutcome(kind, name, place).kind !== 'moves') continue;
      test(`${kind.id}: ${name} ${place} moves it as the map states`, () => {
        const { owner } = KIND_ITEMS[kind.id]!;
        const store = storeOfKind(kind);
        const before = store.package;
        const items = inventory(before);
        const cells = cellsOf(before);
        const expected = kind.expect!(name, place);
        const changed = JSON.stringify(expected) !== JSON.stringify(kind.read!(before, name));
        const wantCells = movedCells(cells, name, place);
        const recordsMove = JSON.stringify(wantCells) !== JSON.stringify(cells);
        moves.reset();
        probe.reset();
        const r = store.transact([structuralOp(name, place)]);
        expect(r.ok).toBe(true);
        const after = store.package;
        expect(kind.read!(after, name)).toEqual(expected);

        // The counters: each reference of the kind is moved or left, once.
        const moved = kind.moves!(name, place);
        expect(moved > 0).toBe(changed);
        expect(moves.snapshot()).toEqual({
          movedReferences: moved,
          untouchedReferences: kind.references! - moved,
          refusedWrites: 0,
        });
        // One check of the touched parts. It walks the rows of `Data` when its records move,
        // and the rows of `Other` when its formula moves.
        const sheetParts = (recordsMove ? 1 : 0) + (owner === 'Other!A1' && changed ? 1 : 0);
        expect([probe.snapshot().touchedPartChecks, probe.snapshot().touchedSheetParts]).toEqual([
          1,
          sheetParts,
        ]);

        // The cells move as the model states, and every other item stays.
        expect(cellsOf(after)).toEqual(wantCells);
        const want: Record<string, string> = { ...items };
        const ownerText = ownerAfter(kind, items[owner!]!, name, place);
        if (ownerText === undefined) delete want[owner!];
        else want[owner!] = ownerText;
        const got = inventory(after);
        expect(got).toEqual(want);
        expect(got[owner!] !== items[owner!]).toBe(changed);

        if (!changed && !recordsMove) {
          expect(after).toBe(before);
          return;
        }
        expect(after).not.toBe(before);
        // Every changed package survives a save and a reopen with its values, formats and
        // metadata.
        const saved = reopen(store, false);
        expect(kind.read!(saved.pkg, name)).toEqual(expected);
        expect(cellsOf(saved.pkg)).toEqual(wantCells);
        expect(inventory(saved.pkg)).toEqual(got);
        expectWorksheetOrder(saved.pkg);
        // Undo puts back the cells and the inventory; redo writes the same bytes again.
        expect(store.undo().ok).toBe(true);
        expect(cellsOf(store.package)).toEqual(cells);
        expect(inventory(store.package)).toEqual(items);
        expect(store.redo().ok).toBe(true);
        expect(saveXlsx(saveCopyOf(store, false))).toEqual(saved.bytes);
      });
    }
});

describe('undo of a structural op', () => {
  for (const kind of byOutcome('moves'))
    test(`${kind.id}: undo puts back each part object`, () => {
      const store = storeOfKind(kind);
      const original = store.package;
      expect(store.transact([structuralOp('insertRows', 'ahead')]).ok).toBe(true);
      expect(store.undo().ok).toBe(true);
      // Each part is the original object, except the workbook part when the edit set the stale
      // flag of design D3 (`x:calcPr/@fullCalcOnLoad`), which undo never clears.
      const main = workbookIndex(original)!.mainPart;
      for (const [name, part] of store.package.parts)
        if (name !== main || !workbookIndex(store.package)!.fullCalcOnLoad)
          expect(part).toBe(original.parts.get(name)!);
      expect(workbookIndex(store.package)!.fullCalcOnLoad).toBe(kind.other !== undefined);
    });
});

// ---------------------------------------------------------------- value edits

describe('value edits over metadata', () => {
  // The value edits leave every kind of metadata where it is: it belongs to the cells, not to
  // their values. A merge of record cells is refused where it would meet a merged range, and
  // where it would meet a table (`table-edit/header-guard.ts`): a table holds no merged cell.
  const expectedOf = (kind: MetadataKind, what: string): string => {
    const merged = kind.sheet.merges !== undefined;
    const locked = kind.sheet.beforeMerges?.includes('<sheetProtection sheet="1"') ?? false;
    // On a protected sheet, the first op of each edit is refused for its locked cell.
    if (locked) return 'locked cell';
    if (what === 'clear and merge record cells' && merged) return 'merge-overlap';
    if (what === 'clear and merge record cells' && kind.id === 'table') return 'table-overlap';
    return 'stays';
  };
  for (const kind of METADATA)
    for (const edit of VALUE_EDITS)
      test(`${kind.id}: ${edit.id}`, () => {
        const store = storeOfKind(kind);
        const before = store.package;
        const items = inventory(before);
        moves.reset();
        probe.reset();
        const r = store.transact(edit.ops);
        const expected = expectedOf(kind, edit.id);
        // A value edit is not a structural op: it moves and refuses no reference.
        expect(moves.snapshot()).toEqual(NO_WORK);
        if (expected !== 'stays') {
          expect(r.ok).toBe(false);
          expect(store.package).toBe(before);
          // A refused edit writes nothing and adds no history. An op refusal checks no touched
          // part; the table guard refuses after the touched-part checks of the transaction.
          expect([store.canUndo, store.canRedo]).toEqual([false, false]);
          const checked = expected === 'table-overlap' ? 1 : 0;
          expect([probe.snapshot().touchedPartChecks, probe.snapshot().touchedSheetParts]).toEqual([
            checked,
            checked,
          ]);
          if (r.ok) return;
          const [code, lock] = expected.split(' ');
          expect([r.rejection.code, r.rejection.lock] as readonly unknown[]).toEqual([code, lock]);
          return;
        }
        expect(r.ok).toBe(true);
        const after = store.package;
        expect(after).not.toBe(before);
        expect([probe.snapshot().touchedPartChecks, probe.snapshot().touchedSheetParts]).toEqual([
          1, 1,
        ]);
        const wantCells = withoutEmpty({
          ...(kind.id === 'table' ? TABLE_HEADER_CELLS : {}),
          ...edit.cells,
        });
        expect(cellsOf(after)).toEqual(wantCells);
        const got = inventory(after);
        const want: Record<string, string> = { ...items };
        if (edit.merges) {
          expect(items['sheet:mergeCells']).toBeUndefined();
          expect(refsOf(after, 'Data', 'x:mergeCells', 'x:mergeCell')).toEqual([...edit.merges]);
          want['sheet:mergeCells'] = got['sheet:mergeCells']!;
        }
        expect(got).toEqual(want);
        // A pivot cache of C3:E5 is out of date when the stored content of C3:E5 changed.
        const sourceChanged = Object.keys(RECORD_CELLS).some(
          (ref) => (edit.cells[ref] ?? '|0') !== RECORD_CELLS[ref]
        );
        const invalidated = kind.id === 'pivot cache part' && sourceChanged;
        const saved = reopen(store, invalidated);
        expect(cellsOf(saved.pkg)).toEqual(wantCells);
        const savedItems = { ...got };
        if (invalidated)
          savedItems[`part:${PIVOT}`] = `bytes ${hex(bytesOf(saveCopyOf(store, true), PIVOT))}`;
        expect(inventory(saved.pkg)).toEqual(savedItems);
        expectWorksheetOrder(saved.pkg);
        expect(store.undo().ok).toBe(true);
        expect(cellsOf(store.package)).toEqual(startCells(kind));
        expect(inventory(store.package)).toEqual(items);
        expect(store.redo().ok).toBe(true);
        expect(saveXlsx(saveCopyOf(store, invalidated))).toEqual(saved.bytes);
      });
});

// ---------------------------------------------------------------- formula counters

describe('the movement counters of formula text', () => {
  const book = (data: string, other = row(1, [])) =>
    storeOf({
      sheets: [
        { name: 'Data', rows: data },
        { name: 'Other', rows: other },
      ],
    });
  const insertRow2: WorkbookOp = { op: 'insertRows', sheet: 'Data', start: 2, count: 1 };
  const counted = (store: ReturnType<typeof book>, op: WorkbookOp) => {
    moves.reset();
    expect(store.transact([op]).ok).toBe(true);
    return moves.snapshot();
  };

  test('a formula with no reference counts nothing', () => {
    const store = book(row(1, ['<c r="B1"><f>1+1</f><v>2</v></c>']));
    expect(counted(store, insertRow2)).toEqual(NO_WORK);
    expect(formulaOf(store.package, 'Data', 'B1')).toBe('1+1');
  });
  test('each reference of a formula counts once, moved or untouched', () => {
    // A1 stays; A2 and A3 move down one row.
    const store = book(row(1, []), row(1, ['<c r="A1"><f>Data!A1+Data!A2+Data!A3</f></c>']));
    expect(counted(store, insertRow2)).toEqual({
      ...NO_WORK,
      movedReferences: 2,
      untouchedReferences: 1,
    });
    expect(formulaOf(store.package, 'Other', 'A1')).toBe('Data!A1+Data!A3+Data!A4');
  });
  test('ranges of another sheet, of unmoved cells and of moved cells count apart', () => {
    // The insert of row 2 of Data leaves Other!B1:Other!B2 (another sheet) and Data!A1:Data!C1
    // (above the insert), and moves only the end A3 of Data!A1:Data!A3.
    const formula = 'SUM(Other!B1:Other!B2,Data!A1:Data!C1,Data!A1:Data!A3)';
    const store = book(row(2, [c('A2', 5)]), row(1, [`<c r="A1"><f>${formula}</f></c>`]));
    expect(counted(store, insertRow2)).toEqual({
      ...NO_WORK,
      movedReferences: 1,
      untouchedReferences: 2,
    });
    expect(formulaOf(store.package, 'Other', 'A1')).toBe(
      'SUM(Other!B1:Other!B2,Data!A1:Data!C1,Data!A1:Data!A4)'
    );
  });
  test('a range that joins two references of one sheet counts once', () => {
    const store = book(row(1, []), row(1, ['<c r="A1"><f>Data!A1:Data!A3</f></c>']));
    expect(counted(store, insertRow2)).toEqual({ ...NO_WORK, movedReferences: 1 });
    expect(formulaOf(store.package, 'Other', 'A1')).toBe('Data!A1:Data!A4');
  });
  test('a range of two cell references counts once', () => {
    const store = book(row(1, []), row(1, ['<c r="A1"><f>SUM(Data!A1:A3)</f></c>']));
    expect(counted(store, insertRow2)).toEqual({ ...NO_WORK, movedReferences: 1 });
    expect(formulaOf(store.package, 'Other', 'A1')).toBe('SUM(Data!A1:A4)');
  });
  test('a shared formula counts the references of its master and of each copy', () => {
    // B1 holds the master `A5`; B2 shares it, as `A6`. The op moves A5 to A6, A6 to A7 and B2
    // to B3 (`moveShared` moves the text of the master and the own text of each copy).
    const store = book(
      row(1, ['<c r="B1"><f t="shared" ref="B1:B2" si="0">A5</f><v>0</v></c>']) +
        row(2, ['<c r="B2"><f t="shared" si="0"/><v>0</v></c>']) +
        row(5, ['<c r="A5"><v>1</v></c>'])
    );
    expect(counted(store, insertRow2)).toEqual({ ...NO_WORK, movedReferences: 2 });
    expect(formulaOf(store.package, 'Data', 'B1')).toBe('A6');
    expect(cell(store.package, 'Data', 'B3')).toBeDefined();
  });
});

// ---------------------------------------------------------------- gaps

describe('value edits of a table header row', () => {
  // ECMA-376 Part 1, 18.5.1.3: `x:tableColumn/@name` "is what shall be displayed in the header
  // row". The table guard (`table-edit/header-guard.ts`) sends an edit of a header row to the
  // header check (`table-edit/validate-headers.ts`), which refuses a header cell whose text is no
  // longer the name of its column. `renameTableColumn` changes both together.
  const table = METADATA.find((k) => k.id === 'table')!;
  const edits: readonly (readonly [string, readonly WorkbookOp[]])[] = [
    [
      'a value in a header cell',
      [
        {
          op: 'setCellValue',
          sheet: 'Data',
          ref: 'D3',
          value: { type: 'string', value: 'Renamed' },
        },
      ],
    ],
    ['a clear of the header row', [{ op: 'clearValues', sheet: 'Data', ref: 'C3:E3' }]],
  ];
  for (const [what, ops] of edits)
    test(`${what} is refused, and the workbook stays`, () => {
      const store = storeOfKind(table);
      const before = store.package;
      expect(cell(before, 'Data', 'D3')).toBeDefined();
      const r = store.transact(ops);
      expect(r.ok ? 'ok' : r.rejection.code).toBe('table-header');
      expect(store.package).toBe(before);
    });
  test('a merge of cleared record cells inside the table is refused', () => {
    // `x:mergeCell` (18.3.1.54): the table guard refuses a new merged range that meets a table.
    const store = storeOfKind(table);
    const before = store.package;
    const r = store.transact([
      { op: 'clearValues', sheet: 'Data', ref: 'D4:E5' },
      { op: 'mergeCells', sheet: 'Data', ref: 'D4:E5' },
    ]);
    expect(r.ok ? 'ok' : r.rejection.code).toBe('table-overlap');
    expect(store.package).toBe(before);
    expect(child(sheetRoot(store.package, 'Data'), 'x:mergeCells')).toBeUndefined();
  });
});

describe('movements without a typed op', () => {
  test('the store has no sort, fill, range move, or cut that carries metadata', () => {
    // A type-level check: none of these names is a `WorkbookOp`. The map runs nothing for them.
    type Names = WorkbookOp['op'];
    const absent: {
      readonly [K in (typeof ABSENT_MOVEMENTS)[number]]: K extends Names ? never : true;
    } = {
      sort: true,
      fill: true,
      cutWithMetadata: true,
      moveRange: true,
    };
    expect(Object.keys(absent)).toEqual([...ABSENT_MOVEMENTS]);
  });
});

// ---------------------------------------------------------------- the last row and column

describe('structural ops at the last row and the last column', () => {
  // ECMA-376 Part 1, 18.17.5.1: cell references range from A1 to XFD1048576.
  const LAST = {
    insertRows: 1_048_576,
    deleteRows: 1_048_576,
    insertColumns: 16_384,
    deleteColumns: 16_384,
  };
  for (const kind of byOutcome('moves'))
    for (const [name, start] of Object.entries(LAST)) {
      if (structuralOutcome(kind, name as StructuralOpName, 'past').kind !== 'moves') continue;
      test(`${kind.id}: ${name} at the last index changes nothing`, () => {
        const store = storeOfKind(kind);
        const before = store.package;
        moves.reset();
        probe.reset();
        const op = { op: name, sheet: 'Data', start, count: 1 } as WorkbookOp;
        expect(store.transact([op]).ok).toBe(true);
        expect(store.package).toBe(before);
        expect(moves.snapshot()).toEqual({ ...NO_WORK, untouchedReferences: kind.references! });
        expect([probe.snapshot().touchedPartChecks, probe.snapshot().touchedSheetParts]).toEqual([
          1, 0,
        ]);
      });
    }

  // An empty merged range that ends at the last row or column: an insert before it would move it
  // past the grid, so it refuses; a delete of the last index shrinks it.
  const EDGES = [
    ['rows', 'C1048575:E1048576', 'C1048575:E1048575'],
    ['columns', 'XFC3:XFD5', 'XFC3:XFC5'],
  ] as const;
  for (const [axis, merge, shrunk] of EDGES) {
    const last = axis === 'rows' ? 1_048_576 : 16_384;
    const insert = axis === 'rows' ? 'insertRows' : 'insertColumns';
    const remove = axis === 'rows' ? 'deleteRows' : 'deleteColumns';
    const edgeStore = () =>
      storeOf({ sheets: [{ name: 'Data', rows: row(4, [c('D4', 2)]), merges: [merge] }] });
    for (const start of [1, last])
      test(`a merged range at the last ${axis}: ${insert} at ${start} is refused`, () => {
        const store = edgeStore();
        const before = store.package;
        moves.reset();
        probe.reset();
        const r = store.transact([{ op: insert, sheet: 'Data', start, count: 1 }]);
        expect(r.ok).toBe(false);
        if (r.ok) return;
        expect([r.rejection.code, r.rejection.subject]).toEqual(['grid-full', `Data!${merge}`]);
        expect(store.package).toBe(before);
        expect([store.canUndo, store.canRedo]).toEqual([false, false]);
        expect(moves.snapshot()).toEqual({ ...NO_WORK, refusedWrites: 1 });
        expect([probe.snapshot().touchedPartChecks, probe.snapshot().touchedSheetParts]).toEqual([
          0, 0,
        ]);
      });
    test(`a merged range at the last ${axis}: ${remove} of the last one shrinks it`, () => {
      const store = edgeStore();
      moves.reset();
      expect(store.transact([{ op: remove, sheet: 'Data', start: last, count: 1 }]).ok).toBe(true);
      expect(refsOf(store.package, 'Data', 'x:mergeCells', 'x:mergeCell')).toEqual([shrunk]);
      expect(moves.snapshot()).toEqual({ ...NO_WORK, movedReferences: 1 });
      const saved = reopen(store, false);
      expect(refsOf(saved.pkg, 'Data', 'x:mergeCells', 'x:mergeCell')).toEqual([shrunk]);
      expect(cellsOf(saved.pkg)).toEqual({ D4: '2|0' });
    });
  }
});
