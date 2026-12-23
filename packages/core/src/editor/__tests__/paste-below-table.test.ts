// The notice of a paste that leaves data below a table (`paste-below-table.ts`; `x:table/@ref`,
// `CT_Table`, ECMA-376 Part 1, 18.5.1.2): which pastes give it, what it says, and when it ends.
// The workbook is the synthetic table fixture: `Fruit` at `A1:B3` on the sheet `S`.

import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import {
  buildXlsx,
  c,
  row,
  type FixtureWorkbook,
} from '../../../../../scripts/fixtures/builder.ts';
import { TABLE_CONTENT_TYPE } from '../../../../../scripts/fixtures/table-cases.ts';
import {
  cellText,
  fruitWorkbook,
  fruitXml,
  tablesOn,
  TABLE_REL,
} from '../../store/__tests__/table-edit-helpers.ts';
import { readXlsx } from '../../store/index.ts';
import type { TableInfo, TableRange } from '../../store/workbook/table-index.ts';
import type { FontSource } from '../../layout/index.ts';
import { createXlsxEditor, type XlsxEditorInstance } from '../index.ts';
import { statusSlice, statusView } from '../chrome-status.ts';
import { englishText } from '../english.ts';
import { MAX_JOIN_READS, tablesAbovePaste } from '../paste-below-table.ts';

const fontsDir = join(
  dirname(Bun.resolveSync('@docx-editor.dev/fonts/package.json', import.meta.dir)),
  'assets'
);
const FONTS: FontSource[] = [
  {
    family: 'Carlito',
    bold: false,
    italic: false,
    bytes: new Uint8Array(readFileSync(join(fontsDir, 'Carlito-Regular.ttf'))),
    origin: 'substitute',
  },
];

let viewers: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const v of viewers) v.destroy();
  viewers = [];
});

async function open(
  options: Parameters<typeof fruitWorkbook>[0] = {},
  workbook: FixtureWorkbook = fruitWorkbook(options)
) {
  const doc = new Window().document as unknown as Document;
  const host = doc.createElement('div');
  doc.body.appendChild(host);
  const viewer = createXlsxEditor({ fonts: FONTS });
  viewers.push(viewer);
  viewer.attach(host);
  await viewer.load(buildXlsx(workbook));
  return viewer;
}

const FRUIT = { table: 'Fruit', range: 'A1:B3', count: 1 };
const notice = (v: XlsxEditorInstance) => v.snapshot().pasteBelowTable;

function paste(v: XlsxEditorInstance, row: number, col: number, text: string) {
  v.select({ row, col });
  return v.paste({ text });
}

function strip(v: XlsxEditorInstance) {
  const view = statusView(statusSlice(v.snapshot()), false, englishText);
  if (view.kind !== 'strip') throw new Error(view.kind);
  return view;
}

describe('a paste that leaves data below a table', () => {
  test('text in the row below the table gives the notice, and the table keeps its range', async () => {
    const v = await open();
    expect(notice(v)).toBeNull();
    expect(paste(v, 3, 0, 'Plums\t4\nFigs\t6\n').ok).toBe(true);
    expect(notice(v)).toEqual(FRUIT);
    const [first, ...rest] = strip(v).notices;
    expect(first).toMatchObject({
      id: 'pasteBelowTable',
      on: true,
      short: false,
      text: 'The data that you pasted below the table Fruit (A1:B3) is not in the table. Formulas that refer to the table by name do not include that data. Check them before you use their results.',
      brief: 'Some pasted data is not in the table above it.',
    });
    expect(rest.find((n) => n.on)).toMatchObject({ id: 'stale', short: true });
    const saved = readXlsx(v.save()!);
    if (!saved.ok) throw new Error('save');
    expect(tablesOn(saved.pkg, 'S')[0]!.range).toEqual([0, 0, 2, 1]);
  });

  test('copied cells give the notice, inside and past the last row of the table', async () => {
    const v = await open();
    v.select({ row: 1, col: 0 }, { row: 2, col: 1 });
    const copy = v.copy();
    if (!copy.ok) throw new Error(copy.refusal.code);
    v.select({ row: 2, col: 0 });
    expect(v.paste({ token: copy.content.token }).ok).toBe(true);
    expect(notice(v)).toEqual(FRUIT);
  });

  test('a cut from the table to the row below it gives the notice', async () => {
    const v = await open();
    v.select({ row: 2, col: 0 }, { row: 2, col: 1 });
    const cut = v.cut();
    if (!cut.ok) throw new Error(cut.refusal.code);
    v.select({ row: 3, col: 0 });
    expect(v.paste({ token: cut.content.token }).ok).toBe(true);
    expect(notice(v)).toEqual(FRUIT);
  });

  test('the same text again changes no cell and keeps the notice', async () => {
    const v = await open();
    paste(v, 3, 0, 'Plums\t4');
    const { revision } = v.snapshot();
    expect(paste(v, 3, 0, 'Plums\t4').ok).toBe(true);
    expect(v.snapshot().revision).toBe(revision);
    expect(notice(v)).toEqual(FRUIT);
  });
});

describe('a later batch below a table', () => {
  test('data joined to the table by earlier rows gives the notice again', async () => {
    const v = await open();
    paste(v, 3, 0, 'Plums\t4');
    paste(v, 4, 0, 'Figs\t6');
    expect(notice(v)).toEqual(FRUIT);
    // The rows can also come from the file.
    await v.load(v.save()!);
    expect(notice(v)).toBeNull();
    paste(v, 5, 0, 'Kiwis\t2');
    expect(notice(v)).toEqual(FRUIT);
  });

  test('an empty row between the earlier rows and the paste gives no notice', async () => {
    const v = await open();
    paste(v, 3, 0, 'Plums\t4');
    paste(v, 5, 0, 'Figs\t6');
    expect(notice(v)).toBeNull();
  });

  test('the same words again differ from the words before, so they are announced', async () => {
    const v = await open();
    const said = () => strip(v).notices[0]!.text;
    paste(v, 3, 0, 'Plums\t4');
    const first = said();
    paste(v, 4, 0, 'Figs\t6');
    const second = said();
    paste(v, 5, 0, 'Kiwis\t2');
    expect(second).not.toBe(first);
    expect(second.trim()).toBe(first);
    expect(said()).toBe(first);
  });
});

test('a paste below two tables names the first and counts the other', async () => {
  const wb = fruitWorkbook({
    tableParts:
      '<tableParts count="2"><tablePart r:id="rIdT1"/><tablePart r:id="rIdT2"/></tableParts>',
  });
  const [sheet, ...others] = wb.sheets;
  const notes = fruitXml()
    .replace('id="3" name="Fruit" displayName="Fruit"', 'id="4" name="Notes" displayName="Notes"')
    .replaceAll('A1:B3', 'C1:C2')
    .replace('count="2"><tableColumn id="1" name="Item"/>', 'count="1">')
    .replace('name="Qty"', 'name="Note"');
  const v = await open(
    {},
    {
      ...wb,
      sheets: [
        { ...sheet!, rels: [...sheet!.rels!, ['rIdT2', TABLE_REL, '../tables/table2.xml']] },
        ...others,
      ],
      extraParts: [
        ...wb.extraParts!,
        ['xl/tables/table2.xml', TABLE_CONTENT_TYPE, new TextEncoder().encode(notes)],
      ],
    }
  );
  paste(v, 2, 0, 'Pears\t5\ty\nPlums\t4\tz');
  expect(notice(v)).toEqual({ ...FRUIT, count: 2 });
  expect(strip(v).notices[0]!.text).toEndWith(' 1 other table also has pasted data below it.');
});

describe('a paste with no data left below a table', () => {
  test.each([
    ['with an empty first row', 3, 0, '\t\nPlums\t4'],
    ['of a lone apostrophe, which gives an empty cell', 3, 0, "'"],
    ['inside the table', 1, 0, 'Plums\t4\nFigs\t6'],
    ['with an empty row under the table', 4, 0, 'Plums\t4'],
    ['beside the table', 3, 2, 'note'],
    ['past the table, with only empty cells below it', 2, 0, 'Plums\t4\n\t\n'],
    ['past the table, with data only beside its columns', 2, 1, '4\n\tnote'],
  ])('%s gives no notice', async (_, row, col, text) => {
    const v = await open();
    expect(paste(v, row, col, text).ok).toBe(true);
    expect(notice(v)).toBeNull();
  });

  test('empty copied cells below the table give no notice', async () => {
    const v = await open();
    v.select({ row: 8, col: 0 }, { row: 9, col: 1 });
    const copy = v.copy();
    if (!copy.ok) throw new Error(copy.refusal.code);
    v.select({ row: 3, col: 0 });
    expect(v.paste({ token: copy.content.token }).ok).toBe(true);
    expect(notice(v)).toBeNull();
  });

  test('a sheet with no table gives no notice', async () => {
    const v = await open();
    v.setActiveSheet(1);
    expect(paste(v, 1, 0, '4').ok).toBe(true);
    expect(notice(v)).toBeNull();
  });

  test('a refused paste gives no notice', async () => {
    const v = await open({ protect: true });
    const locked = paste(v, 3, 0, 'Plums\t4');
    expect(locked.ok ? null : locked.refusal.code).toBe('locked');
    expect(notice(v)).toBeNull();
    const merged = await open({ merges: ['A5:B5'] });
    const met = paste(merged, 3, 0, 'Plums\t4\nFigs\t6');
    expect(met.ok ? null : met.refusal.code).toBe('merged-range');
    expect(notice(merged)).toBeNull();
    const view = await open();
    view.setMode('view');
    const viewing = paste(view, 3, 0, 'Plums\t4');
    expect(viewing.ok ? null : viewing.refusal.code).toBe('view-mode');
    expect(notice(view)).toBeNull();
  });
});

describe('the end of the notice', () => {
  test('a new selection keeps it, and another sheet hides it until the user comes back', async () => {
    const v = await open();
    paste(v, 3, 0, 'Plums\t4');
    v.select({ row: 0, col: 3 });
    expect(notice(v)).toEqual(FRUIT);
    v.setActiveSheet(1);
    expect(notice(v)).toBeNull();
    v.setActiveSheet(0);
    expect(notice(v)).toEqual(FRUIT);
  });

  test('an undo, a later edit, a later paste elsewhere, and a new workbook end it', async () => {
    const v = await open();
    paste(v, 3, 0, 'Plums\t4');
    v.undo();
    expect(notice(v)).toBeNull();
    paste(v, 3, 0, 'Plums\t4');
    v.enterValue('5', { row: 8, col: 3 });
    expect(notice(v)).toBeNull();
    paste(v, 4, 0, 'Figs\t6');
    paste(v, 8, 3, '7');
    expect(notice(v)).toBeNull();
    paste(v, 3, 0, 'Kiwis\t2');
    expect(notice(v)).toEqual(FRUIT);
    await v.load(buildXlsx(fruitWorkbook()));
    expect(notice(v)).toBeNull();
  });

  test('a redo of the paste gives it again', async () => {
    const v = await open();
    v.enterValue('5', { row: 8, col: 3 });
    paste(v, 3, 0, 'Plums\t4');
    v.undo();
    v.undo();
    v.redo();
    expect(notice(v)).toBeNull();
    v.redo();
    expect(notice(v)).toEqual(FRUIT);
  });

  test('a redo of another edit never gives it', async () => {
    const v = await open();
    paste(v, 3, 0, 'Plums\t4');
    v.undo();
    // The new edit drops the redo of the paste, and leaves the same depth after its own undo.
    v.enterValue('Figs', { row: 3, col: 0 });
    v.undo();
    v.redo();
    expect(notice(v)).toBeNull();
  });

  test('a redo of the paste gives it again after later edits and pastes were undone', async () => {
    const v = await open();
    paste(v, 3, 0, 'Plums\t4');
    v.enterValue('5', { row: 8, col: 3 });
    v.undo();
    v.undo();
    expect(notice(v)).toBeNull();
    v.redo();
    expect(notice(v)).toEqual(FRUIT);
    // The next redo is of the typed value.
    v.redo();
    expect(notice(v)).toBeNull();
    v.undo();
    v.undo();
    // A new edit drops both steps. Two batches then give a notice for each redo.
    paste(v, 3, 0, 'Plums\t4');
    paste(v, 4, 0, 'Figs\t6');
    for (let round = 0; round < 3; round += 1) {
      v.undo();
      v.undo();
      expect(notice(v)).toBeNull();
      v.redo();
      expect(notice(v)).toEqual(FRUIT);
      v.redo();
      expect(notice(v)).toEqual(FRUIT);
    }
  });

  test('a redo of a copied block gives it again, and a redo of a paste with none never does', async () => {
    const v = await open();
    v.select({ row: 1, col: 0 }, { row: 2, col: 1 });
    const copy = v.copy();
    if (!copy.ok) throw new Error(copy.refusal.code);
    v.select({ row: 3, col: 0 });
    expect(v.paste({ token: copy.content.token }).ok).toBe(true);
    expect(notice(v)).toEqual(FRUIT);
    paste(v, 8, 3, '7');
    v.undo();
    v.undo();
    v.redo();
    expect(notice(v)).toEqual(FRUIT);
    v.redo();
    expect(notice(v)).toBeNull();
  });

  test('a paste that changes nothing gives no notice to the redo of another command', async () => {
    const v = await open();
    v.enterValue('Plums', { row: 3, col: 0 });
    paste(v, 3, 0, 'Plums');
    expect(notice(v)).toEqual(FRUIT);
    v.undo();
    v.redo();
    expect(notice(v)).toBeNull();
  });

  test('a new edit after the undo drops it, whatever the depth of the steps', async () => {
    const v = await open();
    paste(v, 3, 0, 'Plums\t4');
    paste(v, 4, 0, 'Figs\t6');
    v.undo();
    v.undo();
    v.enterValue('Kiwis', { row: 3, col: 0 });
    v.enterValue('Limes', { row: 4, col: 0 });
    v.undo();
    v.undo();
    v.redo();
    expect(notice(v)).toBeNull();
    v.redo();
    expect(notice(v)).toBeNull();
  });

  test('a new workbook, and a paste that the history dropped, give none', async () => {
    const v = await open();
    paste(v, 3, 0, 'Plums\t4');
    v.undo();
    await v.load(buildXlsx(fruitWorkbook()));
    expect(v.redo().ok).toBe(false);
    expect(notice(v)).toBeNull();
    paste(v, 3, 0, 'Plums\t4');
    // The history keeps 200 steps: the last of these edits drops the paste.
    for (let i = 0; i < 200; i += 1) v.enterValue(String(i), { row: 8, col: 3 });
    while (v.undo().ok) expect(notice(v)).toBeNull();
    v.select({ row: 3, col: 0 });
    expect(v.snapshot().activeCell?.content).toBe('Plums');
    v.redo();
    expect(notice(v)).toBeNull();
  });

  test('a later refusal keeps the notice, in its short form', async () => {
    const v = await open();
    paste(v, 3, 0, 'Plums\t4');
    const header = v.enterValue('Name', { row: 0, col: 0 });
    expect(header.ok).toBe(false);
    expect(strip(v).refusal).not.toBeNull();
    expect(strip(v).notices[0]).toMatchObject({ id: 'pasteBelowTable', on: true, short: true });
  });
});

describe('a paste that hidden rows or columns part', () => {
  const HIDDEN = 'hidden="1"';
  const PLUMS = [c('A4', 'Plums'), c('B4', 4)];
  /** `Fruit` with `more` rows below it, and `cols` for its `x:cols`. */
  const withRows = (more: string, cols?: string): FixtureWorkbook => {
    const wb = fruitWorkbook();
    const [sheet, ...others] = wb.sheets;
    const first = { ...sheet!, rows: sheet!.rows + more, ...(cols ? { cols } : {}) };
    return { ...wb, sheets: [first, ...others] };
  };
  const hiddenCol = (n: number) => `<cols><col min="${n}" max="${n}" width="9" ${HIDDEN}/></cols>`;
  const texts = (v: XlsxEditorInstance, ...at: [number, number][]) => {
    const saved = readXlsx(v.save()!);
    if (!saved.ok) throw new Error('save');
    return at.map(([r, col]) => cellText(saved.pkg, 'S', r, col) ?? '');
  };

  test('the rows on each side of a hidden row give the notice, and a redo gives it again', async () => {
    const v = await open({}, withRows(row(5, [c('A5', 'kept')], HIDDEN)));
    expect(paste(v, 3, 0, 'Plums\t4\nFigs\t6').ok).toBe(true);
    expect(texts(v, [3, 0], [4, 0], [5, 0])).toEqual(['Plums', 'kept', 'Figs']);
    expect(notice(v)).toEqual(FRUIT);
    v.undo();
    expect(notice(v)).toBeNull();
    v.redo();
    expect(notice(v)).toEqual(FRUIT);
    expect(v.snapshot().selection?.range).toEqual({
      start: { row: 3, col: 0 },
      end: { row: 5, col: 1 },
    });
  });

  test.each([
    ['an empty hidden row', row(4, [], HIDDEN), ''],
    ['a hidden row with data', row(4, PLUMS, HIDDEN), 'Plums'],
    ['a row of height 0 with data', row(4, PLUMS, 'ht="0" customHeight="1"'), 'Plums'],
  ])('one paste from the table past %s gives the notice', async (_, hidden, kept) => {
    const v = await open({}, withRows(hidden));
    // The first line goes to the last row of the table, and the second one under the hidden row.
    paste(v, 2, 0, 'Limes\t1\nFigs\t6');
    expect(texts(v, [2, 0], [3, 0], [4, 0])).toEqual(['Limes', kept, 'Figs']);
    expect(notice(v)).toEqual(FRUIT);
    v.undo();
    expect(notice(v)).toBeNull();
    expect(texts(v, [2, 0], [3, 0], [4, 0])).toEqual(['Pears', kept, '']);
    v.redo();
    expect(notice(v)).toEqual(FRUIT);
    // The copied cells take the same rows.
    v.select({ row: 1, col: 0 }, { row: 2, col: 1 });
    const copy = v.copy();
    if (!copy.ok) throw new Error(copy.refusal.code);
    v.select({ row: 2, col: 0 });
    expect(v.paste({ token: copy.content.token }).ok).toBe(true);
    expect(texts(v, [2, 0], [3, 0], [4, 0])).toEqual(['Apples', kept, 'Limes']);
    expect(notice(v)).toEqual(FRUIT);
    // A later batch under them joins the table through the hidden row only when that row has data.
    paste(v, 5, 0, 'Kiwis\t2');
    expect(texts(v, [3, 0], [5, 0])).toEqual([kept, 'Kiwis']);
    expect(notice(v)).toEqual(kept ? FRUIT : null);
  });

  test.each([
    ['the first', 4],
    ['the last', 5],
  ])('a later batch gives the notice when %s earlier row is hidden', async (_, hidden) => {
    const at = (n: number, cells: string[]) => row(n, cells, n === hidden ? HIDDEN : undefined);
    const v = await open({}, withRows(at(4, PLUMS) + at(5, [c('A5', 'Kiwis'), c('B5', 2)])));
    for (const token of [false, true]) {
      if (token) {
        v.select({ row: 1, col: 0 }, { row: 1, col: 1 });
        const copy = v.copy();
        if (!copy.ok) throw new Error(copy.refusal.code);
        v.select({ row: 5, col: 0 });
        expect(v.paste({ token: copy.content.token }).ok).toBe(true);
      } else paste(v, 5, 0, 'Figs\t6');
      const pasted = token ? 'Apples' : 'Figs';
      expect(texts(v, [3, 0], [4, 0], [5, 0])).toEqual(['Plums', 'Kiwis', pasted]);
      expect(notice(v)).toEqual(FRUIT);
      v.undo();
      expect(notice(v)).toBeNull();
      v.redo();
      expect(notice(v)).toEqual(FRUIT);
      v.undo();
    }
  });

  test('an empty row still sets a later batch apart, shown or hidden', async () => {
    for (const attrs of [undefined, HIDDEN]) {
      const v = await open({}, withRows(row(4, [], attrs)));
      paste(v, 4, 0, 'Figs\t6');
      expect(texts(v, [3, 0], [4, 0])).toEqual(['', 'Figs']);
      expect(notice(v)).toBeNull();
    }
    // A shown empty cell of the paste also ends its column, on either side of a hidden row.
    const v = await open({}, withRows(row(5, [c('A5', 'Plums'), c('B5', 4)], HIDDEN)));
    paste(v, 3, 0, '\t\nFigs\t6');
    expect(texts(v, [3, 0], [4, 0], [5, 0])).toEqual(['', 'Plums', 'Figs']);
    expect(notice(v)).toBeNull();
  });

  test('a hidden last row of the table does not part the table from the data under it', async () => {
    const wb = withRows('');
    const [sheet, ...others] = wb.sheets;
    const rows = sheet!.rows.replace('<row r="3"', `<row r="3" ${HIDDEN}`);
    expect(rows).not.toBe(sheet!.rows);
    for (const cut of [false, true]) {
      const v = await open({}, { ...wb, sheets: [{ ...sheet!, rows }, ...others] });
      if (cut) {
        v.select({ row: 0, col: 2 }, { row: 1, col: 2 });
        const r = v.cut();
        if (!r.ok) throw new Error(r.refusal.code);
        v.select({ row: 1, col: 0 });
        expect(v.paste({ token: r.content.token }).ok).toBe(true);
      } else paste(v, 1, 0, 'Limes\nFigs');
      expect(texts(v, [2, 0], [3, 0])).toEqual(['Pears', cut ? 'x' : 'Figs']);
      expect(notice(v)).toEqual(FRUIT);
    }
  });

  test('a hidden column takes no pasted cell, so only the shown columns count', async () => {
    const v = await open({}, withRows(row(4, [c('B4', 9)]), hiddenCol(2)));
    // The second cell goes to column C, beside the table, and the hidden B4 keeps its value.
    paste(v, 3, 0, '\tnote');
    expect(texts(v, [3, 1], [3, 2])).toEqual(['9', 'note']);
    expect(notice(v)).toBeNull();
    paste(v, 3, 0, 'Plums\tnote');
    expect(notice(v)).toEqual(FRUIT);
    // An active cell in a hidden column gives its place to the first shown cell.
    const first = await open({}, withRows('', hiddenCol(1)));
    first.select({ row: 3, col: 0 }, { row: 3, col: 1 });
    expect(first.paste({ text: '4' }).ok).toBe(true);
    expect(texts(first, [3, 1])).toEqual(['4']);
    expect(notice(first)).toEqual(FRUIT);
  });

  test('the text that the shown cells hold already gives the notice by the same rule', async () => {
    const figs = [c('A6', 'Figs'), c('B6', 6)];
    const v = await open({}, withRows(row(4, PLUMS) + row(5, [], HIDDEN) + row(6, figs)));
    expect(paste(v, 3, 0, 'Plums\t4\nFigs\t6').ok).toBe(true);
    expect(v.snapshot().canUndo).toBe(false);
    expect(notice(v)).toEqual(FRUIT);
    // Under the hidden empty row alone, the same text gives none.
    expect(paste(v, 5, 0, 'Figs\t6').ok).toBe(true);
    expect(v.snapshot().canUndo).toBe(false);
    expect(notice(v)).toBeNull();
  });

  test('a paste that shows no cell is refused, and the notice before it stays', async () => {
    const v = await open({}, withRows(row(5, [], HIDDEN)));
    paste(v, 3, 0, 'Plums\t4');
    const r = paste(v, 4, 0, 'Figs\t6');
    expect(r.ok ? null : r.refusal.code).toBe('hidden-cells');
    expect(notice(v)).toEqual(FRUIT);
  });
});

test('the name of the file shows without control and direction characters', async () => {
  const v = await open({
    table: fruitXml().replace('displayName="Fruit"', 'displayName="Fr&#x202E;uit"'),
  });
  paste(v, 3, 0, 'Plums\t4');
  expect(strip(v).notices[0]!.text).toContain('the table Fruit (A1:B3)');
});

describe('tablesAbovePaste', () => {
  const table = (displayName: string, range: TableRange, overlaps = false) =>
    ({ displayName, range, overlaps }) as TableInfo;
  type Test = (row: number, col: number) => boolean;
  const names = (
    tables: TableInfo[],
    [row, col, rows, cols]: readonly [number, number, number, number],
    given: Test = () => true,
    holds: Test = () => true
  ) => namesAt(tables, lines(row, rows), lines(col, cols), given, holds);
  const lines = (first: number, count: number) =>
    Array.from({ length: count }, (_, i) => first + i);
  const namesAt = (
    tables: TableInfo[],
    rows: readonly number[],
    cols: readonly number[],
    given: Test = () => true,
    holds: Test = () => true
  ) => tablesAbovePaste(tables, { rows, cols }, given, holds).map((t) => t.displayName);
  const left = table('Left', [0, 0, 4, 1]);
  const right = table('Right', [0, 3, 6, 4]);

  test('tables side by side each count, and a table with no data below it does not', () => {
    expect(names([left, right], [5, 0, 3, 5])).toEqual(['Left', 'Right']);
    expect(names([left, right], [5, 0, 2, 5])).toEqual(['Left']);
    expect(names([left, right], [5, 0, 3, 5], (_, c) => c > 2)).toEqual(['Right']);
  });

  test('data in or below a second table does not count for the table above it', () => {
    const lower = table('Lower', [5, 0, 7, 1]);
    expect(names([left, lower], [5, 0, 3, 2])).toEqual([]);
    expect(names([left, lower], [5, 0, 4, 2])).toEqual(['Lower']);
    // Far below both, only the nearest table counts, in either order.
    expect(names([left, lower], [20, 0, 1, 2])).toEqual(['Lower']);
    expect(names([lower, left], [20, 0, 1, 2])).toEqual(['Lower']);
  });

  test('a paste at the first row, and tables that share cells, give no table', () => {
    expect(names([left], [0, 0, 5, 2])).toEqual([]);
    expect(names([left], [0, 0, 6, 2])).toEqual(['Left']);
    expect(names([table('Left', [0, 0, 4, 1], true)], [5, 0, 1, 2])).toEqual([]);
  });

  test('an empty cell between the table and the data ends its column', () => {
    const gapAt =
      (gap: number): Test =>
      (row) =>
        row !== gap;
    expect(names([left], [8, 0, 1, 2], undefined, gapAt(6))).toEqual([]);
    expect(names([left], [8, 0, 1, 2], undefined, gapAt(4))).toEqual(['Left']);
    // Inside the pasted block too, but another column can join.
    expect(names([left], [5, 0, 2, 2], undefined, gapAt(5))).toEqual([]);
    expect(names([left], [5, 0, 2, 2], undefined, (r, c) => r !== 5 || c === 1)).toEqual(['Left']);
  });

  test('rows that a paste left out never part its rows, and join a table in them by data', () => {
    const shown: Test = (row) => row !== 6 && row !== 7;
    const below = [5, 8];
    const second: Test = (r) => r === 1;
    expect(namesAt([left], below, [0, 1], undefined, shown)).toEqual(['Left']);
    expect(namesAt([left], below, [0, 1], second, shown)).toEqual(['Left']);
    // From a row of the table, past its last row and the empty rows under it.
    expect(namesAt([left], [3, 8], [0, 1], second, shown)).toEqual(['Left']);
    // An empty pasted cell before the hidden rows ends the column.
    expect(namesAt([left], below, [0, 1], second, (row) => row === 8)).toEqual([]);
    // A table in the hidden rows: the data under it counts for that table, in either order.
    const lower = table('Lower', [6, 0, 7, 1]);
    expect(namesAt([left, lower], below, [0, 1], second, shown)).toEqual(['Lower']);
    expect(namesAt([lower, left], below, [0, 1], second, shown)).toEqual(['Lower']);
    // One that ends before the last hidden row does not join.
    expect(namesAt([table('High', [6, 0, 6, 1])], below, [0, 1], second, shown)).toEqual([]);
    // The table is only in the columns that the paste left out.
    expect(namesAt([table('Mid', [0, 1, 4, 2])], [5, 6], [0, 3])).toEqual([]);
    // No cell that the paste left out is read, however many hidden rows part the block.
    let reads = 0;
    const odd = Array.from({ length: 2000 }, (_, i) => 5 + 2 * i);
    const read: Test = (row) => (reads += 1) > 0 && row % 2 === 1;
    expect(namesAt([left], odd, [0, 1], () => false, read)).toEqual([]);
    expect(reads).toBe(2 * odd.length);
  });

  test('the reads are bounded: no table near, a found table, and a long column stop them', () => {
    let reads = 0;
    const count: Test = () => (reads += 1) > 0;
    const read = (...args: [TableInfo[], readonly [number, number, number, number]]) => {
      reads = 0;
      return [names(args[0], args[1], undefined, count), reads];
    };
    expect(read([left], [0, 0, 5, 2])).toEqual([[], 0]);
    expect(read([right], [5, 0, 100, 2])).toEqual([[], 0]);
    // One joined pasted cell is enough for a table.
    expect(read([left], [5, 0, 100, 50])).toEqual([['Left'], 1]);
    const last = left.range[2];
    expect(read([left], [last + 1 + MAX_JOIN_READS, 0, 1, 2])).toEqual([
      ['Left'],
      MAX_JOIN_READS + 1,
    ]);
    expect(read([left], [last + 2 + MAX_JOIN_READS, 0, 1, 2])).toEqual([[], 0]);
    // The limit is for the whole paste, not for each column.
    const wide = table('Wide', [0, 0, 4, 99]);
    reads = 0;
    names([wide], [last + 1 + MAX_JOIN_READS / 2, 0, 1, 100], () => false, count);
    expect(reads).toBeLessThanOrEqual(MAX_JOIN_READS + 100);
  });
});
