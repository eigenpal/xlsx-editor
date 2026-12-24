// The guide in the notice for rows below a worksheet filter (`x:autoFilter`, `CT_AutoFilter`,
// ECMA-376 Part 1, 18.3.1.2): it names only a row command that the sheet takes, above a record
// that the grid shows.

import { afterEach, describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { opened, receipt, ManualScheduler } from '../connection/__tests__/harness.ts';
import { connectEditor, type ClientMessage } from '../index.ts';
import { guideRowsBelow } from '../filter-row-guide.ts';
import { sheetIndex, workbookIndex, xmlPartOf } from '../../store/index.ts';
import { workProbeTestRecorder } from '../../store/work-probe.ts';
import {
  closeEditors,
  mount,
  packageOf,
  reopen,
  said,
  saved,
  strip,
  type Editor,
} from './filter-row-editor.ts';

afterEach(closeEditors);

interface Sheet {
  readonly hidden?: readonly number[];
  readonly beforeMerges?: string;
  readonly afterMerges?: string;
  readonly formatPr?: string;
  /** The last record. */
  readonly last?: number;
  /** The text of the formula in C7, a total below the list. */
  readonly total?: string;
}
/** `Bank` with the filter A1:D{last}, and unlocked cells (`x:protection`, 18.8.33) below it. */
const bank = ({ hidden = [], last = 5, total, beforeMerges, ...sheet }: Sheet) =>
  buildXlsx({
    styles: {
      cellXfs: [
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection locked="0"/></xf>',
      ],
    },
    sheets: [
      {
        name: 'Bank',
        rows:
          row(1, [c('A1', 'Date'), c('B1', 'Payment'), c('C1', 'Amount'), c('D1', 'Balance')]) +
          Array.from({ length: last - 1 }, (_, k) => k + 2)
            .map((r) =>
              row(
                r,
                [c(`C${r}`, r * 10), c(`D${r}`, 0, { f: `SUM(C$1:C${r})` })],
                hidden.includes(r) ? 'hidden="1"' : ''
              )
            )
            .join('') +
          [1, 2, 3, 4]
            .map((k) =>
              row(last + k, [
                c(`C${last + k}`, undefined, { s: 1, ...(k === 2 && total && { f: total }) }),
              ])
            )
            .join(''),
        beforeMerges: beforeMerges ?? `<autoFilter ref="A1:D${last}"/>`,
        ...sheet,
      },
    ],
  });

const FILTER = '<autoFilter ref="A1:D5"/>';
const CF =
  '<conditionalFormatting sqref="C2:C5"><cfRule type="cellIs" priority="1" operator="greaterThan"><formula>50</formula></cfRule></conditionalFormatting>';
const DV =
  '<dataValidations count="1"><dataValidation type="whole" sqref="C2:C5"><formula1>0</formula1><formula2>999</formula2></dataValidation></dataValidations>';
const SORT = '<sortState ref="A2:D5"><sortCondition ref="C2:C5"/></sortState>';

const OUTSIDE =
  'Row 6 is outside the filter A1:D5. Totals and links that end at row 5 leave it out. If the record is already in the list, clear it in row 6.';
const INSERT = `${OUTSIDE} If not, insert a row above row 5, enter the record and any balance there, then clear it in row 6.`;
const HIDDEN = `${OUTSIDE} If not, insert a row above the last record that the grid shows, because row 5 is hidden. Enter the record and any balance there, then clear it in row 6. If the grid shows no record, keep it in row 6, and change each total or link that needs it to include row 6.`;
const KEEP = `${OUTSIDE} If not, keep it in row 6, and change each total or link that needs it to include row 6.`;
const because = (subject: string) =>
  `The editor cannot insert a row in the list, because of ${subject} on sheet Bank.`;
const NONE_SHOWN =
  'If the grid shows no record, note that formula, clear it, insert the row here, then enter it again with the new row.';
const PROTECTED =
  'This sheet is protected, so the list takes no new row, and locked cells cannot change.';

/** `x:mergeCells` (18.3.1.55). */
const merges = (...refs: readonly string[]) =>
  `<mergeCells count="${refs.length}">${refs.map((ref) => `<mergeCell ref="${ref}"/>`).join('')}</mergeCells>`;
const MERGED = (above: number) =>
  `${OUTSIDE} If not, select the header of row ${above} and insert a row there, because merged cells stop a new row closer to the end. Enter the record and any balance there, then clear it in row 6.`;
/** The host of a notice in an editor that takes row commands. */
const LOCAL = { viewing: false, connected: false };

const SORTED =
  'The sheet has a saved sort range that the editor cannot move, so the list takes no new row.';

const below = (e: Editor) => said(e.v, 'rowsBelowFilter');
const pay = (e: Editor, r = 6, text = '500') => e.enter(0, r, 2, text);
const inserts = (e: Editor, r: number) => {
  e.go(0, r, 0);
  return e.v.insertRows().ok;
};

/** An insert above the whole row `r`, as after a press on its header. */
const insertsRow = (e: Editor, r: number) => {
  e.v.setActiveSheet(0);
  expect(e.v.selectReference(`${r}:${r}`).ok).toBe(true);
  expect(e.v.snapshot().selectionRef).toBe(`A${r}:XFD${r}`);
  return e.v.insertRows().ok;
};

describe('a sheet that takes no new record', () => {
  const sheets: Readonly<Record<string, readonly [Sheet, string]>> = {
    // `x:conditionalFormatting` (18.3.1.18), `x:dataValidations` (18.3.1.33), `x:sortState`
    // (18.3.1.92) and `x:sheetProtection` (18.3.1.85).
    'conditional formatting': [{ afterMerges: CF }, because('conditional formatting')],
    'data validation': [{ afterMerges: DV }, because('data validation')],
    'a sort state': [{ beforeMerges: FILTER + SORT }, SORTED],
    // `x:autoFilter/x:sortState`: the store moves no such filter, but its range is certain.
    'a sort state in the filter': [
      { beforeMerges: `<autoFilter ref="A1:D5">${SORT}</autoFilter>` },
      SORTED,
    ],
    protection: [{ beforeMerges: `<sheetProtection sheet="1"/>${FILTER}` }, PROTECTED],
    'protection that allows rows': [
      { beforeMerges: `<sheetProtection sheet="1" insertRows="0"/>${FILTER}` },
      PROTECTED,
    ],
    // `x:sheetFormatPr/@zeroHeight` (18.3.1.81).
    'hidden default rows': [
      { formatPr: 'defaultRowHeight="15" zeroHeight="1"' },
      'The sheet hides its unused rows, so the list takes no new row.',
    ],
  };
  for (const [name, [sheet, why]] of Object.entries(sheets))
    test(`says why with ${name}, and names no row command`, async () => {
      const e = await mount(bank(sheet));
      pay(e);
      expect(below(e)).toBe(`${KEEP} ${why}`);
      // The guide is right: each record row refuses the insert, and the entry can be cleared.
      for (const r of [2, 3, 4, 5]) expect([r, inserts(e, r)]).toEqual([r, false]);
      const shown = e.v.snapshot().rowsBelowFilter;
      expect(shown?.refusal).toBeDefined();
      e.go(0, 6, 2);
      expect(e.v.snapshot().rowsBelowFilter).toBe(shown);
      expect(e.v.clearValues().ok).toBe(true);
      expect(below(e)).toBeNull();
    });

  test('has the text for several rows, with a formula that can be a total', async () => {
    const e = await mount(bank({ afterMerges: CF }));
    pay(e);
    pay(e, 7, '25');
    pay(e, 8, '=SUM(C6:C7)*0.1');
    expect(below(e)).toBe(
      `Rows 6 to 8 are outside the filter A1:D5. Totals and links that end at row 5 leave them out. If a record is already in the list, clear it in rows 6 to 8. If not, keep it there, and change each total or link that needs it to include its row. ${because('conditional formatting')} Row 8 can be a total of other rows. If it is, do not count it again.`
    );
    pay(e, 9, '=C6*C7');
    pay(e, 9, '=C8');
    expect(below(e)).toEndWith(
      'Rows 8, 9 can be totals of other rows. If they are, do not count them again.'
    );
  });

  test('says so in a connected editor, which sends no row command', async () => {
    const first = await mount(bank({}));
    pay(first);
    expect(below(first)).toBe(INSERT);
    const e = await reopen(first.v);
    const sent: ClientMessage[] = [];
    const r = connectEditor(e.v, {
      transport: { send: (m) => void sent.push(m) },
      scheduler: new ManualScheduler(),
    });
    if (!r.ok) throw new Error(r.code);
    r.connection.receive(opened(1));
    pay(e, 7, '25');
    const last = sent.filter((m) => m.kind === 'command').at(-1);
    if (last?.kind !== 'command') throw new Error('no command');
    r.connection.receive(receipt(last.requestId, last.baseRevision));
    expect(below(e)).toEndWith(
      'keep it there, and change each total or link that needs it to include its row. This session accepts cell values, formulas, clears, undo and redo. It cannot change formatting or workbook structure.'
    );
    expect(inserts(e, 5)).toBe(false);
  });
});

describe('a list whose last record is hidden', () => {
  // `x:row/@hidden` (`CT_Row`, 18.3.1.73) does not say whether the filter hid the row.
  test('asks for a record that the grid shows, and that insert goes in the list', async () => {
    const e = await mount(bank({ hidden: [5] }));
    pay(e);
    expect(below(e)).toBe(HIDDEN);
    expect(e.v.snapshot().rowsBelowFilter).toEqual({
      first: 6,
      last: 6,
      range: 'A1:D5',
      lastHidden: true,
    });
    pay(e, 7, '25');
    expect(below(e)).toBe(
      'Rows 6 to 7 are outside the filter A1:D5. Totals and links that end at row 5 leave them out. If a record is already in the list, clear it in rows 6 to 7. If not, insert a row above the last record that the grid shows, because row 5 is hidden. Enter the record and any balance there, then clear it in rows 6 to 7. If the grid shows no record, keep it there, and change each total or link that needs it to include its row.'
    );
    expect(inserts(e, 4)).toBe(true);
    // The hidden record moved down with the list.
    expect(e.v.snapshot().rowsBelowFilter).toEqual({
      first: 7,
      last: 8,
      range: 'A1:D6',
      lastHidden: true,
    });
  });

  test('keeps the row number when only another record is hidden', async () => {
    const e = await mount(bank({ hidden: [3, 4] }));
    pay(e);
    expect(below(e)).toBe(INSERT);
    expect(inserts(e, 5)).toBe(true);
  });

  test('gives the reason of the sheet first', async () => {
    const e = await mount(bank({ hidden: [5], afterMerges: CF }));
    pay(e);
    expect(below(e)).toBe(`${KEEP} ${because('conditional formatting')}`);
  });

  test('gives the same place when a row below the list is refused', async () => {
    const e = await mount(bank({ hidden: [5] }));
    e.enter(0, 6, 2, '=SUM(C2:C5)');
    expect(inserts(e, 6)).toBe(false);
    expect(strip(e.v).refusal).toEndWith(
      `To add a record, insert a row above the last record that the grid shows. ${NONE_SHOWN}`
    );
  });

  // `x:row/@hidden` on each record: no header of a record shows, so the list has no row to select.
  const none: Sheet = { hidden: [2, 3, 4, 5], total: 'SUM(C2:C5)' };
  test('gives a step that works when the filter hides every record', async () => {
    const e = await mount(bank(none));
    expect(inserts(e, 7)).toBe(true);
    expect(e.v.undo().ok).toBe(true);
    expect(inserts(e, 6)).toBe(false);
    const { refusal } = strip(e.v);
    expect(refusal).toBe(
      `No row was inserted: the filter ends above it, and the formula in Bank!C7 would leave it out. To add a record, insert a row above the last record that the grid shows. ${NONE_SHOWN}`
    );
    const again = await reopen(e.v);
    expect(inserts(again, 6)).toBe(false);
    expect(strip(again.v).refusal).toBe(refusal);

    // The step of the message: clear the formula, insert the row, then enter it with the new row.
    e.clear(0, 7, 2);
    expect(inserts(e, 6)).toBe(true);
    expect(below(e)).toBe(HIDDEN);
    pay(e);
    e.enter(0, 8, 2, '=SUM(C2:C6)');
    expect(saved(e.v, 'Bank', 'C8')).toBe(140 + 500);
    expect(below(e)).toBe(HIDDEN);
    for (let k = 0; k < 4; k += 1) expect(e.v.undo().ok).toBe(true);
    expect(saved(e.v, 'Bank', 'C7')).toBe(140);
    expect(inserts(e, 6)).toBe(false);
    expect(strip(e.v).refusal).toBe(refusal);
    e.clear(0, 7, 2);
    expect(e.v.undo().ok).toBe(true);
    expect(e.v.redo().ok).toBe(true);
    expect(inserts(e, 6)).toBe(true);
  });
});

describe('a list with merged cells', () => {
  // `x:mergeCell/@ref` (`CT_MergeCell`, 18.3.1.54). The store refuses a row inside a merged range.
  const places: Readonly<Record<string, readonly [Sheet, number]>> = {
    'the last two records': [{ afterMerges: merges('A4:A5') }, 4],
    'the last record and a row below the list': [{ afterMerges: merges('B4:B6') }, 4],
    'records in steps': [{ afterMerges: merges('A3:A4', 'B4:B5', 'D2:D2') }, 3],
    'records above a hidden last one': [{ hidden: [5], afterMerges: merges('A3:A4') }, 3],
    'records below a hidden one': [{ hidden: [4], afterMerges: merges('A4:A5') }, 3],
  };
  for (const [name, [sheet, above]] of Object.entries(places))
    test(`names the nearest row that goes in: ${name}`, async () => {
      const e = await mount(bank(sheet));
      pay(e);
      expect(below(e)).toBe(MERGED(above));
      expect(e.v.snapshot().rowsBelowFilter?.insertAbove).toBe(above);
      for (const r of [5, 4]) if (r > above && !sheet.hidden) expect(insertsRow(e, r)).toBe(false);
      expect(insertsRow(e, above)).toBe(true);
      expect(e.v.snapshot().rowsBelowFilter?.range).toBe('A1:D6');
    });

  test('changes nothing for merged cells that let a row in above the last record', async () => {
    for (const ref of ['A5:B5', 'A5:A6', 'A3:A4', 'F4:F5']) {
      const e = await mount(bank({ afterMerges: merges(ref) }));
      pay(e);
      expect([ref, below(e)]).toEqual([ref, INSERT]);
      expect([ref, insertsRow(e, 5)]).toEqual([ref, true]);
    }
  });

  test('keeps the text for a hidden last record when the merged cells do not reach the end', async () => {
    const e = await mount(bank({ hidden: [5], afterMerges: merges('A2:A3') }));
    pay(e);
    expect(below(e)).toBe(HIDDEN);
    expect(inserts(e, 4)).toBe(true);
  });

  test('names no row when the merged cells join each record to the header', async () => {
    const e = await mount(bank({ afterMerges: merges('A1:A5') }));
    pay(e);
    expect(below(e)).toBe(
      `${KEEP} The editor cannot insert a row in the list, because of the merged range Bank!A1:A5.`
    );
    for (const r of [2, 3, 4, 5]) expect([r, insertsRow(e, r)]).toEqual([r, false]);
  });

  test('follows a merge and an unmerge', async () => {
    const e = await mount(bank({}));
    pay(e);
    e.go(0, 1, 0);
    expect(e.v.selectReference('A4:A5').ok).toBe(true);
    expect(e.v.mergeCells().ok).toBe(true);
    expect(below(e)).toBe(MERGED(4));
    expect(e.v.undo().ok).toBe(true);
    expect(below(e)).toBe(INSERT);
  });
});

describe('view mode', () => {
  test('gives the rows and no step, and the step comes back with the edit mode', async () => {
    const e = await mount(bank({}));
    pay(e);
    e.v.setMode('view');
    expect(below(e)).toBe(
      'Row 6 is outside the filter A1:D5. Totals and links that end at row 5 leave it out.'
    );
    const shown = e.v.snapshot().rowsBelowFilter;
    expect(shown?.refusal).toEqual({ code: 'view-mode' });
    e.go(0, 9, 2);
    expect(e.v.snapshot().rowsBelowFilter).toBe(shown);
    e.v.setMode('edit');
    expect(below(e)).toBe(INSERT);
  });

  test('has the text for several rows, and no reason of the sheet', async () => {
    const e = await mount(bank({ afterMerges: CF, hidden: [5] }));
    pay(e);
    pay(e, 7, '25');
    pay(e, 8, '=SUM(C6:C7)*0.1');
    e.v.setMode('view');
    expect(below(e)).toBe(
      'Rows 6 to 8 are outside the filter A1:D5. Totals and links that end at row 5 leave them out. Row 8 can be a total of other rows.'
    );
  });
});

describe('a refused row below the list', () => {
  const TOTAL = 'SUM(C2:C5)';
  const REFUSED =
    'No row was inserted: the filter ends above it, and the formula in Bank!C7 would leave it out.';
  const KEEP_BELOW =
    'To keep the record below the list, note that formula, clear it, insert the row, then enter it again with the new row.';
  const asks: Readonly<Record<string, readonly [Sheet, string]>> = {
    'no obstacle': [{}, 'To add a record, insert a row above the last record that the grid shows.'],
    'merged cells': [
      { afterMerges: merges('A4:A5') },
      'To add a record, select the header of row 4 and insert a row there, because merged cells stop a new row closer to the end.',
    ],
    'merged cells at each record': [
      { afterMerges: merges('A1:A5') },
      `The editor cannot insert a row in the list, because of the merged range Bank!A1:A5. ${KEEP_BELOW}`,
    ],
    // `x:sheetProtection/@insertRows` (18.3.1.85) allows the row below the list, and no record.
    'protection that allows rows': [
      { beforeMerges: `<sheetProtection sheet="1" insertRows="0"/>${FILTER}` },
      `${PROTECTED} ${KEEP_BELOW}`,
    ],
    // The file would hide a new row below the list too.
    'hidden default rows': [
      { formatPr: 'defaultRowHeight="15" zeroHeight="1"' },
      'The sheet hides its unused rows, so the list takes no new row. Show those rows in another application, then try again.',
    ],
  };
  for (const [name, [sheet, ask]] of Object.entries(asks))
    test(`gives a step that the sheet takes: ${name}`, async () => {
      const e = await mount(bank({ ...sheet, total: TOTAL }));
      expect(inserts(e, 6)).toBe(false);
      expect(e.v.snapshot().refusal?.belowFilter).toBe(true);
      expect(strip(e.v).refusal).toBe(`${REFUSED} ${ask}`);
      expect(e.v.snapshot().canUndo).toBe(false);
      if (!ask.endsWith(KEEP_BELOW)) return;
      // The user can do this step.
      e.clear(0, 7, 2);
      expect(inserts(e, 6)).toBe(true);
      e.enter(0, 8, 2, '=SUM(C2:C6)');
    });
});

describe('the work of the guide', () => {
  test('finds the place once for each revision of the sheet', () => {
    const last = 400;
    const pairs = Array.from({ length: 100 }, (_, k) => `A${2 * k + 2}:A${2 * k + 3}`);
    const pkg = packageOf(
      bank({ last, hidden: [399], afterMerges: merges(...pairs, 'A399:A400') })
    );
    const sheet = workbookIndex(pkg)!.sheets[0]!;
    const notice = { first: last + 1, last: last + 1, range: `A1:D${last}` };
    let reads = 0;
    for (const { attrs, el } of [...sheetIndex(xmlPartOf(pkg, sheet.partName)!).rows.values()].map(
      (el) => ({ el, attrs: el.attrs })
    ))
      Object.defineProperty(el, 'attrs', { get: () => ((reads += 1), attrs) });
    const shown = guideRowsBelow(notice, pkg, sheet, LOCAL);
    expect(shown).toEqual({ ...notice, insertAbove: 398 });
    expect(reads).toBeLessThan(20);
    reads = 0;
    for (let k = 0; k < 50; k += 1) expect(guideRowsBelow(notice, pkg, sheet, LOCAL)).toBe(shown);
    expect(reads).toBe(0);
  });

  test('reads no sheet in view mode', () => {
    const pkg = packageOf(bank({ afterMerges: CF }));
    const probe = workProbeTestRecorder();
    probe.reset();
    const notice = { first: 6, last: 6, range: 'A1:D5' };
    guideRowsBelow(notice, pkg, workbookIndex(pkg)!.sheets[0], { viewing: true, connected: false });
    expect(probe.snapshot().structureChecks).toBe(0);
  });

  test('shares the structure check of the toolbar', async () => {
    const e = await mount(bank({ afterMerges: CF }));
    const probe = workProbeTestRecorder();
    /** The structure checks of one command. */
    const checks = (go: () => void) => {
      probe.reset();
      go();
      return probe.snapshot().structureChecks;
    };
    e.go(0, 6, 2);
    // A check for the new revision, with the notice and without one.
    expect(checks(() => e.v.enterValue('500'))).toBe(1);
    expect(below(e)).toStartWith(KEEP);
    expect(checks(() => e.go(0, 9, 5))).toBe(0);
    e.v.dismissRowNotice('rowsBelowFilter');
    expect(checks(() => e.v.enterValue('x'))).toBe(1);
    expect(below(e)).toBeNull();
  });

  test('reads one record, whatever the number of hidden ones', () => {
    for (const last of [5, 400]) {
      const hidden = Array.from({ length: last - 2 }, (_, k) => k + 3);
      const pkg = packageOf(bank({ last, hidden }));
      const sheet = workbookIndex(pkg)!.sheets[0]!;
      const notice = { first: last + 1, last: last + 1, range: `A1:D${last}` };
      const reads = new Set<number>();
      for (const [r, el] of sheetIndex(xmlPartOf(pkg, sheet.partName)!).rows) {
        const { attrs } = el;
        Object.defineProperty(el, 'attrs', { get: () => (reads.add(r + 1), attrs) });
      }
      const shown = guideRowsBelow(notice, pkg, sheet, LOCAL);
      expect(shown).toEqual({ ...notice, lastHidden: true });
      expect([...reads]).toEqual([last]);
      expect(guideRowsBelow(notice, pkg, sheet, LOCAL)).toBe(shown);
    }
  });
});
