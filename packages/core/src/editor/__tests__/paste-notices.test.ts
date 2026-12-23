// One paste that leaves data below a table and also leaves text in a field of numbers gives two
// notices: of the table (`paste-below-table.ts`; `x:table/@ref`, `CT_Table`, ECMA-376 Part 1,
// 18.5.1.2) and of the text (`text-entries.ts`; `x:c/@t`, `ST_CellType`, 18.18.11). Both follow
// one store step, in a local and in a connected editor. The workbook is the synthetic table
// fixture: `Fruit` at `A1:B3` on the sheet `S`, with numbers in column B.

import { afterEach, describe, expect, spyOn, test } from 'bun:test';
import { buildXlsx } from '../../../../../scripts/fixtures/builder.ts';
import {
  itemsTableXml,
  tablePreviewWorkbook,
} from '../../../../../scripts/fixtures/table-cases.ts';
import { cellText, fruitWorkbook } from '../../store/__tests__/table-edit-helpers.ts';
import { readXlsx, WorkbookDocumentStore } from '../../store/index.ts';
import { GEN, ManualScheduler, opened, receipt } from '../connection/__tests__/harness.ts';
import { statusSlice, statusView } from '../chrome-status.ts';
import type { ClientMessage } from '../connection/types.ts';
import { englishText } from '../english.ts';
import { connectEditor, type XlsxEditorInstance } from '../index.ts';
import { mountConnected } from './connected-mount.ts';

const viewers: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const v of viewers.splice(0)) v.destroy();
});

/** The text of `B4` is in a column of numbers, and both rows join the table. */
const MIXED = 'Plums\t1,2\nFigs\t6';
const A4 = { row: 3, col: 0 };
const B4 = { row: 3, col: 1 };
const BOTH = ['Fruit', 'B4'];
const NONE = [null, null];

const mount = async () => (await mountConnected(viewers, buildXlsx(fruitWorkbook()))).viewer;

/** The table and the cell that the two notices name. */
const named = (v: XlsxEditorInstance) => {
  const { pasteBelowTable, textEntry } = v.snapshot();
  return [pasteBelowTable?.table ?? null, textEntry?.ref ?? null];
};

function paste(v: XlsxEditorInstance, text = MIXED) {
  v.select(A4);
  expect(v.paste({ text })).toEqual({ ok: true });
}

const content = (v: XlsxEditorInstance, at: { row: number; col: number }) => {
  v.select(at);
  return v.snapshot().activeCell?.content;
};

/** The notices that show, in order, each with whether it is short. */
function drawn(v: XlsxEditorInstance) {
  const view = statusView(statusSlice(v.snapshot()), false, englishText);
  if (view.kind !== 'strip') throw new Error(view.kind);
  return view.notices.filter((n) => n.on).map((n) => [n.id, n.short]);
}

describe('a local paste with both notices', () => {
  test('gives both, and each step runs once and keeps both', async () => {
    const v = await mount();
    const spies = (['transact', 'undo', 'redo'] as const).map((name) =>
      spyOn(WorkbookDocumentStore.prototype, name)
    );
    const calls = () => spies.map((s) => s.mock.calls.length);
    try {
      paste(v);
      expect(named(v)).toEqual(BOTH);
      expect(calls()).toEqual([1, 0, 0]);
      v.undo();
      expect(named(v)).toEqual(NONE);
      expect(content(v, B4)).toBe('');
      expect(calls()).toEqual([1, 1, 0]);
      v.redo();
      expect(named(v)).toEqual(BOTH);
      expect(content(v, B4)).toBe('1,2');
      expect(calls()).toEqual([1, 1, 1]);
    } finally {
      for (const s of spies) s.mockRestore();
    }
  });

  test('shows the table in full first, then the text in full after the next change', async () => {
    const v = await mount();
    paste(v);
    expect(drawn(v)).toEqual([
      ['pasteBelowTable', false],
      ['textEntry', true],
      ['stale', true],
    ]);
    v.enterValue('note', { row: 8, col: 4 });
    expect(drawn(v)).toEqual([
      ['textEntry', false],
      ['stale', true],
    ]);
  });

  test('the short text beside the table tells the problem and the count of the others', async () => {
    const v = await mount();
    const brief = () => {
      const view = statusView(statusSlice(v.snapshot()), false, englishText);
      if (view.kind !== 'strip') throw new Error(view.kind);
      const n = view.notices.find((x) => x.id === 'textEntry')!;
      expect(n.short).toBe(true);
      expect(n.text).toContain('so totals can leave it out.');
      return n.brief;
    };
    paste(v, 'Plums\t1,2\nFigs\t2,5\nPears\t3,5');
    expect(brief()).toBe('B4 holds text, not a number. 2 other cells need a check.');
    v.undo();
    v.redo();
    expect(brief()).toBe('B4 holds text, not a number. 2 other cells need a check.');
    v.undo();
    paste(v, 'Plums\t2026-02-31');
    expect(brief()).toBe('B4 holds text, not a date.');
  });

  test('the Text format and a kept text leave no notice, and their undo is their own', async () => {
    const v = await mount();
    paste(v);
    v.select(B4);
    expect(v.applyFormat({ numberFormat: { code: '@' } })).toEqual({ ok: true });
    expect(named(v)).toEqual(NONE);
    v.undo();
    expect(named(v)).toEqual([null, 'B4']);
    v.undo();
    v.redo();
    expect(named(v)).toEqual(BOTH);
    // The kept text is no change of the workbook, so the notice of the table stays.
    expect(v.enterValue("'1,2", B4)).toEqual({ ok: true });
    expect(named(v)).toEqual(['Fruit', null]);
    v.undo();
    v.redo();
    expect(named(v)).toEqual(['Fruit', null]);
  });

  test('a correction ends both, its undo gives the text back, and a redo of the paste gives both', async () => {
    const v = await mount();
    paste(v);
    v.enterValue('1.2', B4);
    expect(named(v)).toEqual(NONE);
    v.undo();
    // Only a paste, or its redo, tells about the table.
    expect(named(v)).toEqual([null, 'B4']);
    v.undo();
    expect(named(v)).toEqual(NONE);
    v.redo();
    expect(named(v)).toEqual(BOTH);
    v.redo();
    expect(named(v)).toEqual(NONE);
    expect(content(v, B4)).toBe('1.2');
  });

  test('a refused write keeps both', async () => {
    const v = await mount();
    paste(v);
    // A table header takes no direct edit.
    expect(v.enterValue('Name', { row: 0, col: 0 }).ok).toBe(false);
    expect(named(v)).toEqual(BOTH);
    v.select({ row: 0, col: 0 });
    expect(v.paste({ text: 'Name\t1,2' }).ok).toBe(false);
    expect(named(v)).toEqual(BOTH);
    v.undo();
    expect(named(v)).toEqual(NONE);
    v.redo();
    expect(named(v)).toEqual(BOTH);
  });

  test('each notice still comes alone', async () => {
    const v = await mount();
    paste(v, 'Plums\t1.2');
    expect(named(v)).toEqual(['Fruit', null]);
    v.undo();
    v.enterValue('1,2', B4);
    expect(named(v)).toEqual([null, 'B4']);
  });

  test('an equal paste changes nothing and keeps both', async () => {
    const v = await mount();
    paste(v);
    paste(v);
    expect(named(v)).toEqual(BOTH);
    v.undo();
    expect(named(v)).toEqual(NONE);
    expect(v.snapshot().canUndo).toBe(false);
  });
});

/**
 * `Items` at `A1:D5` with no totals row, a filter that hides row 4 (`x:row/@hidden`, `CT_Row`,
 * 18.3.1.73), and the calculated column `Total` in D (`x:calculatedColumnFormula`,
 * `CT_TableFormula`, 18.5.1.1). Row 6 is below the table.
 */
const mountItems = async () => {
  const items = itemsTableXml().replace('ref="A1:D6" totalsRowCount="1"', 'ref="A1:D5"');
  return (await mountConnected(viewers, buildXlsx(tablePreviewWorkbook({ items })))).viewer;
};
/** Prices and totals for the shown rows 3, 5, and 6. Two prices stay text. */
const FILTERED = '1,2\t7\n3\t8\n2,5\t9';
const C3 = { row: 2, col: 2 };
const D4 = { row: 3, col: 3 };

/** The table, the replaced formulas, and the text that the three notices name. */
const three = (v: XlsxEditorInstance) => {
  const { pasteBelowTable: below, formulaReplacement: over, textEntry: text } = v.snapshot();
  return [
    below?.table ?? null,
    over && `${over.count} from ${over.ref}`,
    text && `${text.ref} and ${text.others}`,
  ];
};
const THREE = ['Items', '2 from D3', 'C3 and 1'];
const NO_NOTICE = [null, null, null];

/** Cells of the saved file: the hidden row 4 keeps its price and its formula. */
const saved = async (v: XlsxEditorInstance, ...at: [number, number][]) => {
  const read = readXlsx((await v.save())!);
  if (!read.ok) throw new Error('read');
  return at.map(([r, col]) => cellText(read.pkg, 'Items', r, col));
};

describe('a paste over a filtered table with a notice for each result', () => {
  test('gives the three notices, keeps the hidden row, and follows undo and redo', async () => {
    const v = await mountItems();
    const hidden = content(v, D4);
    const before = await saved(v, [3, 2], [3, 3]);
    v.select(C3);
    expect(v.paste({ text: FILTERED })).toEqual({ ok: true });
    expect(three(v)).toEqual(THREE);
    expect(content(v, D4)).toBe(hidden);
    expect(hidden).toStartWith('=');
    expect(await saved(v, [3, 2], [3, 3])).toEqual(before);
    expect(drawn(v)).toEqual([
      ['pasteBelowTable', false],
      ['formulaReplaced', true],
      ['textEntry', true],
      ['stale', true],
      ['filter', true],
    ]);
    v.undo();
    expect(three(v)).toEqual(NO_NOTICE);
    v.redo();
    expect(three(v)).toEqual(THREE);
    // The next change ends the results of the paste, and the text still needs a check.
    v.enterValue('note', { row: 8, col: 5 });
    expect(three(v)).toEqual([null, null, 'C3 and 1']);
    expect(drawn(v)[0]).toEqual(['textEntry', false]);
  });

  test('a clear of the shown cells keeps the text of a hidden row and its notice', async () => {
    const v = await mountItems();
    // The user enters text in the hidden cell C4 through the instance, then clears around it.
    v.enterValue('1,2', { row: 3, col: 2 });
    expect(three(v)).toEqual([null, null, 'C4 and 0']);
    v.select(C3, { row: 4, col: 2 });
    expect(v.clearValues()).toEqual({ ok: true });
    expect(three(v)).toEqual([null, null, 'C4 and 0']);
    expect([content(v, C3), content(v, { row: 3, col: 2 })]).toEqual(['', '1,2']);
  });

  test('a value with a comma over a formula names the formula first, then the text', async () => {
    const v = await mountItems();
    v.enterValue('1,2', C3);
    v.applyFormat({ numberFormat: { code: '0.00' } });
    v.select({ row: 2, col: 3 });
    v.applyFormat({ numberFormat: { code: '0.00' } });
    v.enterValue('3,4', { row: 2, col: 3 });
    expect(three(v)).toEqual([null, '1 from D3', 'D3 and 1']);
    expect(drawn(v).slice(0, 2)).toEqual([
      ['formulaReplaced', false],
      ['textEntry', true],
    ]);
  });
});

describe('a connected paste with both notices', () => {
  async function connect(open = mount) {
    const v = await open();
    const sent: ClientMessage[] = [];
    const r = connectEditor(v, {
      transport: { send: (m) => sent.push(m) },
      scheduler: new ManualScheduler(),
    });
    if (!r.ok) throw new Error(r.code);
    const { connection } = r;
    connection.receive(opened(1));
    const last = () => {
      const m = sent.filter((s) => s.kind === 'command').at(-1);
      if (m?.kind !== 'command') throw new Error('no command');
      return m;
    };
    const land = () => connection.receive(receipt(last().requestId, last().baseRevision));
    const refuse = () =>
      connection.receive({
        kind: 'refused',
        generation: GEN,
        requestId: last().requestId,
        code: 'store-refused',
        revision: last().baseRevision,
      });
    return { v, connection, land, refuse };
  }

  test('waits for the receipt, and a refused paste gives none', async () => {
    const { v, land, refuse } = await connect();
    paste(v);
    expect(named(v)).toEqual(NONE);
    refuse();
    expect(named(v)).toEqual(NONE);
    paste(v);
    const spy = spyOn(WorkbookDocumentStore.prototype, 'transact');
    try {
      land();
      expect(spy.mock.calls).toHaveLength(1);
    } finally {
      spy.mockRestore();
    }
    expect(named(v)).toEqual(BOTH);
    // A later write that the writer refuses leaves the paste and both notices.
    v.enterValue('1.2', B4);
    refuse();
    expect(content(v, B4)).toBe('1,2');
    expect(named(v)).toEqual(BOTH);
  });

  test('a filtered paste sends the shown cells, and its receipt gives the three notices', async () => {
    const { v, connection, land, refuse } = await connect(mountItems);
    const writes = () => {
      const command = connection.state().pending.at(-1)?.command;
      return command?.kind === 'edit' ? command.ops.map((o) => o.ref) : [];
    };
    // C5 holds 3 already, and row 4 is hidden.
    const fill = () => {
      v.select(C3);
      expect(v.paste({ text: FILTERED })).toEqual({ ok: true });
      expect(writes()).toEqual(['C3', 'D3', 'D5', 'C6', 'D6']);
    };
    fill();
    expect(three(v)).toEqual(NO_NOTICE);
    refuse();
    expect(three(v)).toEqual(NO_NOTICE);
    fill();
    land();
    expect(three(v)).toEqual(THREE);
    expect(v.snapshot().formulaReplacement?.canUndo).toBe(true);
    expect(content(v, D4)).toStartWith('=');
  });

  test('a late undo that does not run loses no shown cell of the right filtered paste', async () => {
    const { v, connection, land, refuse } = await connect(mountItems);
    const all = () => {
      while (connection.state().pending.length > 0) land();
    };
    v.enterValue('x', { row: 8, col: 5 });
    v.select(C3);
    expect(v.paste({ text: '91\n92' })).toEqual({ ok: true });
    expect(v.undo()).toEqual({ ok: true });
    v.select(C3);
    // C3 holds 1.5 and C5 holds 3 in the last confirmed workbook, and C4 is hidden.
    expect(v.paste({ text: '1.5\n3' })).toEqual({ ok: true });
    // The refusal of the first edit holds the undo, so both pastes run.
    refuse();
    all();
    expect(connection.state().unconfirmed.map((u) => u.command.kind)).toEqual(['edit', 'undo']);
    expect([2, 3, 4].map((r) => content(v, { row: r, col: 2 }))).toEqual(['1.5', '4', '3']);
  });

  test('two quick pastes give their notices in the order of the receipts', async () => {
    const { v, land } = await connect();
    paste(v);
    v.select({ row: 5, col: 0 });
    expect(v.paste({ text: 'Pears\t3,5' })).toEqual({ ok: true });
    expect(named(v)).toEqual(NONE);
    land();
    expect(named(v)).toEqual(BOTH);
    land();
    expect(named(v)).toEqual(['Fruit', 'B6']);
    expect(v.snapshot().textEntry?.others).toBe(1);
    v.undo();
    land();
    expect(named(v)).toEqual([null, 'B4']);
    v.redo();
    land();
    expect(named(v)).toEqual(['Fruit', 'B6']);
  });

  test('follows an undo and a redo with their receipts, also under an open cell edit', async () => {
    const { v, land } = await connect();
    paste(v);
    land();
    v.undo();
    expect(named(v)).toEqual(BOTH);
    land();
    expect(named(v)).toEqual(NONE);
    v.redo();
    expect(named(v)).toEqual(NONE);
    v.select({ row: 8, col: 4 });
    expect(v.beginEdit('open')).toEqual({ ok: true });
    land();
    expect(v.snapshot().editing).toBe(true);
    expect(named(v)).toEqual(BOTH);
  });

  test('gives the text back with an undo of its correction', async () => {
    const { v, land } = await connect();
    paste(v);
    land();
    v.enterValue('1.2', B4);
    land();
    expect(named(v)).toEqual(NONE);
    v.undo();
    land();
    expect(named(v)).toEqual([null, 'B4']);
    v.undo();
    land();
    v.redo();
    land();
    expect(named(v)).toEqual(BOTH);
  });

  test('shows both short beside the instructions of an offline session', async () => {
    const { v, connection, land } = await connect();
    paste(v);
    land();
    connection.channelDown();
    expect(drawn(v)).toEqual([
      ['connection', false],
      ['pasteBelowTable', true],
      ['textEntry', true],
    ]);
  });
});
