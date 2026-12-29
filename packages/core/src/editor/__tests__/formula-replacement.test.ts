// The notice for a value that replaced a formula in a calculated column of a table
// (`x:calculatedColumnFormula`, `CT_TableFormula`, ECMA-376 Part 1, 18.5.1.1). The table `Items` of
// `scripts/fixtures/table-cases.ts` is `A1:D6`: the header in row 1, records in rows 2 to 5, the
// calculated column `Total` in D, and a totals row. `Rates` (`F1:G3`) has no calculated column.

import { afterEach, describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import {
  itemsTableXml,
  tablePreviewWorkbook,
} from '../../../../../scripts/fixtures/table-cases.ts';
import { connectEditor, type ClientMessage, type XlsxEditorInstance } from '../index.ts';
import { statusSlice, statusView } from '../chrome-status.ts';
import type { ConnectionNotice } from '../connection/types.ts';
import { englishText } from '../english.ts';
import { GEN, GEN2, ManualScheduler, opened, receipt } from '../connection/__tests__/harness.ts';
import { cellKey, readXlsx, sheetIndex, workbookIndex, xmlPartOf } from '../../store/index.ts';
import type { WorkbookDocumentStore } from '../../store/index.ts';
import { tableWorkTestRecorder } from '../../store/workbook/table-work.ts';
import { mountConnected } from './connected-mount.ts';

const viewers: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const v of viewers.splice(0)) v.destroy();
});

const book = () => buildXlsx(tablePreviewWorkbook());
const mount = (bytes: Uint8Array = book()) => mountConnected(viewers, bytes);
const at = (row: number, col: number) => ({ row: row - 1, col });
const [QTY, PRICE, TOTAL] = [1, 2, 3];
const D3 = { count: 1, ref: 'D3', column: 'Total', canUndo: true };

const replaced = (v: XlsxEditorInstance) => v.snapshot().formulaReplacement;
const storeOf = (v: XlsxEditorInstance) =>
  (v as unknown as { opened: { store: WorkbookDocumentStore } }).opened.store;

/** The notices of the status strip, with the English text. */
function strip(v: XlsxEditorInstance) {
  const view = statusView(statusSlice(v.snapshot()), false, englishText);
  if (view.kind !== 'strip') throw new Error(view.kind);
  return view.notices;
}

/** The notice of the replaced formulas, and the stale notice after it. */
function notice(v: XlsxEditorInstance) {
  const [first, stale] = strip(v).filter((n) => n.id === 'formulaReplaced' || n.id === 'stale');
  return { first: first!, stale: stale! };
}

/** Whether a cell of the sheet `Items` holds an `x:f` in the saved file, and its `x:v` text. */
function savedCell(bytes: Uint8Array, r: number, col: number) {
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error('the saved file does not read');
  const part = xmlPartOf(read.pkg, workbookIndex(read.pkg)!.sheets[0]!.partName)!;
  const el = sheetIndex(part).cells.get(cellKey(r - 1, col))!.el;
  const text = (name: string) => {
    const n = el.children.find((k) => k.type === 'element' && k.local === name);
    const t = n?.type === 'element' ? n.children[0] : undefined;
    return t?.type === 'text' ? t.value : undefined;
  };
  return { formula: text('f'), value: text('v') };
}

describe('a value over a formula of a calculated column', () => {
  test('a typed value keeps the override and shows the notice before the stale one, in full', async () => {
    const { viewer, input, win } = await mount();
    expect(replaced(viewer)).toBeNull();
    expect(notice(viewer).first).toMatchObject({ id: 'formulaReplaced', on: false, text: '' });
    viewer.select(at(3, TOTAL));
    viewer.beginEdit('3.22');
    input.dispatchEvent(
      new win.KeyboardEvent('keydown', { key: 'Enter', bubbles: true }) as unknown as Event
    );
    // Enter moved the active cell: the notice stays, and names the edited cell.
    expect(viewer.snapshot().activeCell?.ref).toBe('D5');
    expect(replaced(viewer)).toEqual(D3);
    const { first, stale } = notice(viewer);
    expect(first).toMatchObject({ id: 'formulaReplaced', on: true, short: false, tone: 'info' });
    expect(strip(viewer).find((n) => n.on)).toEqual(first);
    expect(first.text).toBe(
      'The value in D3 replaced a formula in the calculated column Total. This cell no longer updates when other cells change. Undo restores the formula.'
    );
    // The stale notice stays, in its short form.
    expect(stale).toMatchObject({ on: true, short: true });
    expect(savedCell(viewer.save()!, 3, TOTAL)).toEqual({ formula: undefined, value: '3.22' });
  });

  test('undo restores the formula and clears the notice, and redo shows it again', async () => {
    const { viewer } = await mount();
    const before = savedCell(viewer.save()!, 3, TOTAL);
    expect(before.formula).toBeDefined();
    viewer.enterValue('3.22', at(3, TOTAL));
    viewer.enterValue('9', at(3, QTY));
    // The notice belongs to the last change only.
    expect(replaced(viewer)).toBeNull();
    viewer.undo();
    expect(replaced(viewer)).toBeNull();
    viewer.undo();
    expect(replaced(viewer)).toBeNull();
    expect(savedCell(viewer.save()!, 3, TOTAL)).toEqual(before);
    viewer.redo();
    expect(replaced(viewer)).toEqual(D3);
    viewer.redo();
    expect(replaced(viewer)).toBeNull();
  });

  test('text, a boolean, and a value over a shared formula count too', async () => {
    const { viewer } = await mount();
    viewer.enterValue('n/a', at(2, TOTAL));
    expect(replaced(viewer)).toMatchObject({ count: 1, ref: 'D2' });
    viewer.enterValue('TRUE', at(3, TOTAL));
    expect(replaced(viewer)).toMatchObject({ count: 1, ref: 'D3' });
    const fixture = tablePreviewWorkbook();
    const [items, ...others] = fixture.sheets;
    // The master of a shared group (`x:f/@t="shared"`, CT_CellFormula, 18.3.1.40) in D2.
    const rows = items!
      .rows!.replace(
        /(<c r="D2"[^>]*>)<f>[^<]*<\/f>/,
        '$1<f t="shared" ref="D2:D3" si="0">B2*C2</f>'
      )
      .replace(/(<c r="D3"[^>]*>)<f>[^<]*<\/f>/, '$1<f t="shared" si="0"/>');
    expect(rows).toContain('si="0"/>');
    const shared = await mount(buildXlsx({ ...fixture, sheets: [{ ...items!, rows }, ...others] }));
    expect(shared.viewer.enterValue('1', at(2, TOTAL)).ok).toBe(true);
    expect(replaced(shared.viewer)).toMatchObject({ count: 1, ref: 'D2' });
    // The child kept its formula, so a value over it is another replacement.
    expect(shared.viewer.enterValue('1', at(3, TOTAL)).ok).toBe(true);
    expect(replaced(shared.viewer)).toMatchObject({ count: 1, ref: 'D3' });
  });

  test('a plain and an internal paste of constants count each replaced formula once', async () => {
    const { viewer } = await mount();
    viewer.select(at(2, PRICE));
    expect(viewer.paste({ text: '1\t10\n2\t20\n3\t30' }).ok).toBe(true);
    expect(replaced(viewer)).toEqual({ count: 3, ref: 'D2', column: 'Total', canUndo: true });
    expect(notice(viewer).first.text).toBe(
      '3 values replaced formulas in calculated columns, starting at D2 in the column Total. These cells no longer update when other cells change. Undo restores the formulas.'
    );
    viewer.undo();
    // One undo restored each formula: the same paste replaces three again.
    viewer.select(at(2, QTY));
    const copy = viewer.copy();
    if (!copy.ok) throw new Error(copy.refusal.code);
    viewer.select(at(5, TOTAL));
    expect(viewer.paste({ token: copy.content.token }).ok).toBe(true);
    expect(replaced(viewer)).toMatchObject({ count: 1, ref: 'D5' });
    // A copied formula is still a formula.
    viewer.select(at(3, TOTAL));
    const formula = viewer.copy();
    if (!formula.ok) throw new Error(formula.refusal.code);
    viewer.select(at(2, TOTAL));
    expect(viewer.paste({ token: formula.content.token }).ok).toBe(true);
    expect(replaced(viewer)).toBeNull();
  });

  test('the notice shows only on its sheet, and view mode offers no undo', async () => {
    const { viewer } = await mount();
    viewer.enterValue('3', at(3, TOTAL));
    viewer.setActiveSheet(1);
    expect(replaced(viewer)).toBeNull();
    viewer.setActiveSheet(0);
    expect(replaced(viewer)).toEqual(D3);
    viewer.setMode('view');
    expect(replaced(viewer)).toEqual({ ...D3, canUndo: false });
    expect(notice(viewer).first.text).not.toContain('Undo');
    await viewer.load(book());
    expect(replaced(viewer)).toBeNull();
  });
});

describe('an edit that replaces no calculated formula', () => {
  test('the header, the totals row, other columns, clears and formulas give no notice', async () => {
    const { viewer } = await mount();
    // A header cell keeps its column name (`x:tableColumn/@name`, 18.5.1.3): the store refuses.
    expect(viewer.enterValue('Cost', at(1, TOTAL)).ok).toBe(false);
    expect(replaced(viewer)).toBeNull();
    const none = (text: string, row: number, col: number) => {
      expect(viewer.enterValue(text, at(row, col)).ok).toBe(true);
      expect(replaced(viewer)).toBeNull();
    };
    none('20', 6, TOTAL);
    none('4', 3, QTY);
    // A formula in a column with no `x:calculatedColumnFormula`, then a value over it.
    none('=B3*2', 3, PRICE);
    none('8', 3, PRICE);
    none('=B8*2', 8, TOTAL);
    none('8', 8, TOTAL);
    none('=B3*2', 3, TOTAL);
    none('', 3, TOTAL);
    viewer.select(at(5, TOTAL));
    expect(viewer.clearValues().ok).toBe(true);
    expect(replaced(viewer)).toBeNull();
  });

  test('a refused edit keeps the notice of the change before it', async () => {
    const { viewer } = await mount();
    viewer.enterValue('3', at(3, TOTAL));
    expect(viewer.enterValue('Cost', at(1, TOTAL)).ok).toBe(false);
    expect(replaced(viewer)).toEqual(D3);
    // The refusal takes its row, so the notice shows its short text beside it.
    expect(notice(viewer).first).toMatchObject({
      short: true,
      brief: 'A value replaced a formula.',
    });
  });

  test('an open edit with changed text takes the undo first, so the notice offers none', async () => {
    const { viewer } = await mount();
    viewer.enterValue('3', at(3, TOTAL));
    viewer.select(at(9, PRICE));
    viewer.beginEdit();
    // An undo closes an edit with no change and steps the history.
    expect(replaced(viewer)).toEqual(D3);
    viewer.setEditText('8');
    expect(replaced(viewer)).toEqual({ ...D3, canUndo: false });
    expect(viewer.undo().ok).toBe(true);
    expect(viewer.snapshot().editing).toBe(false);
    expect(savedCell(viewer.save()!, 3, TOTAL)).toEqual({ formula: undefined, value: '3' });
    expect(replaced(viewer)).toEqual(D3);
    expect(viewer.undo().ok).toBe(true);
    expect(savedCell(viewer.save()!, 3, TOTAL).formula).toBeDefined();
  });

  test('a saved override opens with no notice, and a new value over it gives none', async () => {
    const { viewer } = await mount();
    viewer.enterValue('3.22', at(3, TOTAL));
    const saved = viewer.save()!;
    const next = (await mount(saved)).viewer;
    expect(replaced(next)).toBeNull();
    next.enterValue('4', at(3, TOTAL));
    expect(replaced(next)).toBeNull();
    // The neighbor and the column definition still have the formula.
    next.enterValue('4', at(5, TOTAL));
    expect(replaced(next)).toMatchObject({ ref: 'D5' });
  });

  test('two tables that claim one cell give no notice', async () => {
    const fixture = tablePreviewWorkbook({
      items: itemsTableXml().replace('ref="A1:D6"', 'ref="A1:F6"'),
    });
    const { viewer } = await mount(buildXlsx(fixture));
    viewer.enterValue('3', at(3, TOTAL));
    expect(replaced(viewer)).toBeNull();
  });
});

describe('a host write and a change outside the history', () => {
  test('a host write shows the notice, with no undo when the history does not hold it', async () => {
    const { viewer } = await mount();
    const op = (ref: string) =>
      ({ op: 'setCellValue', sheet: 'Items', ref, value: { type: 'number', value: 1 } }) as const;
    storeOf(viewer).transact([op('D2')]);
    expect(replaced(viewer)).toMatchObject({ ref: 'D2', canUndo: true });
    storeOf(viewer).transact([op('D3')], { recordsHistory: false });
    expect(replaced(viewer)).toMatchObject({ ref: 'D3', canUndo: false });
    // A later op of the transaction decides what the cell holds.
    const later = { type: 'formula', text: '1+1' } as const;
    storeOf(viewer).transact([op('D5'), { ...op('D5'), value: later }]);
    expect(replaced(viewer)).toBeNull();
  });

  const set = (sheet: string, ref: string) =>
    ({ op: 'setCellValue', sheet, ref, value: { type: 'number', value: 1 } }) as const;

  test('each spelling of a sheet name counts for the one sheet', async () => {
    const { viewer } = await mount();
    const ops = [set('Items', 'D2'), set('items', 'D3'), set('ITEMS', 'D5'), set('items', 'D2')];
    expect(storeOf(viewer).transact(ops).ok).toBe(true);
    expect(replaced(viewer)).toMatchObject({ count: 3, ref: 'D2' });
  });

  test('a column width beside the value keeps the notice, and a new sheet does not', async () => {
    const { viewer } = await mount();
    const width = { op: 'setColumnWidth', sheet: 'Items', first: 3, last: 3, width: 20 } as const;
    expect(storeOf(viewer).transact([set('Items', 'D3'), width]).ok).toBe(true);
    expect(replaced(viewer)).toEqual(D3);
    const add = { op: 'addSheet', name: 'More', index: 0 } as const;
    expect(storeOf(viewer).transact([set('Items', 'D5'), add]).ok).toBe(true);
    expect(replaced(viewer)).toBeNull();
  });

  test('a redo shows the notice again after an undo that changed no part', async () => {
    const { viewer } = await mount();
    viewer.enterValue('3', at(3, TOTAL));
    // The batch leaves every part as it was, so its undo publishes no change.
    const cell = set('Items', 'F12');
    expect(
      storeOf(viewer).transact([cell, { op: 'clearValues', sheet: 'Items', ref: 'F12' }]).ok
    ).toBe(true);
    const { revision } = storeOf(viewer);
    viewer.undo();
    expect(storeOf(viewer).revision).toBe(revision);
    viewer.undo();
    expect(replaced(viewer)).toBeNull();
    viewer.redo();
    expect(replaced(viewer)).toEqual(D3);
  });
});

/** Mount the workbook and connect it to a writer that opened the same revision. */
async function session() {
  const { viewer } = await mount();
  const sent: ClientMessage[] = [];
  const result = connectEditor(viewer, {
    transport: { send: (m) => sent.push(m) },
    scheduler: new ManualScheduler(),
  });
  if (!result.ok) throw new Error(result.code);
  result.connection.receive(opened(1));
  /** Confirm the last sent command on its revision. */
  const land = () => {
    const last = sent.filter((m) => m.kind === 'command').at(-1);
    if (last?.kind !== 'command') throw new Error('no command');
    result.connection.receive(receipt(last.requestId, last.baseRevision));
  };
  /** Refuse the last sent command: the revision stays. */
  const refuse = () => {
    const last = sent.filter((m) => m.kind === 'command').at(-1);
    if (last?.kind !== 'command') throw new Error('no command');
    result.connection.receive({
      kind: 'refused',
      generation: GEN,
      requestId: last.requestId,
      code: 'store-refused',
      revision: last.baseRevision,
    });
  };
  return { viewer, connection: result.connection, land, refuse };
}

describe('a connected edit', () => {
  test('the notice waits for the receipt, and a refused input gives none', async () => {
    const { viewer, connection } = await session();
    viewer.enterValue('3', at(3, TOTAL));
    viewer.enterValue('7', at(5, TOTAL));
    expect(replaced(viewer)).toBeNull();
    connection.receive(receipt(1, 1));
    // The second edit waits, so the next undo is not the undo of D3.
    expect(replaced(viewer)).toEqual({ ...D3, canUndo: false });
    connection.receive(receipt(2, 2));
    expect(replaced(viewer)).toEqual({ ...D3, ref: 'D5' });
    expect(notice(viewer).first).toMatchObject({ id: 'formulaReplaced', on: true, short: false });
    expect(viewer.undo().ok).toBe(true);
    connection.receive(receipt(3, 3));
    expect(replaced(viewer)).toBeNull();
    viewer.enterValue('8', at(2, TOTAL));
    connection.receive({
      kind: 'refused',
      generation: GEN,
      requestId: 4,
      code: 'closed',
      revision: 4,
    });
    expect(replaced(viewer)).toBeNull();
  });

  test('a later edit that waits takes only the sentence about Undo', async () => {
    const { viewer, connection } = await session();
    viewer.enterValue('3', at(3, TOTAL));
    connection.receive(receipt(1, 1));
    const { sentences } = notice(viewer).first;
    expect(sentences).toHaveLength(2);
    expect(notice(viewer).first.text).toBe(sentences!.join(' '));
    viewer.enterValue('4', at(3, QTY));
    expect(notice(viewer).first.sentences).toEqual([sentences![0]!]);
  });

  test('a refused edit shows in full first, and the confirmed replacement stays beside it', async () => {
    const { viewer, land, refuse } = await session();
    viewer.enterValue('3', at(3, TOTAL));
    land();
    viewer.enterValue('7', at(5, TOTAL));
    refuse();
    const shown = () =>
      strip(viewer)
        .filter((n) => n.on)
        .map((n) => [n.id, n.short]);
    expect(shown()).toEqual([
      ['refused', false],
      ['connection', true],
      ['formulaReplaced', true],
      ['filter', true],
    ]);
    expect(strip(viewer)[0]!.text).toContain('D5 on the sheet Items');
    // Only the confirmed value replaced a formula, and Undo still restores it.
    expect(replaced(viewer)).toEqual(D3);
    expect(viewer.undo().ok).toBe(true);
    land();
    expect(replaced(viewer)).toBeNull();
    expect(shown()[0]).toEqual(['refused', false]);
    viewer.enterValue('7', at(5, TOTAL));
    land();
    expect(replaced(viewer)).toEqual({ ...D3, ref: 'D5' });
    expect(shown()).toEqual([
      ['connection', true],
      ['formulaReplaced', false],
      ['filter', true],
    ]);
  });

  const OFFLINE = 'The editor is offline. Review unconfirmed edits when it reconnects.';
  const content = (v: XlsxEditorInstance) => {
    v.select(at(3, TOTAL));
    return v.snapshot().activeCell?.content;
  };

  test('offline shows its message first in full, and the reconnect offers the undo again', async () => {
    const { viewer, connection } = await session();
    viewer.enterValue('3', at(3, TOTAL));
    connection.receive(receipt(1, 1));
    const ids = strip(viewer).map((n) => n.id);
    connection.channelDown();
    const [lost, replacement] = strip(viewer).filter((n) => n.on);
    expect(lost).toMatchObject({ id: 'connection', short: false, text: OFFLINE });
    expect(replacement).toMatchObject({ id: 'formulaReplaced', short: true });
    expect(replacement!.text).not.toContain('Undo');
    expect(replaced(viewer)).toEqual({ ...D3, canUndo: false });
    expect(strip(viewer).map((n) => n.id)).toEqual(ids);
    // The session takes no step at once until the writer opens it again.
    connection.channelUp();
    expect(replaced(viewer)).toEqual({ ...D3, canUndo: false });
    connection.receive(opened(2, 1, [{ requestId: 1, baseRevision: 1 }]));
    expect(replaced(viewer)).toEqual(D3);
    expect(notice(viewer).first).toMatchObject({ on: true, short: false });
    expect(strip(viewer).find((n) => n.id === 'connection')).toMatchObject({ on: false, text: '' });
    expect(viewer.undo().ok).toBe(true);
    connection.receive(receipt(2, 2));
    expect(content(viewer)).toStartWith('=');
    expect(replaced(viewer)).toBeNull();
  });

  test('an undo sent offline waits under the full message, and lands after the reconnect', async () => {
    const { viewer, connection } = await session();
    viewer.enterValue('3', at(3, TOTAL));
    connection.receive(receipt(1, 1));
    connection.channelDown();
    expect(viewer.undo().ok).toBe(true);
    expect(content(viewer)).toBe('3');
    expect(strip(viewer).find((n) => n.on)).toMatchObject({ short: false, text: OFFLINE });
    expect(replaced(viewer)).toEqual({ ...D3, canUndo: false });
    connection.channelUp();
    connection.receive(opened(2, 1, [{ requestId: 1, baseRevision: 1 }]));
    expect(replaced(viewer)).toEqual({ ...D3, canUndo: false });
    connection.receive(receipt(2, 2));
    expect(content(viewer)).toStartWith('=');
    expect(replaced(viewer)).toBeNull();
    // The redo of that undo shows the notice again.
    expect(viewer.redo().ok).toBe(true);
    connection.receive(receipt(3, 3));
    expect(replaced(viewer)).toEqual(D3);
  });

  for (const [state, message, code, text] of [
    [
      'access that ended',
      { kind: 'denied', code: 'revoked' },
      'unauthorized',
      'The session lost access to this workbook. Keep your unconfirmed edits.',
    ],
    [
      'another generation',
      opened(2, 0, [], GEN2),
      'mirror-diverged',
      'The editor cannot confirm the workbook revision. Reconnect before you save.',
    ],
  ] as const)
    test(`${state} takes the first place in full, and the notice offers no undo`, async () => {
      const { viewer, connection } = await session();
      viewer.enterValue('3', at(3, TOTAL));
      connection.receive(receipt(1, 1));
      expect(replaced(viewer)).toEqual(D3);
      const ids = () => strip(viewer).map((n) => n.id);
      const before = ids();
      // The writer answers the new channel of the session.
      connection.channelDown();
      connection.channelUp();
      connection.receive(message);
      expect(viewer.undo()).toMatchObject({ ok: false, refusal: { detail: code } });
      expect(replaced(viewer)).toEqual({ ...D3, canUndo: false });
      // The refusal of that undo takes its own row until the next command.
      viewer.select(at(2, QTY));
      expect(viewer.snapshot().refusal).toBeNull();
      const [lost, replacement] = strip(viewer).filter((n) => n.on);
      expect(lost).toMatchObject({ id: 'connection', short: false, text });
      expect(replacement).toMatchObject({ id: 'formulaReplaced', short: true });
      expect(replacement!.text).not.toContain('Undo');
      // Each live node keeps its place.
      expect(ids()).toEqual(before);
      // The editor is standalone again after the session: its own history restores the formula.
      connection.disconnect();
      expect(replaced(viewer)).toEqual(D3);
      expect(viewer.undo().ok).toBe(true);
      expect(replaced(viewer)).toBeNull();
    });
});

/**
 * One paste from D5 down: a value over the formula of D5, one over the totals cell D6, and one in
 * D7, below the table. Each of the two notices belongs to that one change.
 */
describe('a paste that also leaves data below the table', () => {
  const D5 = { ...D3, ref: 'D5' };
  const BELOW = { table: 'Items', range: 'A1:D6', count: 1 };
  const paste = (v: XlsxEditorInstance) => {
    v.select(at(5, TOTAL));
    expect(v.paste({ text: '7\n8\n9' }).ok).toBe(true);
  };
  const both = (v: XlsxEditorInstance) => [v.snapshot().pasteBelowTable, replaced(v)];
  const drawn = (v: XlsxEditorInstance) =>
    strip(v)
      .filter((n) => n.on)
      .map((n) => [n.id, n.short]);

  test('one undo ends both notices, and each redo gives both again', async () => {
    const { viewer } = await mount();
    const before = savedCell(viewer.save()!, 5, TOTAL);
    paste(viewer);
    expect(both(viewer)).toEqual([BELOW, D5]);
    expect(drawn(viewer).slice(0, 3)).toEqual([
      ['pasteBelowTable', false],
      ['formulaReplaced', true],
      ['stale', true],
    ]);
    viewer.enterValue('4', at(3, QTY));
    expect(both(viewer)).toEqual([null, null]);
    for (let round = 0; round < 2; round += 1) {
      viewer.undo();
      if (round === 0) viewer.undo();
      expect(both(viewer)).toEqual([null, null]);
      expect(savedCell(viewer.save()!, 5, TOTAL)).toEqual(before);
      viewer.redo();
      expect(both(viewer)).toEqual([BELOW, D5]);
      expect(savedCell(viewer.save()!, 5, TOTAL)).toEqual({ formula: undefined, value: '7' });
    }
    // A value over another formula is a later change: only its own notice shows.
    viewer.enterValue('1', at(3, TOTAL));
    expect(both(viewer)).toEqual([null, D3]);
    viewer.undo();
    expect(both(viewer)).toEqual([null, null]);
  });

  test('a refused paste and a refused redo give neither, and a receipt gives both', async () => {
    const { viewer, connection, land, refuse } = await session();
    paste(viewer);
    expect(both(viewer)).toEqual([null, null]);
    refuse();
    expect(connection.state().pending).toHaveLength(0);
    expect(both(viewer)).toEqual([null, null]);
    paste(viewer);
    land();
    expect(both(viewer)).toEqual([BELOW, D5]);
    viewer.undo();
    expect(both(viewer)).toEqual([BELOW, { ...D5, canUndo: false }]);
    land();
    expect(both(viewer)).toEqual([null, null]);
    viewer.redo();
    refuse();
    expect(both(viewer)).toEqual([null, null]);
    viewer.redo();
    expect(both(viewer)).toEqual([null, null]);
    land();
    expect(both(viewer)).toEqual([BELOW, D5]);
  });

  test('offline shows its message in full before both short notices, and no undo', async () => {
    const { viewer, connection } = await session();
    paste(viewer);
    connection.receive(receipt(1, 1));
    expect(drawn(viewer)).toEqual([
      ['connection', true],
      ['pasteBelowTable', false],
      ['formulaReplaced', true],
      ['filter', true],
    ]);
    connection.channelDown();
    expect(both(viewer)).toEqual([BELOW, { ...D5, canUndo: false }]);
    expect(strip(viewer).find((n) => n.on)!.text).toStartWith('The editor is offline.');
    expect(drawn(viewer)).toEqual([
      ['connection', false],
      ['pasteBelowTable', true],
      ['formulaReplaced', true],
      ['filter', true],
    ]);
    // The undo waits, so nothing changes until it lands after the reconnect.
    expect(viewer.undo().ok).toBe(true);
    expect(both(viewer)).toEqual([BELOW, { ...D5, canUndo: false }]);
    connection.channelUp();
    connection.receive(opened(2, 1, [{ requestId: 1, baseRevision: 1 }]));
    connection.receive(receipt(2, 2));
    expect(both(viewer)).toEqual([null, null]);
    viewer.redo();
    connection.receive(receipt(3, 3));
    expect(both(viewer)).toEqual([BELOW, D5]);
  });
});

test('each instruction to recover shows in full before the replaced formula, and only it', async () => {
  const { viewer, connection } = await session();
  viewer.enterValue('3', at(3, TOTAL));
  connection.receive(receipt(1, 1));
  const slice = statusSlice(viewer.snapshot());
  const drawn = (connectionNotice: ConnectionNotice, refused: boolean) => {
    const refusal = refused ? ({ code: 'bad-value' } as const) : null;
    const view = statusView({ ...slice, connectionNotice, refusal }, false, englishText);
    if (view.kind !== 'strip') throw new Error(view.kind);
    return view.notices.filter((n) => n.on).map((n) => [n.id, n.short]);
  };
  for (const code of ['failed', 'offline', 'retry', 'unauthorized'] as const)
    for (const refused of [true, false])
      expect(drawn(code, refused)).toEqual([
        ['connection', false],
        ['formulaReplaced', true],
        ['filter', true],
      ]);
  for (const code of ['waiting', 'stale', 'calculating', 'cancelled', 'incomplete'] as const)
    expect(drawn(code, false)).toEqual([
      ['connection', true],
      ['formulaReplaced', false],
      ['filter', true],
    ]);
});

describe('the work of the notice', () => {
  test('an edit that replaces no formula reads no table index', async () => {
    const { viewer } = await mount();
    const work = tableWorkTestRecorder();
    viewer.enterValue('1', at(3, TOTAL));
    work.reset();
    viewer.enterValue('4', at(3, QTY));
    viewer.enterValue('2', at(3, TOTAL));
    expect(work.snapshot()).toMatchObject({ sheetBuilds: 0, definitionReads: 0, partChecks: 0 });
  });

  test('a long column costs the same table reads as a short one', async () => {
    const reads = async (records: number) => {
      let rows = row(1, [c('A1', 'Item'), c('B1', 'Qty'), c('C1', 'Price'), c('D1', 'Total')]);
      for (let r = 2; r < records + 2; r += 1)
        rows += row(r, [c(`B${r}`, 1), c(`C${r}`, 2), c(`D${r}`, 2, { f: `B${r}*C${r}` })]);
      const fixture = tablePreviewWorkbook({
        items: itemsTableXml()
          .replace('ref="A1:D6" totalsRowCount="1"', `ref="A1:D${records + 1}"`)
          .replace('ref="A1:D5"', `ref="A1:D${records + 1}"`),
      });
      const [items, ...others] = fixture.sheets;
      const sheets = [{ ...items!, rows }, ...others];
      const { viewer } = await mount(buildXlsx({ ...fixture, sheets }));
      const work = tableWorkTestRecorder();
      viewer.enterValue('5', at(records, TOTAL));
      expect(replaced(viewer)).toMatchObject({ count: 1, ref: `D${records}` });
      work.reset();
      viewer.enterValue('5', at(3, TOTAL));
      expect(replaced(viewer)).toMatchObject({ count: 1, ref: 'D3' });
      return work.snapshot();
    };
    expect(await reads(400)).toEqual(await reads(4));
  });
});
