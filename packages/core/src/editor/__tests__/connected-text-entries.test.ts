// The notice of entered text in a connected editor (`text-entries.ts`). It follows the receipts:
// an entry that waits gives no notice, and its field is the one of the workbook that its receipt
// changes. So each entry of a fast list counts, although the cell above it still waited when the
// user typed. The type of a cell is `x:c/@t` (`ST_CellType`, ECMA-376 Part 1, 18.18.11).

import { afterEach, describe, expect, test } from 'bun:test';
import { GEN, ManualScheduler, opened, receipt } from '../connection/__tests__/harness.ts';
import { statusSlice, statusView } from '../chrome-status.ts';
import { englishText } from '../english.ts';
import { openPickedWorkbook } from '../file-open.ts';
import { connectEditor, type ClientMessage, type XlsxEditorInstance } from '../index.ts';
import { mountConnected } from './connected-mount.ts';
import { at, book } from './text-entry-book.ts';

const viewers: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const v of viewers.splice(0)) v.destroy();
});

describe('the notice in a connected editor', () => {
  async function connect() {
    const { viewer } = await mountConnected(viewers, book());
    const sent: ClientMessage[] = [];
    const r = connectEditor(viewer, {
      transport: { send: (m) => sent.push(m) },
      scheduler: new ManualScheduler(),
    });
    if (!r.ok) throw new Error(r.code);
    const { connection } = r;
    connection.receive(opened(1));
    // One command is in flight at a time: the next one goes out with the receipt before it.
    const last = () => {
      const m = sent.filter((s) => s.kind === 'command').at(-1);
      if (m?.kind !== 'command') throw new Error('no command');
      return m;
    };
    const waits = () => connection.state().pending.length;
    const land = (noOp = false) => {
      const { requestId, baseRevision } = last();
      connection.receive(
        noOp ? receipt(requestId, baseRevision, false, 'no-op') : receipt(requestId, baseRevision)
      );
    };
    const refuse = () => {
      const { requestId, baseRevision: revision } = last();
      connection.receive({
        kind: 'refused',
        generation: GEN,
        requestId,
        code: 'store-refused',
        revision,
      });
    };
    const ref = () => viewer.snapshot().textEntry?.ref ?? null;
    const named = () => {
      const n = viewer.snapshot().textEntry;
      return n ? `${n.ref} +${n.others}` : null;
    };
    const type = (cell: string, text: string) =>
      expect(viewer.enterValue(text, at(cell))).toEqual({ ok: true });
    /** The notices that show, as `[id, short]`, in their order. */
    const strip = () => {
      const view = statusView(statusSlice(viewer.snapshot()), false, englishText);
      if (view.kind !== 'strip') throw new Error('no strip');
      return view.notices.filter((n) => n.on).map((n) => [n.id, n.short]);
    };
    /** The first refused cell and the number of refused cells. */
    const refused = () => {
      const o = viewer.snapshot().editOutcomes?.refused;
      return o ? `${o.first?.ref} ${o.cells}` : null;
    };
    return { viewer, land, refuse, ref, named, type, waits, strip, refused };
  }

  test('comes with the receipt, and never when the entry is refused', async () => {
    const { viewer, land, refuse, ref } = await connect();
    viewer.enterValue('1,2', at('B3'));
    expect(ref()).toBeNull();
    refuse();
    expect(ref()).toBeNull();
    viewer.enterValue('1,2', at('B3'));
    land();
    expect(ref()).toBe('B3');
    // A correction that the writer refuses leaves the text and its notice.
    viewer.enterValue('1.2', at('B3'));
    expect(ref()).toBe('B3');
    refuse();
    expect(ref()).toBe('B3');
  });

  test('follows an undo and a redo when their receipts land', async () => {
    const { viewer, land, ref } = await connect();
    viewer.select(at('B3'));
    viewer.paste({ text: '1.234,50\n17,50' });
    land();
    expect(ref()).toBe('B3');
    viewer.enterValue('1234.50', at('B3'));
    land();
    expect(ref()).toBe('B4');
    viewer.enterValue('17.50', at('B4'));
    land();
    expect(ref()).toBeNull();
    for (const [step, before, after] of [
      ['undo', null, 'B4'],
      ['undo', 'B4', 'B3'],
      ['redo', 'B3', 'B4'],
      ['redo', 'B4', null],
    ] as const) {
      expect(viewer[step]()).toEqual({ ok: true });
      expect(ref()).toBe(before);
      land();
      expect(ref()).toBe(after);
    }
  });

  test('counts each entry of a fast list, when all of them wait for their receipts', async () => {
    const { land, named, type, waits } = await connect();
    for (const [i, text] of ['1,2', '0,4', '7,5'].entries()) type(`D${i + 3}`, text);
    expect([waits(), named()]).toEqual([3, null]);
    for (const shown of ['D3 +0', 'D4 +1', 'D5 +2']) {
      land();
      expect(named()).toBe(shown);
    }
    expect(waits()).toBe(0);
  });

  test('reads the field under a number that waited with the entry', async () => {
    const { land, named, type } = await connect();
    type('D3', '1.5');
    type('D4', '0,4');
    land();
    expect(named()).toBeNull();
    land();
    expect(named()).toBe('D4 +0');
  });

  test('reads the field under a pasted block that waited', async () => {
    const { viewer, land, named } = await connect();
    for (const [ref, text] of [
      ['D3', '1.5\n2.5'],
      ['D5', '0,4\n7,5'],
    ] as const) {
      viewer.select(at(ref));
      expect(viewer.paste({ text })).toEqual({ ok: true });
    }
    land();
    land();
    expect(named()).toBe('D5 +1');
  });

  test('a paste of the confirmed value goes out while an edit of its cell waits', async () => {
    const { viewer, land, ref, type, waits } = await connect();
    type('B2', '1,2');
    viewer.select(at('B2'));
    expect(viewer.paste({ text: '840.5' })).toEqual({ ok: true });
    expect(waits()).toBe(2);
    land();
    expect(ref()).toBe('B2');
    land();
    expect(ref()).toBeNull();
    viewer.select(at('B2'));
    expect(viewer.snapshot().activeCell?.content).toBe('840.5');
  });

  test('a paste that waits keeps the decision for the text that it leaves', async () => {
    const { viewer, land, named, type } = await connect();
    type('B3', "'1,2");
    land();
    type('E5', 'late');
    viewer.select(at('B3'));
    expect(viewer.paste({ text: '1,2\n3,4' })).toEqual({ ok: true });
    land();
    land();
    expect(named()).toBe('B4 +0');
  });

  test('follows a receipt that lands while a picked file loads and then fails', async () => {
    const { viewer, land, named, type } = await connect();
    type('B3', '1,2');
    land();
    type('B3', '1.2');
    const picked = openPickedWorkbook(viewer, new TextEncoder().encode('not a workbook'));
    expect(viewer.snapshot().status).toBe('loading');
    land();
    await picked;
    expect(viewer.snapshot().status).toBe('ready');
    expect(named()).toBeNull();
    viewer.undo();
    land();
    expect(named()).toBe('B3 +0');
  });

  test('a refused or undone number gives no field to the entry under it', async () => {
    const refused = await connect();
    refused.type('D3', '1.5');
    refused.type('D4', '0,4');
    refused.refuse();
    refused.land();
    expect(refused.viewer.snapshot().revision).toBe(1);
    expect(refused.named()).toBeNull();
    const undone = await connect();
    undone.type('D3', '1.5');
    expect(undone.viewer.undo()).toEqual({ ok: true });
    undone.type('D4', '0,4');
    for (let i = 0; i < 3; i += 1) undone.land();
    expect(undone.waits()).toBe(0);
    expect(undone.named()).toBeNull();
  });

  test('a correction and a kept text that wait end their notices in the order of the receipts', async () => {
    const { viewer, land, named, type, waits } = await connect();
    type('B3', '1,2');
    type('B4', '3,4');
    type('B3', '1.2');
    type('B4', "'3,4");
    type('E5', 'late');
    for (const [noOp, shown] of [
      [false, 'B3 +0'],
      [false, 'B4 +1'],
      [false, 'B4 +0'],
      [true, null],
      [false, null],
    ] as const) {
      land(noOp);
      expect(named()).toBe(shown);
    }
    expect(waits()).toBe(0);
    // The undo of the unrelated edit keeps the decision, and the undo of the correction shows B3.
    for (const shown of [null, 'B3 +0']) {
      viewer.undo();
      land();
      expect(named()).toBe(shown);
    }
    viewer.redo();
    land();
    expect(named()).toBeNull();
  });

  test('ends when the writer confirms an apostrophe before the same text', async () => {
    const { viewer, land, ref } = await connect();
    viewer.enterValue('1,2', at('B3'));
    land();
    viewer.enterValue("'1,2", at('B3'));
    expect(ref()).toBe('B3');
    land(true);
    expect(ref()).toBeNull();
    viewer.undo();
    land();
    viewer.redo();
    land();
    expect(ref()).toBeNull();
  });

  test('a refused date and a refused text come before the notice of a confirmed text', async () => {
    const { land, refuse, named, refused, strip, type, waits } = await connect();
    type('B3', '1,2');
    land();
    expect(strip()).toEqual([['textEntry', false]]);
    // One edit is a date, and the other is text that looks like a number. Both wait.
    type('A3', '2026-12-23');
    type('D3', '0,4');
    expect([named(), refused()]).toEqual(['B3 +0', null]);
    expect(strip()).toEqual([
      ['connection', true],
      ['textEntry', false],
    ]);
    refuse();
    expect([named(), refused()]).toEqual(['B3 +0', 'A3 1']);
    expect(strip()).toEqual([
      ['refused', false],
      ['connection', true],
      ['textEntry', true],
    ]);
    refuse();
    expect([waits(), named(), refused()]).toEqual([0, 'B3 +0', 'A3 2']);
    expect(strip()).toEqual([
      ['refused', false],
      ['textEntry', true],
    ]);
    // Each confirmed value ends its own part: the text of D3 then has the other notice.
    type('D3', '0,4');
    land();
    expect([named(), refused()]).toEqual(['D3 +1', 'A3 1']);
    type('A3', '2026-12-23');
    land();
    expect(refused()).toBeNull();
    expect(strip()).toEqual([['textEntry', false]]);
    // The confirmed text again sends nothing and brings no refusal back.
    type('D3', '0,4');
    expect([waits(), refused()]).toEqual([0, null]);
  });
});
