import { test, expect } from 'bun:test';
import { Window } from 'happy-dom';
import { A1, B1, CURRENT, book, loaded, unpack } from './fixture.ts';
import { start, publish, queue } from './subscription.ts';
import { connectedResultsOf } from '../../../../packages/core/src/editor/connected-editor.ts';
import {
  confirmedInput,
  coversFormulas,
} from '../../../../packages/core/src/editor/connected-values.ts';
import { previewNumberFormat } from '../../../../packages/core/src/editor/number-format-entry.ts';
import {
  GEN,
  GEN2,
  page,
  receipt,
} from '../../../../packages/core/src/editor/connection/__tests__/harness.ts';

test('a late receipt cannot make an untouched draft overwrite a new value after disconnect', async () => {
  for (const changed of [false, true]) {
    const { editor, edits } = await loaded(book());
    const win = new Window();
    const stage = (win.document as unknown as Document).createElement('div');
    edits.attach(stage);
    try {
      editor.select(B1);
      const h = start(editor);
      publish(h, '12.25');
      const timer = queue(editor, h);
      expect(editor.beginEdit().ok).toBe(true);
      expect(editor.snapshot().editText).toBe('3');
      if (changed) expect(editor.setEditText('7').ok).toBe(true);
      h.connection.receive(receipt(1, 1));
      expect(editor.snapshot().revision).toBe(1);
      expect(editor.snapshot().activeCell?.content).toBe('6');
      expect(h.connection.state().mirrorRevision).toBe(2);
      expect(h.scheduler.timers.size).toBe(0);
      h.connection.disconnect();
      timer();
      expect(editor.commitEdit().ok).toBe(true);
      expect(editor.snapshot().revision).toBe(changed ? 2 : 1);
      expect(editor.snapshot().activeCell?.content).toBe(changed ? '7' : '6');
      expect(h.sent.filter((m) => m.kind === 'command').length).toBe(1);
    } finally {
      edits.detach();
      editor.destroy();
      await win.happyDOM.close();
    }
  }
});

test('a later run keeps its identity and value across reordered and duplicate traffic', async () => {
  const { editor } = await loaded(book());
  try {
    const h = start(editor);
    publish(h, '12.25');
    const before = connectedResultsOf(editor)!;
    h.connection.receive({
      kind: 'calculation',
      revision: 1,
      generation: GEN,
      runId: 2,
      state: 'current',
    });
    expect(connectedResultsOf(editor)?.current).toBe(false);
    expect(editor.snapshot().stale).toBe(true);
    h.connection.receive(page(3, 1, 2, 0, true, [{ ...CURRENT, text: '23.5' }]));
    const after = connectedResultsOf(editor)!;
    expect(after.current).toBe(true);
    expect(after.identity).not.toBe(before.identity);
    const stale = page(2, 1, 1, 0, true, [{ ...CURRENT, text: '99' }]);
    const oldRun = page(3, 1, 1, 0, true, [{ ...CURRENT, text: '98' }]);
    const duplicate = page(3, 1, 2, 0, true, [{ ...CURRENT, text: '97' }]);
    const oldWriter = { ...stale, generation: GEN2 };
    const oldReceipt = receipt(1, 1, true);
    const sent = h.sent.length;
    for (const m of [stale, oldRun, duplicate, oldWriter, oldReceipt]) {
      h.connection.receive(m);
      expect(connectedResultsOf(editor)?.identity).toBe(after.identity);
      expect(h.sent.length).toBe(sent);
      expect(editor.snapshot().revision).toBe(0);
      expect(editor.snapshot().stale).toBe(false);
    }

    expect(previewNumberFormat(editor, '0.00')).toEqual({ ok: true, text: '23.50', sample: false });
    expect(h.sent.flatMap((m) => (m.kind === 'page-ack' ? [m.viewId] : []))).toEqual([2, 3]);
  } finally {
    editor.destroy();
  }
});

test('an array output cannot become a confirmed literal by losing its own formula', () => {
  const { part } = unpack(book('array'));
  expect(confirmedInput(part, A1.row, A1.col)).toBe(false);
  expect(confirmedInput(part, B1.row, B1.col)).toBe(false);
  expect(confirmedInput(part, 8, 0)).toBe(true);
  expect(coversFormulas(part, new Map([['0:0', { ...CURRENT, state: 'stale' }]]))).toBe(false);
});
