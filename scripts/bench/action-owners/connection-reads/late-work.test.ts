// A page that the controller discards must not publish the
// workbook again. A real new page proves that all three counters are live.
import { test, expect } from 'bun:test';
import { buildXlsx, c, row } from '../../../fixtures/builder.ts';
import { CURRENT, book, loaded } from './fixture.ts';
import { publish, start } from './subscription.ts';
import { countLookups } from './case.ts';
import { sheetIndex } from '../../../../packages/core/src/store/index.ts';
import { connectedResultsOf } from '../../../../packages/core/src/editor/connected-editor.ts';
import {
  GEN,
  GEN2,
  page,
  receipt,
} from '../../../../packages/core/src/editor/connection/__tests__/harness.ts';

test('ignored deliveries leave the active editor quiet', async () => {
  const { editor, edits, part } = await loaded(book());
  try {
    const h = start(editor);
    publish(h, '12.25');
    const { connection } = h;
    connection.receive({
      kind: 'calculation',
      revision: 1,
      generation: GEN,
      runId: 2,
      state: 'current',
    });
    const prior = edits.refresh;
    const keys: number[] = [];
    const restore = countLookups(sheetIndex(part).cells, keys);
    let refreshes = 0,
      events = 0;
    edits.refresh = () => {
      refreshes++;
      prior.call(edits);
    };
    const stop = editor.subscribe(() => {
      events++;
    });
    try {
      connection.receive(page(3, 1, 2, 0, true, [{ ...CURRENT, text: '23.5' }]));
      expect(refreshes).toBe(1);
      expect(events).toBe(1);
      expect(keys.length).toBeGreaterThan(0);
      const frozen = connectedResultsOf(editor)!;
      const snapshot = connection.state();
      const sent = h.sent.length;
      const stale = { ...CURRENT, text: '99' };
      const dropped = {
        oldView: page(2, 1, 2, 0, true, [stale]),
        oldRun: page(3, 1, 1, 0, true, [stale]),
        duplicate: page(3, 1, 2, 0, true, [stale]),
        generation: { ...page(3, 1, 2, 0, true, [stale]), generation: GEN2 },
        receipt: receipt(1, 1, true),
      };
      const work: Record<string, number[]> = {};
      const target: Record<string, number[]> = {};
      for (const [name, message] of Object.entries(dropped)) {
        keys.length = 0;
        refreshes = 0;
        events = 0;
        connection.receive(message);
        work[name] = [refreshes, events, keys.length];
        target[name] = [0, 0, 0];
        expect(connectedResultsOf(editor)?.identity).toBe(frozen.identity);
        expect(h.sent.length).toBe(sent);
        expect(connection.state()).toEqual(snapshot);
        expect(editor.snapshot().revision).toBe(0);
      }
      expect(work).toEqual(target);
    } finally {
      restore();
      stop();
      edits.refresh = prior;
    }
  } finally {
    editor.destroy();
  }
});

test('ignored page cost stays independent of selected literals', async () => {
  const results: Record<string, number[]> = {};
  for (const size of [1, 4, 8, 16]) {
    const cells = [c('A1', 1, { f: 'B1*2' })];
    for (let i = 1; i < 16; i++) cells.push(c(String.fromCharCode(65 + i) + '1', i));
    const { editor, part } = await loaded(
      buildXlsx({ sheets: [{ name: 'Items', rows: row(1, cells) }] })
    );
    try {
      const session = start(editor);
      publish(session, '8');
      expect(editor.select({ row: 0, col: 0 }, { row: 0, col: size - 1 })).toBe(true);
      const keys: number[] = [];
      const restore = countLookups(sheetIndex(part).cells, keys);
      try {
        session.connection.receive(page(2, 1, 1, 0, true, [{ ...CURRENT, text: '77' }]));
        results[String(size)] = [keys.length, new Set(keys).size];
      } finally {
        restore();
      }
      expect(connectedResultsOf(editor)?.cell('Items', 0, 0)?.text).toBe('8');
    } finally {
      editor.destroy();
    }
  }
  expect(results).toEqual({ 1: [0, 0], 4: [0, 0], 8: [0, 0], 16: [0, 0] });
});

test('cancel of an in-flight input still notifies when connection status stays equal', async () => {
  const { editor } = await loaded(book());
  try {
    const h = start(editor);
    publish(h, '12.25');
    const { connection } = h;
    expect(editor.enterValue('6', { row: 0, col: 1 }).ok).toBe(true);
    const before = connection.state();
    expect(before.pending).toHaveLength(1);
    expect(before.pending[0]!.state).toBe('in-flight');
    expect(before.pending[0]!.cancelRequested).toBe(false);
    const seen: boolean[] = [];
    const stop = connection.subscribe(() => {
      seen.push(connection.state().pending[0]!.cancelRequested);
    });
    const sent = h.sent.length;
    expect(connection.cancel(before.pending[0]!.inputId)).toBe(false);
    stop();
    expect(connection.state().connection).toEqual(before.connection);
    expect(connection.state().pending[0]!.cancelRequested).toBe(true);
    expect(seen).toEqual([true]);
    expect(h.sent.length).toBe(sent);
    connection.receive(receipt(1, 1));
    expect(editor.snapshot().revision).toBe(1);
    expect(connection.state().pending).toHaveLength(0);
    expect(h.scheduler.timers.size).toBe(0);
  } finally {
    editor.destroy();
  }
});
