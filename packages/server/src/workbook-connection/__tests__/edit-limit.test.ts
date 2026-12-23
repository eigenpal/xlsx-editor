/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The number of ops of one connected edit, from the editor to the reader of the server. A clear of
// a filtered list and a paste send one op for each cell. The editor sends what the server reads,
// and refuses more with a reason before anything is sent, so no edit is lost without a message.
import { afterEach, describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { MAX_COMMAND_OPS } from '../../../../core/src/editor/connection/inputs.ts';
import {
  GEN,
  ManualScheduler,
  opened,
  receipt,
} from '../../../../core/src/editor/connection/__tests__/harness.ts';
import { mountConnected } from '../../../../core/src/editor/__tests__/connected-mount.ts';
import { flushEditor } from '../../../../core/src/editor/__tests__/flush-editor.ts';
import {
  connectEditor,
  refusalText,
  toolbarCommandState,
  type ClientMessage,
  type XlsxEditorInstance,
} from '../../../../core/src/editor/index.ts';
import en from '../../../../i18n/en.json';
import { MAX_OPS, readClientMessage } from '../contract';

const BUDGET = 256 * 1024;
const KEPT = en.grid.hiddenKept;
const LIMIT = en.editing.connectionRefused['command-too-large'];

let viewers: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const v of viewers) v.destroy();
  viewers = [];
});

/** A connected list with values in columns A and B, where every second row is hidden. */
async function filtered(shown: number) {
  const rows = Array.from({ length: 2 * shown }, (_, r) =>
    row(r + 1, [c(`A${r + 1}`, r), c(`B${r + 1}`, r)], r % 2 ? 'hidden="1"' : '')
  ).join('');
  const { viewer: v, scroller } = await mountConnected(
    viewers,
    buildXlsx({ sheets: [{ name: 'Ledger', rows }] })
  );
  const sent: ClientMessage[] = [];
  const r = connectEditor(v, {
    transport: { send: (m) => sent.push(m) },
    scheduler: new ManualScheduler(),
  });
  if (!r.ok) throw new Error(r.code);
  r.connection.receive(opened(1));
  flushEditor(v);
  const live = () => {
    flushEditor(v);
    return scroller.ownerDocument.querySelector('[aria-live]')?.textContent ?? '';
  };
  /** The number of ops that the server reads in each command that was sent, or its refusal. */
  const read = () =>
    sent
      .filter((m) => m.kind === 'command')
      .map((m) => readClientMessage(JSON.parse(JSON.stringify(m)), BUDGET))
      .map((m) => {
        if (!m.ok) return m.code;
        const command = m.message.kind === 'command' ? m.message.command : null;
        return command?.kind === 'edit' ? command.ops.length : null;
      });
  const content = (at: string) => {
    v.select({ row: Number(at.slice(1)) - 1, col: at.charCodeAt(0) - 65 });
    return v.snapshot().activeCell?.content;
  };
  const text = () => {
    const { refusal } = v.snapshot();
    return refusal && refusalText(refusal, (k) => (k.endsWith('command-too-large') ? LIMIT : k));
  };
  return { v, conn: r.connection, live, read, content, text };
}

const lines = (n: number) => Array.from({ length: n }, (_, i) => `p${i}`).join('\n');

describe('the most ops of one connected edit', () => {
  test('the editor and the server have one limit', () => {
    expect(MAX_COMMAND_OPS).toBe(MAX_OPS);
    expect(MAX_OPS).toBe(1024);
  });

  test('a clear of 1,024 shown cells is read, applied, and then confirmed', async () => {
    const h = await filtered(MAX_OPS);
    h.v.select({ row: 0, col: 1 }, { row: 2 * MAX_OPS - 1, col: 1 });
    expect(toolbarCommandState(h.v.snapshot(), 'clear.contents').enabled).toBe(true);
    expect(h.v.clearValues().ok).toBe(true);
    // The writer has not answered: the live region does not say yet what stayed.
    expect(h.live()).not.toContain(KEPT);
    expect(h.read()).toEqual([MAX_OPS]);
    h.conn.receive(receipt(1, 1));
    expect(h.live()).toContain(KEPT);
    expect([h.content('B1'), h.content('B2'), h.content('B2047')]).toEqual(['', '1', '']);
  }, 30_000);

  test('a clear that lands after the user moved does not name the new selection', async () => {
    const h = await filtered(60);
    h.v.select({ row: 0, col: 1 }, { row: 119, col: 1 });
    expect(h.v.clearValues().ok).toBe(true);
    h.v.select({ row: 0, col: 0 });
    h.conn.receive(receipt(1, 1));
    expect(h.live()).not.toContain(KEPT);
    expect(h.content('B1')).toBe('');
  });

  test('a clear that the writer refuses does not say what stayed', async () => {
    const h = await filtered(60);
    h.v.select({ row: 0, col: 1 }, { row: 119, col: 1 });
    expect(h.v.clearValues().ok).toBe(true);
    h.conn.receive({
      kind: 'refused',
      generation: GEN,
      requestId: 1,
      code: 'too-large',
      revision: 1,
    });
    expect(h.live()).not.toContain(KEPT);
    expect(h.conn.state().unconfirmed.map((u) => u.reason)).toEqual(['too-large']);
  });

  test('a clear of 1,025 shown cells is refused with its reason, and sends nothing', async () => {
    const h = await filtered(MAX_OPS + 1);
    h.v.select({ row: 0, col: 1 }, { row: 2 * MAX_OPS + 1, col: 1 });
    expect(toolbarCommandState(h.v.snapshot(), 'clear.contents').disabledReason).toEqual({
      key: 'disabledReason.clearSessionLimit',
    });
    const r = h.v.clearValues();
    expect(r.ok ? null : r.refusal).toMatchObject({
      code: 'not-editable',
      detail: 'command-too-large',
    });
    expect(h.text()).toBe(LIMIT);
    expect(h.live()).toContain(LIMIT);
    expect(h.live()).not.toContain(KEPT);
    expect(h.read()).toEqual([]);
    expect(h.conn.state()).toMatchObject({ refusal: 'command-too-large', unconfirmed: [] });
    expect(h.content('B1')).toBe('0');
    // The same selection has a limit of its own only while the session holds the workbook.
    h.conn.disconnect();
    h.v.select({ row: 0, col: 1 }, { row: 2 * MAX_OPS + 1, col: 1 });
    expect(toolbarCommandState(h.v.snapshot(), 'clear.contents').enabled).toBe(true);
    expect(h.v.clearValues().ok).toBe(true);
    expect(h.content('B1')).toBe('');
  }, 30_000);

  test('a paste of 1,024 cells is read, and one of 1,025 is refused with its reason', async () => {
    const h = await filtered(MAX_OPS + 1);
    h.v.select({ row: 0, col: 0 });
    const over = h.v.paste({ text: lines(MAX_OPS + 1) });
    expect(over.ok ? null : over.refusal.detail).toBe('command-too-large');
    expect(h.live()).toContain(LIMIT);
    expect(h.read()).toEqual([]);
    // A refused paste keeps the selection.
    expect(h.v.snapshot().selectionRef).toBe('A1');
    expect(h.v.paste({ text: lines(MAX_OPS) }).ok).toBe(true);
    expect(h.read()).toEqual([MAX_OPS]);
  }, 30_000);

  test('a paste of a copy or of a cut sends nothing, and a cut keeps its cells', async () => {
    const h = await filtered(60);
    for (const take of ['copy', 'cut'] as const) {
      h.v.select({ row: 0, col: 1 }, { row: 119, col: 1 });
      const r = h.v[take]();
      if (!r.ok) throw new Error(r.refusal.code);
      h.v.select({ row: 0, col: 3 });
      const pasted = h.v.paste(r.content);
      expect(pasted.ok ? null : pasted.refusal.detail).toBe('connected-unsupported');
    }
    expect(h.read()).toEqual([]);
    expect([h.content('B1'), h.content('D1')]).toEqual(['0', '']);
  });
});
