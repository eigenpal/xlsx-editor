/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The admission input of a read is its revision of the verified stored bytes: other bytes at
// the same revision get their own budget, the same bytes keep theirs (also A, B, A). Also key
// getters that throw, and a gate that leaves less than one whole millisecond. Synthetic inputs, a
// manual clock and the fake executor only.
import { describe, expect, test } from 'bun:test';
import { encodeBook } from '../../workbook/__tests__/test-reader';
import {
  BOOK,
  BYTES,
  type Host,
  KEY,
  input,
  open,
  query,
  settle,
  workbookHost,
} from './workbook-host';

const A = BYTES;
const B = encodeBook({ ...BOOK, sheets: [[{ r: 0, c: 0, v: { kind: 'number', value: 22 } }]] });
const host = () =>
  workbookHost({}, (x) => x, {}, { handoff: async () => ({ kind: 'handed-off' }) });
const finish = (h: Host) => settle(h, h.supervisor.close());

/** Opens `bytes` as a new session of the one document, reads once (losing the worker if asked), closes. */
async function visit(h: Host, session: number, bytes: Uint8Array, lose: boolean): Promise<string> {
  const key = { ...KEY, session };
  const opened = await open(h, { ...key, input: input(bytes) });
  if (!opened.ok) return `open:${opened.reason}`;
  const worker = h.exec.workers.at(-1)!;
  if (lose) worker.pair.hold('b', true);
  const sent = h.supervisor.submit({
    kind: 'view',
    ...key,
    request: 1,
    revision: 1,
    query: query(1),
    sink: { view: () => undefined, ended: () => undefined },
  });
  await h.advance(50);
  if (lose) worker.crash();
  await h.advance(200);
  await settle(h, h.supervisor.closeSession(session));
  if (!sent.ok) return sent.reason === 'admission' ? sent.admission : sent.reason;
  return h.supervisor.records().at(-1)?.cause ?? 'none';
}

describe('the input identity of a read', () => {
  test('two losses on A quarantine A only: B reads, and A stays refused after any time', async () => {
    const h = host().h;
    expect([await visit(h, 1, A, true), await visit(h, 2, A, true)]).toEqual(['lost', 'lost']);
    expect(await visit(h, 3, B, false)).toBe('completed');
    for (let i = 0; i < 2; i++) await h.advance(601_000);
    expect(await visit(h, 4, A, false)).toBe('quarantined');
    expect(await visit(h, 5, B, false)).toBe('completed');
    await finish(h);
  });

  test('A loss, B success, A loss: B never clears the failures of A', async () => {
    const h = host().h;
    const answers = [
      await visit(h, 1, A, true),
      await visit(h, 2, B, false),
      await visit(h, 3, A, true),
      await visit(h, 4, A, false),
    ];
    expect(answers).toEqual(['lost', 'completed', 'lost', 'quarantined']);
    await finish(h);
  });

  test('A loss, B loss: neither reaches quarantine, and A then reads', async () => {
    const h = host().h;
    const answers = [
      await visit(h, 1, A, true),
      await visit(h, 2, B, true),
      await visit(h, 3, A, false),
    ];
    expect(answers).toEqual(['lost', 'lost', 'completed']);
    expect(JSON.stringify(h.supervisor.records())).not.toMatch(/[0-9a-f]{64}/);
    await finish(h);
  });
});

describe('open keys and gate time', () => {
  test('a key getter that throws refuses the open with invalid-command and starts nothing', async () => {
    for (const field of ['tenant', 'workbook', 'session'] as const) {
      const { h } = host();
      const request = { ...KEY, input: input(BYTES) };
      Object.defineProperty(request, field, {
        get: () => {
          throw new Error('key');
        },
      });
      expect(await open(h, request)).toMatchObject({ ok: false, reason: 'invalid-command' });
      expect(h.exec.workers.length).toBe(0);
      await finish(h);
    }
  });

  test('a gate that leaves less than one whole millisecond starts nothing: elapsed budget', async () => {
    for (const delay of [59_999, 59_999.5]) {
      const { h } = host();
      await open(h, { ...KEY, input: input(BYTES) });
      const worker = h.exec.workers[0]!;
      const begins = worker.begins.length;
      const checkExecution = () => {
        const now = h.clock.now.bind(h.clock);
        h.clock.now = () => now() + delay;
        return true;
      };
      const ends: string[] = [];
      const sink = {
        view: () => undefined,
        ended: (e: { cause: string }) => void ends.push(e.cause),
      };
      const q = query(1);
      h.supervisor.submit({
        kind: 'view',
        ...KEY,
        request: 1,
        revision: 1,
        query: q,
        sink,
        checkExecution,
      });
      await h.exec.flush(); // No clock step: admission decides at the time the gate left.
      const sent = worker.begins.slice(begins).map((b) => b.elapsedRemainingMs);
      expect(sent).toEqual(delay === 59_999 ? [1] : []);
      if (delay !== 59_999) {
        expect(ends).toEqual(['cancelled']);
        expect(h.supervisor.records().at(-1)?.cancelReason).toBe('elapsed-budget');
      }
      await finish(h);
    }
  });
});
