/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The receipt window of a command processor (server task 2.3; design section 2, "Durable edits",
// retry). The editable worker gives the processor the receipt window of the journal
// (`receiptWindow`), which replaces the window of its limits. A request id below the window is
// `request-expired` for an exact retry and for a changed one, live, after a journal replay and
// after a checkpoint snapshot, at a small width and at the default width. Synthetic workbook
// from the fixture builder, in process.
import { describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { commandLimits } from '../../workbook-command/limits';
import { decodeSnapshot } from '../../workbook-command/record';
import { commandProcessor, type CommandProcessor } from '../../workbook-command/worker';
import {
  GEN,
  bytes,
  edit,
  nodeDigest,
  number,
  setValue,
} from '../../workbook-command/__tests__/support';
import { openWriter, type WorkbookWriter } from '../../workbook-writer/writer';

const book = (): Uint8Array =>
  buildXlsx({ sheets: [{ name: 'Sheet1', rows: row(1, [c('A1', 1)]) }] });

function writerOf(revision = 1): WorkbookWriter {
  const r = openWriter(book(), revision);
  if (!r.ok) throw new Error(r.refusal);
  return r.writer;
}

const set = (id: number, base: number, n: number) =>
  bytes(edit(id, base, [setValue('A1', number(n))]));

interface Entry {
  readonly record: Uint8Array;
  readonly sequence: number;
  readonly requestId: number;
  readonly revision: number;
}

function processor(receiptWindow: number | undefined, snapshot?: Uint8Array, revision = 1) {
  const p = commandProcessor(writerOf(revision), GEN, {
    digest: nodeDigest,
    ...(receiptWindow === undefined ? {} : { receiptWindow }),
    ...(snapshot === undefined ? {} : { snapshot }),
  });
  if (p === null) throw new Error('no processor');
  return p;
}

/** Commits `n` edits of A1 in order. */
async function committed(p: CommandProcessor, n: number): Promise<Entry[]> {
  const journal: Entry[] = [];
  for (let id = 1; id <= n; id++) {
    const out = await p.prepare(set(id, id, id * 10));
    if (out.kind !== 'prepared') throw new Error(`prepare ${id}: ${out.kind}`);
    journal.push({ record: out.record, sequence: id, requestId: id, revision: id + 1 });
    expect(p.confirm(id)).toBe(true);
  }
  return journal;
}

/** The answer codes of retries of request 1 (same, changed) and request `kept` (same, changed). */
async function retries(p: CommandProcessor, kept: number) {
  const code = async (input: Uint8Array) => {
    const out = await p.prepare(input);
    if (out.kind === 'prepared') {
      p.abandon();
      return 'prepared';
    }
    return out.kind === 'refused' ? out.code : out.kind;
  };
  return [
    await code(set(1, 1, 10)),
    await code(set(1, 1, 77)),
    await code(set(kept, kept, kept * 10)),
    await code(set(kept, kept, 77)),
  ];
}

const EXPIRED = ['request-expired', 'request-expired', 'duplicate', 'request-reused'];
const KEPT = ['duplicate', 'request-reused', 'duplicate', 'request-reused'];

describe('the receipt window of a command processor', () => {
  test('replaces the window of the limits, within the limit bounds', async () => {
    const p = commandProcessor(writerOf(), GEN, {
      digest: nodeDigest,
      limits: commandLimits({ receiptWindow: 1024 })!,
      receiptWindow: 2,
    });
    expect(p).not.toBeNull();
    await committed(p!, 3);
    expect(await retries(p!, 3)).toEqual(EXPIRED);
    for (const receiptWindow of [0, -1, 1.5, 4097])
      expect(commandProcessor(writerOf(), GEN, { receiptWindow })).toBeNull();
  });

  for (const [width, want] of [
    [2, EXPIRED],
    [undefined, KEPT],
  ] as const)
    test(`answers alike live, after replay and after a snapshot, window ${width ?? 'default'}`, async () => {
      const live = processor(width);
      const journal = await committed(live, 3);
      expect(await retries(live, 3)).toEqual(want);

      // The journal replay of a new worker with the same window.
      const replayed = processor(width);
      for (const e of journal)
        expect(
          await replayed.replay(e.record, {
            sequence: e.sequence,
            requestId: e.requestId,
            revision: e.revision,
          })
        ).toBe(true);
      expect(replayed.revision).toBe(4);
      expect(await retries(replayed, 3)).toEqual(want);

      // The checkpoint snapshot keeps at most the window, and restores at the same width.
      const snapshot = live.snapshot()!;
      const decoded = decodeSnapshot(snapshot, commandLimits({ receiptWindow: width ?? 1024 })!);
      expect(decoded.ok && decoded.snapshot.receipts.length).toBe(width ?? 3);
      const restored = processor(width, snapshot, 4);
      expect(await retries(restored, 3)).toEqual(want);
      for (const p of [live, replayed, restored]) p.close();
    });

  test('refuses a snapshot that holds more receipts than the window', async () => {
    const live = processor(3);
    await committed(live, 3);
    const snapshot = live.snapshot()!;
    expect(commandProcessor(writerOf(4), GEN, { receiptWindow: 3, snapshot })).not.toBeNull();
    expect(commandProcessor(writerOf(4), GEN, { receiptWindow: 2, snapshot })).toBeNull();
    live.close();
  });
});
