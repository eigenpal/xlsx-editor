/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The write and confirm envelopes. Synthetic outcomes only: no worker, processor, journal or
// workbook. Every decoder gets hostile bytes and must answer a fixed fault, never throw.
import { Buffer } from 'node:buffer';
import { describe, expect, test } from 'bun:test';
import type { HistorySelection } from '@xlsx-editor.dev/core/store';
import type { OpenReply } from '../../workbook/protocol';
import {
  CONFIRM_BODY_BYTES,
  CONFIRM_REFUSED_BYTES,
  CONFIRM_REPLY_BYTES,
  WRITE_INPUT_MAX_BYTES,
  WRITE_RECORD_MAX_BYTES,
  WRITE_REPLY_MAX_BYTES,
  WRITE_SELECTION_MAX_BYTES,
  confirmAnswers,
  decodeConfirmBody,
  decodeConfirmReply,
  decodeWriteReply,
  decodeWriteSelection,
  encodeConfirmBody,
  encodeConfirmReply,
  encodeWriteReply,
  isWriteBody,
  writeReplyEquals,
  writeReplyFacts,
  type ConfirmReply,
  type WritePrepareOutcome,
  type WriteReply,
} from '../write';
import { COMMAND_FIELDS, CONFIRM_REFUSALS, PROCESSOR_REFUSALS, STORE_CODES } from '../write-codes';

type WirePrepared = Extract<WritePrepareOutcome, { kind: 'prepared' }>;
const DIGEST = 'ab'.repeat(16) + '0123456789abcdef'.repeat(2);
const MARK = 'MARK-sheet-name';
const SELECTION: HistorySelection = Object.freeze({
  sheet: MARK,
  active: { row: 1, col: 1 },
  anchor: { row: 1, col: 1 },
  focus: { row: 2, col: 3 },
  range: [1, 1, 2, 3] as const,
});
const RECORD = new TextEncoder().encode('{"receipt":"opaque"}');

const receipt = (over: object = {}) => ({
  requestId: 7,
  kind: 'edit' as const,
  baseRevision: 3,
  revision: 4,
  outcome: 'accepted' as const,
  contentDigest: DIGEST,
  ...over,
});
const changed = { parts: 1, cells: 2, rows: 0, effects: 1, wholeWorkbook: false };
const prepared = (over: Partial<WirePrepared> = {}, change: object = {}): WritePrepareOutcome => ({
  kind: 'prepared',
  receipt: receipt(),
  record: RECORD,
  change: { changed, history: 'added', stepRefused: null, selection: SELECTION, ...change },
  ...over,
});
const NOOP = { parts: 0, cells: 0, rows: 0, effects: 0, wholeWorkbook: false };

const encoded = (o: WritePrepareOutcome) => {
  const bytes = encodeWriteReply(o);
  if (bytes === null) throw new Error('encode');
  return bytes;
};
const decoded = (o: WritePrepareOutcome) => decodeWriteReply(encoded(o)) as WriteReply;
const faultOf = (bytes: Uint8Array) => {
  const r = decodeWriteReply(bytes);
  return r.kind === 'fault' ? r.code : r.kind;
};
/** A copy of `bytes` with `edit` applied to a DataView of it. */
const edited = (bytes: Uint8Array, edit: (v: DataView, b: Uint8Array) => void) => {
  const copy = bytes.slice();
  edit(new DataView(copy.buffer), copy);
  return copy;
};

const SUMMARY: OpenReply = Object.freeze({
  revision: 4,
  generation: 0,
  sheets: 2,
  formulaCells: 3,
  workbookStale: false,
  staleSheets: 0,
  calcMode: 'autoNoTable',
  evaluations: 0,
  work: Object.freeze({
    compressedBytes: 3439,
    entries: 8,
    expandedBytes: 6428,
    xmlParts: 8,
    parsedElements: 174,
    cells: 13,
    peakXmlDecodeBytes: 3808,
  }),
});

describe('the write request', () => {
  test('is the raw command bytes, from 1 byte to the input limit', () => {
    expect(isWriteBody(new Uint8Array(1))).toBe(true);
    expect(isWriteBody(new Uint8Array(WRITE_INPUT_MAX_BYTES))).toBe(true);
    expect(isWriteBody(new Uint8Array(0))).toBe(false);
    expect(isWriteBody(new Uint8Array(WRITE_INPUT_MAX_BYTES + 1))).toBe(false);
    expect(isWriteBody('{}')).toBe(false);
    expect(isWriteBody(new Uint16Array(4))).toBe(false);
  });
});

describe('a write reply', () => {
  test('round-trips each outcome exactly, with owned copies of its segments', () => {
    const edit = decoded(prepared());
    expect(edit.kind).toBe('prepared');
    if (edit.kind !== 'prepared') throw new Error('kind');
    expect(edit.receipt).toEqual(receipt());
    expect(edit.change).toEqual({ ...changed, history: 'added', stepRefused: null });
    expect(decodeWriteSelection(edit.selection!)).toEqual(SELECTION);
    expect(edit.record).toEqual(RECORD);
    // The record and the selection do not alias the reply bytes.
    const bytes = encoded(prepared());
    const once = decodeWriteReply(bytes) as Extract<WriteReply, { kind: 'prepared' }>;
    bytes.fill(0);
    expect(once.record).toEqual(RECORD);
    expect(decodeWriteSelection(once.selection!)).toEqual(SELECTION);
    expect(Object.isFrozen(once) && Object.isFrozen(once.receipt)).toBe(true);
    // The same from a `Buffer` view at an offset: its `slice` would return a view of the page.
    const page = Buffer.alloc(bytes.length + 3);
    page.set(encoded(prepared()), 3);
    const fromView = decodeWriteReply(page.subarray(3)) as Extract<
      WriteReply,
      { kind: 'prepared' }
    >;
    page.fill(0);
    expect(fromView.record).toEqual(RECORD);
    expect(decodeWriteSelection(fromView.selection!)).toEqual(SELECTION);
    expect([Buffer.isBuffer(fromView.record), Buffer.isBuffer(fromView.selection)]).toEqual([
      false,
      false,
    ]);

    const rows: [string, WritePrepareOutcome][] = [
      [
        'edit no-op',
        prepared(
          { receipt: receipt({ revision: 3, outcome: 'no-op' }) },
          { changed: NOOP, history: 'unchanged', selection: null }
        ),
      ],
      [
        'undo moved',
        prepared({ receipt: receipt({ kind: 'undo' }) }, { history: 'moved', selection: null }),
      ],
      [
        'redo moved, no content',
        prepared(
          { receipt: receipt({ kind: 'redo', revision: 3, outcome: 'no-op' }) },
          { changed: NOOP, history: 'moved' }
        ),
      ],
      [
        'undo cleared',
        prepared(
          { receipt: receipt({ kind: 'undo', revision: 3, outcome: 'no-op' }) },
          { changed: NOOP, history: 'cleared', stepRefused: 'unknown-sheet', selection: null }
        ),
      ],
      [
        'redo refused on empty stacks',
        prepared(
          { receipt: receipt({ kind: 'redo', revision: 3, outcome: 'no-op' }) },
          { changed: NOOP, history: 'unchanged', stepRefused: 'locked', selection: null }
        ),
      ],
      ['whole workbook', prepared({}, { changed: { ...changed, wholeWorkbook: true } })],
      [
        'largest numbers',
        prepared(
          {
            receipt: receipt({
              requestId: Number.MAX_SAFE_INTEGER,
              baseRevision: Number.MAX_SAFE_INTEGER - 1,
              revision: Number.MAX_SAFE_INTEGER,
            }),
          },
          { changed: { ...changed, cells: Number.MAX_SAFE_INTEGER } }
        ),
      ],
      ['duplicate', { kind: 'duplicate', receipt: receipt() }],
      [
        'stale duplicate',
        {
          kind: 'duplicate',
          receipt: receipt({ kind: 'redo', baseRevision: 1, revision: 1, outcome: 'no-op' }),
        },
      ],
      [
        'store refusal',
        { kind: 'refused', code: 'store-refused', storeCode: 'locked', revision: 9 },
      ],
      ['field refusal', { kind: 'refused', code: 'malformed', field: 'selection', revision: 1 }],
      ['closed', { kind: 'refused', code: 'diverged', revision: 2 }],
    ];
    for (const [name, outcome] of rows) {
      const first = decodeWriteReply(encoded(outcome));
      expect({ name, kind: first.kind }).toEqual({ name, kind: outcome.kind });
      const again = decodeWriteReply(encoded(outcome));
      expect({ name, equal: writeReplyEquals(first as WriteReply, again as WriteReply) }).toEqual({
        name,
        equal: true,
      });
    }
    expect(
      decoded({ kind: 'refused', code: 'malformed', field: 'selection', revision: 1 })
    ).toEqual({
      kind: 'refused',
      code: 'malformed',
      field: 'selection',
      storeCode: null,
      revision: 1,
    });
  });

  test('carries every refusal code, field and store code by its fixed position', () => {
    for (const code of PROCESSOR_REFUSALS) {
      const storeCode = code === 'store-refused' ? 'bad-value' : undefined;
      const r = decoded({
        kind: 'refused',
        code,
        revision: 5,
        ...(storeCode ? { storeCode } : {}),
      });
      expect(r).toEqual({
        kind: 'refused',
        code,
        field: null,
        storeCode: storeCode ?? null,
        revision: 5,
      });
    }
    for (const field of COMMAND_FIELDS)
      expect(decoded({ kind: 'refused', code: 'malformed', field, revision: 5 })).toMatchObject({
        field,
      });
    for (const storeCode of STORE_CODES) {
      expect(
        decoded({ kind: 'refused', code: 'store-refused', storeCode, revision: 5 })
      ).toMatchObject({ storeCode });
      const step = prepared(
        { receipt: receipt({ kind: 'undo', revision: 3, outcome: 'no-op' }) },
        { changed: NOOP, history: 'cleared', stepRefused: storeCode, selection: null }
      );
      expect((decoded(step) as Extract<WriteReply, { kind: 'prepared' }>).change.stepRefused).toBe(
        storeCode
      );
    }
    // The tables are the wire format: no code twice.
    for (const list of [PROCESSOR_REFUSALS, COMMAND_FIELDS, STORE_CODES, CONFIRM_REFUSALS])
      expect(new Set<string>(list).size).toBe(list.length);
    expect(
      Math.max(PROCESSOR_REFUSALS.length, COMMAND_FIELDS.length, STORE_CODES.length)
    ).toBeLessThan(255);
  });

  test('is never encoded from an outcome that breaks the contract', () => {
    const rows: [string, unknown][] = [
      ['no outcome', undefined],
      ['unknown kind', { kind: 'applied', receipt: receipt() }],
      ['accepted without a new revision', prepared({ receipt: receipt({ revision: 3 }) })],
      [
        'no-op with a new revision',
        prepared(
          { receipt: receipt({ outcome: 'no-op' }) },
          { changed: NOOP, history: 'unchanged' }
        ),
      ],
      ['request id 0', prepared({ receipt: receipt({ requestId: 0 }) })],
      ['fractional revision', prepared({ receipt: receipt({ baseRevision: 3.5, revision: 4.5 }) })],
      ['unsafe request id', prepared({ receipt: receipt({ requestId: 2 ** 53 }) })],
      [
        'upper-case digest',
        prepared({ receipt: receipt({ contentDigest: DIGEST.toUpperCase() }) }),
      ],
      ['short digest', prepared({ receipt: receipt({ contentDigest: 'ab' }) })],
      ['unknown command kind', prepared({ receipt: receipt({ kind: 'paste' }) })],
      ['edit that moved history', prepared({}, { history: 'moved' })],
      ['accepted edit with no history entry', prepared({}, { history: 'unchanged' })],
      ['edit with a step refusal', prepared({}, { stepRefused: 'locked' })],
      [
        'undo with no history move',
        prepared({ receipt: receipt({ kind: 'undo' }) }, { history: 'unchanged' }),
      ],
      [
        'accepted undo with a step refusal',
        prepared(
          { receipt: receipt({ kind: 'undo' }) },
          { history: 'cleared', stepRefused: 'locked' }
        ),
      ],
      [
        'cleared without a step refusal',
        prepared(
          { receipt: receipt({ kind: 'undo', revision: 3, outcome: 'no-op' }) },
          { changed: NOOP, history: 'cleared' }
        ),
      ],
      [
        'no-op that changed cells',
        prepared({ receipt: receipt({ revision: 3, outcome: 'no-op' }) }, { history: 'unchanged' }),
      ],
      [
        'no-op for the whole workbook',
        prepared(
          { receipt: receipt({ revision: 3, outcome: 'no-op' }) },
          { changed: { ...NOOP, wholeWorkbook: true }, history: 'unchanged' }
        ),
      ],
      ['negative count', prepared({}, { changed: { ...changed, rows: -1 } })],
      ['unknown history', prepared({}, { history: 'rewound' })],
      [
        'unknown step code',
        prepared(
          { receipt: receipt({ kind: 'undo', revision: 3, outcome: 'no-op' }) },
          { changed: NOOP, history: 'cleared', stepRefused: MARK }
        ),
      ],
      ['empty record', prepared({ record: new Uint8Array(0) })],
      ['record over its limit', prepared({ record: new Uint8Array(WRITE_RECORD_MAX_BYTES + 1) })],
      ['record that is text', prepared({ record: 'x' as never })],
      [
        'selection the history would not keep',
        prepared({}, { selection: { ...SELECTION, active: { row: 9, col: 9 } } }),
      ],
      ['duplicate with no receipt', { kind: 'duplicate', receipt: null }],
      ['duplicate with a bad receipt', { kind: 'duplicate', receipt: receipt({ revision: 9 }) }],
      ['unknown refusal code', { kind: 'refused', code: MARK, revision: 1 }],
      [
        'store code on another refusal',
        { kind: 'refused', code: 'malformed', storeCode: 'locked', revision: 1 },
      ],
      [
        'store refusal without a store code',
        { kind: 'refused', code: 'store-refused', revision: 1 },
      ],
      [
        'unknown store code',
        { kind: 'refused', code: 'store-refused', storeCode: MARK, revision: 1 },
      ],
      ['unknown field', { kind: 'refused', code: 'malformed', field: MARK, revision: 1 }],
      ['refusal at revision 0', { kind: 'refused', code: 'busy', revision: 0 }],
    ];
    for (const [name, outcome] of rows)
      expect({ name, bytes: encodeWriteReply(outcome as WritePrepareOutcome) }).toEqual({
        name,
        bytes: null,
      });
    // The largest record with the largest selection still fits one reply.
    const big = encoded(
      prepared(
        { record: new Uint8Array(WRITE_RECORD_MAX_BYTES).fill(1) },
        { selection: { ...SELECTION, sheet: '\u4e00'.repeat(32_767) } }
      )
    );
    expect(big.length).toBeLessThanOrEqual(WRITE_REPLY_MAX_BYTES);
    // The largest segments with the fixed part stay below the reply limit.
    expect(112 + WRITE_SELECTION_MAX_BYTES + WRITE_RECORD_MAX_BYTES).toBeLessThanOrEqual(
      WRITE_REPLY_MAX_BYTES
    );
    expect(faultOf(big)).toBe('prepared');
  });

  test('refuses hostile bytes with a fixed fault and never throws', () => {
    const good = encoded(prepared());
    const dup = encoded({ kind: 'duplicate', receipt: receipt() });
    const refused = encoded({
      kind: 'refused',
      code: 'store-refused',
      storeCode: 'locked',
      revision: 9,
    });
    const RECEIPT = 8;
    const CHANGE = RECEIPT + 60;
    const SEGMENTS = CHANGE + 36;
    const rows: [string, Uint8Array | unknown, string][] = [
      ['not bytes', 'XWRP', 'type'],
      ['empty', new Uint8Array(0), 'length'],
      ['short header', good.slice(0, 7), 'length'],
      ['magic', edited(good, (v) => v.setUint32(0, 0x58575251)), 'magic'],
      ['version', edited(good, (v) => v.setUint8(4, 2)), 'version'],
      ['reserved header', edited(good, (v) => v.setUint16(6, 1)), 'reserved'],
      ['tag 0', edited(good, (v) => v.setUint8(5, 0)), 'tag'],
      ['tag 4', edited(good, (v) => v.setUint8(5, 4)), 'tag'],
      ['truncated prepared', good.slice(0, SEGMENTS), 'length'],
      ['trailing byte', Uint8Array.from([...good, 0]), 'length'],
      ['missing byte', good.slice(0, -1), 'length'],
      ['request id high word', edited(good, (v) => v.setUint32(RECEIPT, 0x20_0000)), 'receipt'],
      [
        'request id 0',
        edited(good, (v) => (v.setUint32(RECEIPT, 0), v.setUint32(RECEIPT + 4, 0))),
        'receipt',
      ],
      ['revision rule', edited(good, (v) => v.setUint32(RECEIPT + 20, 9)), 'receipt'],
      ['kind 0', edited(good, (v) => v.setUint8(RECEIPT + 24, 0)), 'code'],
      ['kind 4', edited(good, (v) => v.setUint8(RECEIPT + 24, 4)), 'code'],
      ['outcome 3', edited(good, (v) => v.setUint8(RECEIPT + 25, 3)), 'code'],
      [
        'outcome no-op on an accepted revision',
        edited(good, (v) => v.setUint8(RECEIPT + 25, 2)),
        'receipt',
      ],
      ['receipt reserved', edited(good, (v) => v.setUint16(RECEIPT + 26, 1)), 'reserved'],
      ['count high word', edited(good, (v) => v.setUint32(CHANGE, 0x20_0000)), 'number'],
      ['flags', edited(good, (v) => v.setUint8(CHANGE + 32, 2)), 'reserved'],
      ['history 0', edited(good, (v) => v.setUint8(CHANGE + 33, 0)), 'code'],
      ['history 5', edited(good, (v) => v.setUint8(CHANGE + 33, 5)), 'code'],
      ['history disagrees', edited(good, (v) => v.setUint8(CHANGE + 33, 3)), 'change'],
      ['step code outside the list', edited(good, (v) => v.setUint8(CHANGE + 34, 250)), 'code'],
      ['step code on an edit', edited(good, (v) => v.setUint8(CHANGE + 34, 1)), 'change'],
      ['change reserved', edited(good, (v) => v.setUint8(CHANGE + 35, 1)), 'reserved'],
      [
        'selection length over its limit',
        edited(good, (v) => v.setUint32(SEGMENTS, WRITE_SELECTION_MAX_BYTES + 1)),
        'segment',
      ],
      ['record length 0', edited(good, (v) => v.setUint32(SEGMENTS + 4, 0)), 'segment'],
      [
        'record length over its limit',
        edited(good, (v) => v.setUint32(SEGMENTS + 4, WRITE_RECORD_MAX_BYTES + 1)),
        'segment',
      ],
      [
        'lengths that do not sum',
        edited(good, (v) => v.setUint32(SEGMENTS + 4, RECORD.length + 1)),
        'length',
      ],
      [
        'reply over its limit',
        new Uint8Array(WRITE_REPLY_MAX_BYTES + 1).fill(0).map((_, i) => good[i] ?? 0),
        'length',
      ],
      ['duplicate with a tail', Uint8Array.from([...dup, 0]), 'length'],
      ['refusal with a tail', Uint8Array.from([...refused, 0]), 'length'],
      ['refusal code 0', edited(refused, (v) => v.setUint8(8, 0)), 'code'],
      ['refusal code outside the list', edited(refused, (v) => v.setUint8(8, 200)), 'code'],
      ['field outside the list', edited(refused, (v) => v.setUint8(9, 200)), 'code'],
      ['store code outside the list', edited(refused, (v) => v.setUint8(10, 200)), 'code'],
      ['store refusal without a store code', edited(refused, (v) => v.setUint8(10, 0)), 'code'],
      ['store code on another refusal', edited(refused, (v) => v.setUint8(8, 1)), 'code'],
      ['refusal reserved', edited(refused, (v) => v.setUint8(11, 1)), 'reserved'],
      [
        'refusal revision 0',
        edited(refused, (v) => (v.setUint32(12, 0), v.setUint32(16, 0))),
        'number',
      ],
      ['refusal revision high word', edited(refused, (v) => v.setUint32(12, 0x20_0000)), 'number'],
    ];
    for (const [name, bytes, code] of rows)
      expect({ name, code: faultOf(bytes as Uint8Array) as string }).toEqual({ name, code });
    // Every single-byte change of each fixed part answers a reply or a fault, never an error.
    for (const base of [dup, refused, good.slice(0, SEGMENTS + 8)]) {
      const sample = base === dup || base === refused ? base : good;
      for (let i = 0; i < base.length; i += 1)
        for (const value of [0, 1, 0x7f, 0xff]) {
          const r = decodeWriteReply(edited(sample, (_, b) => (b[i] = value)));
          expect(['prepared', 'duplicate', 'refused', 'fault']).toContain(r.kind);
        }
    }
    // A fault names a code only: no input text.
    expect(JSON.stringify(decodeWriteReply(new TextEncoder().encode(MARK)))).not.toContain('MARK');
  });

  test('compares replies field by field and segments byte by byte', () => {
    const a = decoded(prepared());
    const other = (edit: (b: Uint8Array) => void) => {
      const bytes = encoded(prepared());
      edit(bytes);
      return decodeWriteReply(bytes) as WriteReply;
    };
    expect(writeReplyEquals(a, decoded(prepared()))).toBe(true);
    expect(
      writeReplyEquals(
        a,
        other((b) => (b[b.length - 1] ^= 1))
      )
    ).toBe(false);
    expect(writeReplyEquals(a, decoded(prepared({}, { selection: null })))).toBe(false);
    // A record with one more byte, same prefix.
    const longer = decoded(prepared({ record: Uint8Array.from([...RECORD, 1]) }));
    expect(writeReplyEquals(a, longer)).toBe(false);
    expect(writeReplyEquals(longer, a)).toBe(false);
    expect(
      writeReplyEquals(
        a,
        decoded(prepared({ receipt: receipt({ contentDigest: 'cd'.repeat(32) }) }))
      )
    ).toBe(false);
    expect(writeReplyEquals(a, decoded({ kind: 'duplicate', receipt: receipt() }))).toBe(false);
    const r1 = decoded({
      kind: 'refused',
      code: 'store-refused',
      storeCode: 'locked',
      revision: 2,
    });
    expect(
      writeReplyEquals(
        r1,
        decoded({ kind: 'refused', code: 'store-refused', storeCode: 'locked', revision: 2 })
      )
    ).toBe(true);
    expect(
      writeReplyEquals(
        r1,
        decoded({ kind: 'refused', code: 'store-refused', storeCode: 'bad-value', revision: 2 })
      )
    ).toBe(false);
    expect(
      writeReplyEquals(
        r1,
        decoded({ kind: 'refused', code: 'store-refused', storeCode: 'locked', revision: 3 })
      )
    ).toBe(false);
  });

  test('gives diagnostics of codes and counts only, with no identifier or authored text', () => {
    const facts = writeReplyFacts(decoded(prepared()));
    expect(facts).toMatchObject({
      kind: 'prepared',
      command: 'edit',
      outcome: 'accepted',
      history: 'added',
      cells: 2,
      recordBytes: RECORD.length,
    });
    expect(facts.selectionBytes).toBeGreaterThan(0);
    const text = JSON.stringify([
      facts,
      writeReplyFacts(decoded({ kind: 'duplicate', receipt: receipt() })),
      writeReplyFacts(
        decoded({ kind: 'refused', code: 'store-refused', storeCode: 'locked', revision: 9 })
      ),
    ]);
    for (const secret of ['MARK', DIGEST, 'requestId', 'revision', 'opaque'])
      expect(text).not.toContain(secret);
  });
});

describe('the confirm request', () => {
  test('is 24 fixed bytes with the request id and the durable sequence', () => {
    const bytes = encodeConfirmBody({ requestId: 7, sequence: 12 })!;
    expect(bytes.length).toBe(CONFIRM_BODY_BYTES);
    expect(decodeConfirmBody(bytes)).toEqual({ requestId: 7, sequence: 12 });
    const max = { requestId: Number.MAX_SAFE_INTEGER, sequence: Number.MAX_SAFE_INTEGER };
    expect(decodeConfirmBody(encodeConfirmBody(max)!)).toEqual(max);
    for (const bad of [
      { requestId: 0, sequence: 1 },
      { requestId: 1, sequence: 0 },
      { requestId: 1.5, sequence: 1 },
      { requestId: 1, sequence: 2 ** 53 },
      null,
    ])
      expect(encodeConfirmBody(bad as never)).toBeNull();
    for (const bad of [
      bytes.slice(0, 23),
      Uint8Array.from([...bytes, 0]),
      edited(bytes, (v) => v.setUint32(0, 1)),
      edited(bytes, (v) => v.setUint8(4, 9)),
      edited(bytes, (v) => v.setUint8(5, 1)),
      edited(bytes, (v) => v.setUint16(6, 1)),
      edited(bytes, (v) => (v.setUint32(8, 0), v.setUint32(12, 0))),
      edited(bytes, (v) => v.setUint32(16, 0x20_0000)),
      'confirm',
    ])
      expect(decodeConfirmBody(bad as Uint8Array)).toBeNull();
  });
});

describe('the confirm reply', () => {
  const confirmed: ConfirmReply = {
    kind: 'confirmed',
    requestId: 7,
    sequence: 12,
    oldestSequence: 3,
    summary: SUMMARY,
  };

  test('round-trips the committed summary and the oldest retained sequence', () => {
    const bytes = encodeConfirmReply(confirmed)!;
    expect(bytes.length).toBe(CONFIRM_REPLY_BYTES);
    expect(decodeConfirmReply(bytes)).toEqual(confirmed);
    for (const oldestSequence of [null, 1, 12]) {
      const r = { ...confirmed, oldestSequence };
      expect(decodeConfirmReply(encodeConfirmReply(r)!)).toEqual(r);
    }
    for (const code of CONFIRM_REFUSALS) {
      const r: ConfirmReply = { kind: 'refused', code, revision: 4 };
      const out = encodeConfirmReply(r)!;
      expect(out.length).toBe(CONFIRM_REFUSED_BYTES);
      expect(decodeConfirmReply(out)).toEqual(r);
    }
  });

  test('is never encoded from out-of-range values', () => {
    for (const bad of [
      { ...confirmed, oldestSequence: 13 },
      { ...confirmed, oldestSequence: 0 },
      { ...confirmed, requestId: 0 },
      { ...confirmed, sequence: 2 ** 53 },
      { ...confirmed, summary: { ...SUMMARY, evaluations: 1 } },
      { ...confirmed, summary: { ...SUMMARY, revision: 0 } },
      { kind: 'refused', code: MARK, revision: 1 },
      { kind: 'refused', code: 'sequence', revision: 0 },
      { kind: 'other' },
      undefined,
    ])
      expect(encodeConfirmReply(bad as ConfirmReply)).toBeNull();
  });

  test('refuses hostile bytes with a fixed fault', () => {
    const good = encodeConfirmReply(confirmed)!;
    const refused = encodeConfirmReply({ kind: 'refused', code: 'revision', revision: 4 })!;
    const code = (b: unknown) => {
      const r = decodeConfirmReply(b as Uint8Array);
      return r.kind === 'fault' ? r.code : r.kind;
    };
    const rows: [string, unknown, string][] = [
      ['not bytes', 'XCFR', 'type'],
      ['short', good.slice(0, 7), 'length'],
      ['magic', edited(good, (v) => v.setUint32(0, 1)), 'magic'],
      ['version', edited(good, (v) => v.setUint8(4, 0)), 'version'],
      ['tag', edited(good, (v) => v.setUint8(5, 3)), 'tag'],
      ['trailing byte', Uint8Array.from([...good, 0]), 'length'],
      ['missing byte', good.slice(0, -1), 'length'],
      ['request id 0', edited(good, (v) => v.setUint32(12, 0)), 'number'],
      ['oldest above the sequence', edited(good, (v) => v.setUint32(28, 13)), 'number'],
      ['oldest high word', edited(good, (v) => v.setUint32(24, 0x20_0000)), 'number'],
      ['summary with evaluations', edited(good, (v) => v.setUint32(32 + 28, 1)), 'summary'],
      ['summary magic', edited(good, (v) => v.setUint32(32, 0)), 'summary'],
      ['refused with a tail', Uint8Array.from([...refused, 0]), 'length'],
      ['refused code 0', edited(refused, (v) => v.setUint8(8, 0)), 'code'],
      ['refused code outside the list', edited(refused, (v) => v.setUint8(8, 99)), 'code'],
      ['refused reserved', edited(refused, (v) => v.setUint8(9, 1)), 'reserved'],
      ['refused revision 0', edited(refused, (v) => v.setUint32(16, 0)), 'number'],
    ];
    for (const [name, bytes, want] of rows)
      expect({ name, code: code(bytes) as string }).toEqual({ name, code: want });
    for (let i = 0; i < good.length; i += 1)
      for (const value of [0, 0xff]) {
        const r = decodeConfirmReply(edited(good, (_, b) => (b[i] = value)));
        expect(['confirmed', 'refused', 'fault']).toContain(r.kind);
      }
  });

  test('answers the sent confirm only with the same ids and the receipt revision', () => {
    const sent = { requestId: 7, sequence: 12 };
    const held = receipt();
    expect(confirmAnswers(confirmed, sent, held)).toBe(true);
    expect(confirmAnswers({ ...confirmed, requestId: 8 }, sent, held)).toBe(false);
    expect(confirmAnswers({ ...confirmed, sequence: 13 }, sent, held)).toBe(false);
    expect(confirmAnswers({ ...confirmed, summary: { ...SUMMARY, revision: 5 } }, sent, held)).toBe(
      false
    );
    expect(confirmAnswers(confirmed, sent, receipt({ requestId: 8 }))).toBe(false);
    expect(confirmAnswers({ kind: 'refused', code: 'disposed', revision: 4 }, sent, held)).toBe(
      false
    );
  });
});
