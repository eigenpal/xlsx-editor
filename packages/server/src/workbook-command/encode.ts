/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The canonical encoding of commands, receipts, records and receipt snapshots.
 *
 * Each encoder builds a new object in a fixed key order from typed values and gives it to
 * `JSON.stringify`, then to `TextEncoder`. It never serializes an input object. The result is
 * UTF-8 with no byte order mark and no spaces. Numbers use the shortest text that reads back to the
 * same number, and `-0` is written as `0`. Strings are well formed, so the UTF-8 bytes keep every
 * character, a byte order mark and controls too.
 *
 * The command excludes the session generation and the request id, so a retry with the same content
 * has the same bytes and the same digest. It includes the protocol, the kind, the base revision, the
 * operations and both selections.
 */
import type { RangeBox } from '@xlsx-editor.dev/core/store';
import type {
  ClientCellValue,
  ClientCommand,
  ClientOp,
  ClientSelection,
  EditReceipt,
  ReceiptSnapshot,
} from './types';

/** The protocol version of the canonical command. Equal to `COMMAND_PROTOCOL` of the decoder. */
const PROTOCOL = 1;
/** The version of a persisted record and of a receipt snapshot. */
export const RECORD_VERSION = 1;
export const SNAPSHOT_VERSION = 1;

const UTF8 = new TextEncoder();

function value(v: ClientCellValue): object {
  switch (v.type) {
    case 'number':
      // `JSON.stringify` writes `-0` as `0`.
      return { type: v.type, value: v.value };
    case 'string':
    case 'boolean':
      return { type: v.type, value: v.value };
    case 'formula':
      return { type: v.type, text: v.text };
    case 'date':
      return { type: v.type, iso: v.iso };
    case 'empty':
      return { type: v.type };
  }
}

function op(o: ClientOp): object {
  if (o.op === 'clearValues') return { op: o.op, sheet: o.sheet, ref: o.ref };
  return { op: o.op, sheet: o.sheet, ref: o.ref, value: value(o.value) };
}

function box(b: RangeBox): readonly number[] {
  return [b[0], b[1], b[2], b[3]];
}

function selection(s: ClientSelection | null): object | null {
  if (s === null) return null;
  const head = {
    sheet: s.sheet,
    active: { row: s.active.row, col: s.active.col },
    anchor: { row: s.anchor.row, col: s.anchor.col },
    focus: { row: s.focus.row, col: s.focus.col },
    range: box(s.range),
  };
  return s.ranges === undefined
    ? head
    : { ...head, ranges: s.ranges.map(box), activeRange: s.activeRange };
}

function commandObject(c: ClientCommand): object {
  return c.kind === 'edit'
    ? {
        protocol: PROTOCOL,
        kind: c.kind,
        baseRevision: c.baseRevision,
        ops: c.ops.map(op),
        selectionBefore: selection(c.selectionBefore),
        selectionAfter: selection(c.selectionAfter),
      }
    : { protocol: PROTOCOL, kind: c.kind, baseRevision: c.baseRevision };
}

function receiptObject(r: EditReceipt): object {
  return {
    requestId: r.requestId,
    kind: r.kind,
    baseRevision: r.baseRevision,
    revision: r.revision,
    outcome: r.outcome,
    contentDigest: r.contentDigest,
  };
}

/** The canonical command bytes: the digest input. */
export function encodeCommand(c: ClientCommand): Uint8Array {
  return UTF8.encode(JSON.stringify(commandObject(c)));
}

/** The canonical receipt text. */
export function encodeReceipt(r: EditReceipt): Uint8Array {
  return UTF8.encode(JSON.stringify(receiptObject(r)));
}

const RECORD_HEAD = UTF8.encode(`{"record":${RECORD_VERSION},"receipt":`);
const RECORD_MIDDLE = UTF8.encode(',"command":');
const RECORD_TAIL = UTF8.encode('}');

/**
 * The record bytes: `{"record":1,"receipt":{…},"command":{…}}`. The command part is the given
 * canonical bytes, copied once. The caller checks the size against its limit.
 */
export function encodeRecordBytes(receipt: EditReceipt, canonical: Uint8Array): Uint8Array {
  const head = encodeReceipt(receipt);
  const out = new Uint8Array(
    RECORD_HEAD.length + head.length + RECORD_MIDDLE.length + canonical.length + RECORD_TAIL.length
  );
  let at = 0;
  for (const part of [RECORD_HEAD, head, RECORD_MIDDLE, canonical, RECORD_TAIL]) {
    out.set(part, at);
    at += part.length;
  }
  return out;
}

/** The most bytes that a record adds to its command: the largest receipt and the fixed text. */
const OVERHEAD =
  RECORD_HEAD.length +
  RECORD_MIDDLE.length +
  RECORD_TAIL.length +
  encodeReceipt({
    requestId: Number.MAX_SAFE_INTEGER,
    kind: 'redo',
    baseRevision: Number.MAX_SAFE_INTEGER,
    revision: Number.MAX_SAFE_INTEGER,
    outcome: 'accepted',
    contentDigest: '0'.repeat(64),
  } as EditReceipt).length;

export function recordOverheadBytes(): number {
  return OVERHEAD;
}

/** The snapshot bytes: `{"snapshot":1,"revision":…,"lastRequestId":…,"receipts":[…]}`. */
export function encodeSnapshot(s: ReceiptSnapshot): Uint8Array {
  return UTF8.encode(
    JSON.stringify({
      snapshot: SNAPSHOT_VERSION,
      revision: s.revision,
      lastRequestId: s.lastRequestId,
      receipts: s.receipts.map(receiptObject),
    })
  );
}
