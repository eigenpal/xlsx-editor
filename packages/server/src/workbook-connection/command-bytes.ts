/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The raw command bytes of one client command, as the command decoder of the writer takes them
 * (`workbook-command/decode.ts`): protocol 1, the session generation, the request id, the base
 * revision, the kind and, for an edit, its operations and the selections that are present.
 *
 * The bytes come only from a checked copy (`readCommand`), in a fixed key order, so equal content
 * gives equal bytes: a retry of the same request sends the same bytes, and the writer answers it
 * from its receipt window. The bridge never decides what a command means: the writer decodes and
 * refuses it. A cell write is `x:c` (`CT_Cell`, ECMA-376 Part 1, 18.3.1.4). `receiptOf` checks
 * that the writer's receipt answers the same request.
 */
import type {
  BridgeBox,
  BridgeCellInput,
  BridgeCommand,
  BridgeReceipt,
  BridgeSelection,
} from './contract';
import type { BridgeWireReceipt } from './ports';

/** The protocol version of a client command: the decoder's `COMMAND_PROTOCOL`. */
export const COMMAND_PROTOCOL = 1;

const UTF8 = new TextEncoder();

function value(v: BridgeCellInput): object {
  switch (v.type) {
    case 'number':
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

const box = (b: BridgeBox): readonly number[] => [b[0], b[1], b[2], b[3]];

function selection(s: BridgeSelection): object {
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

/**
 * The bytes, or `null` when they pass `maxBytes`. A missing selection is left out: the decoder
 * takes an absent key, not a `null`, for a client command.
 */
export function commandBytes(
  generation: string,
  requestId: number,
  baseRevision: number,
  command: BridgeCommand,
  maxBytes: number
): Uint8Array | null {
  const head = { protocol: COMMAND_PROTOCOL, generation, requestId, baseRevision };
  let body: object;
  if (command.kind === 'edit') {
    const edit: Record<string, unknown> = {
      ...head,
      kind: command.kind,
      ops: command.ops.map((o) =>
        o.op === 'clearValues'
          ? { op: o.op, sheet: o.sheet, ref: o.ref }
          : {
              op: o.op,
              sheet: o.sheet,
              ref: o.ref,
              value: value(o.value),
            }
      ),
    };
    if (command.selectionBefore !== null) edit.selectionBefore = selection(command.selectionBefore);
    if (command.selectionAfter !== null) edit.selectionAfter = selection(command.selectionAfter);
    body = edit;
  } else body = { ...head, kind: command.kind };
  const bytes = UTF8.encode(JSON.stringify(body));
  return bytes.byteLength > maxBytes ? null : bytes;
}

const DIGEST = /^[0-9a-f]{64}$/;

/**
 * The checked receipt of the writer's answer to the request `id` on the base `base`, or null when
 * the answer belongs to another request or is not a receipt: an accepted edit moves the revision
 * by one, a no-op keeps it.
 */
export function receiptOf(r: BridgeWireReceipt, id: number, base: number): BridgeReceipt | null {
  if (r === null || typeof r !== 'object') return null;
  const { requestId, baseRevision, revision, outcome, contentDigest } = r;
  if (requestId !== id || baseRevision !== base) return null;
  if (!Number.isSafeInteger(revision) || revision < 0 || revision > 0xffff_ffff) return null;
  if (
    outcome === 'accepted'
      ? revision !== baseRevision + 1
      : outcome !== 'no-op' || revision !== baseRevision
  )
    return null;
  if (typeof contentDigest !== 'string' || !DIGEST.test(contentDigest)) return null;
  return Object.freeze({ requestId, baseRevision, revision, outcome, contentDigest });
}
