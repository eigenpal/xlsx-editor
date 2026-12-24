/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The message contract of a connected editor session, as the host bridge sees it (server task
 * 5.1). These types repeat the shapes of the core editor connection (`editor/connection/types.ts`
 * of the core package) structurally, so neither side imports the other at run time. A type test
 * keeps the two equal (`__tests__/contract.test.ts`).
 *
 * The typed refusal of a view (`ViewRefusedMessage`), the optional `reason` of a calculation
 * message and the run of a page acknowledgement are part of both contracts.
 *
 * A client message crosses a trust boundary. `readClientMessage` reads own fields only, checks
 * each type and bound, and refuses the whole message (`null`) on any fault, never repairing it.
 * Its work is bounded by the caps below, never by a number that the message states.
 */

// ---- Shared shapes ----------------------------------------------------------------------------

/** A cell value of a typed write: the core `CellInput`. */
export type BridgeCellInput =
  | { readonly type: 'number'; readonly value: number }
  | { readonly type: 'string'; readonly value: string }
  | { readonly type: 'boolean'; readonly value: boolean }
  | { readonly type: 'formula'; readonly text: string }
  | { readonly type: 'date'; readonly iso: string }
  | { readonly type: 'empty' };

/** `top, left, bottom, right`, 0-based: the core `RangeBox`. */
export type BridgeBox = readonly [top: number, left: number, bottom: number, right: number];

/** The core `HistorySelection`. */
export interface BridgeSelection {
  readonly sheet: string;
  readonly range: BridgeBox;
  readonly active: { readonly row: number; readonly col: number };
  readonly anchor: { readonly row: number; readonly col: number };
  readonly focus: { readonly row: number; readonly col: number };
  readonly ranges?: readonly BridgeBox[];
  readonly activeRange?: number;
}

/** Write one cell or clear the contents of a rectangle. ECMA-376 Part 1, 18.3.1.4
 * (x:c, CT_Cell), 18.18.7 (ST_CellRef) and 18.18.62 (ST_Ref). */
export type BridgeOp =
  | {
      readonly op: 'setCellValue';
      readonly sheet: string;
      readonly ref: string;
      readonly value: BridgeCellInput;
    }
  | { readonly op: 'clearValues'; readonly sheet: string; readonly ref: string };

export type BridgeCommand =
  | {
      readonly kind: 'edit';
      readonly ops: readonly BridgeOp[];
      readonly selectionBefore: BridgeSelection | null;
      readonly selectionAfter: BridgeSelection | null;
    }
  | { readonly kind: 'undo' | 'redo' };

export interface BridgeRange {
  readonly top: number;
  readonly left: number;
  readonly bottom: number;
  readonly right: number;
}

export interface BridgeReceipt {
  readonly requestId: number;
  readonly baseRevision: number;
  readonly revision: number;
  readonly outcome: 'accepted' | 'no-op';
  readonly contentDigest: string;
}

export type BridgeInvalidation =
  | { readonly scope: 'workbook' }
  | {
      readonly scope: 'ranges';
      readonly ranges: readonly { readonly sheet: string; readonly range: BridgeRange }[];
    };

export type BridgeCalculationState =
  | 'stored'
  | 'stale'
  | 'queued'
  | 'calculating'
  | 'current'
  | 'unsupported'
  | 'cancelled'
  | 'failed';

export type BridgeRefusalCode =
  | 'malformed'
  | 'too-large'
  | 'unsupported-operation'
  | 'internal-operation'
  | 'mixed-sheets'
  | 'too-many-ranges'
  | 'stale-generation'
  | 'request-gap'
  | 'request-reused'
  | 'request-expired'
  | 'stale-revision'
  | 'busy'
  | 'closed'
  | 'store-refused'
  | 'forbidden';

export interface BridgeCell {
  readonly row: number;
  readonly col: number;
  readonly text: string;
  /** A proven scalar in plain text. Without the tag the host supplies display text. */
  readonly valueKind?: 'number' | 'string' | 'boolean' | 'error' | 'date' | 'none';
  readonly state: 'stored' | 'stale' | 'current' | 'error';
}

// ---- Messages from the client -----------------------------------------------------------------

export interface HelloMessage {
  readonly kind: 'hello';
  readonly generation: string | null;
  readonly lastRequestId: number;
  /** This client accepts the `text-conversion` reason on published results. */
  readonly textConversion?: true;
}

export interface CommandMessage {
  readonly kind: 'command';
  readonly generation: string;
  readonly requestId: number;
  readonly baseRevision: number;
  readonly command: BridgeCommand;
}

export interface ViewMessage {
  readonly kind: 'view';
  readonly generation: string;
  readonly revision: number;
  readonly viewId: number;
  readonly sheet: string;
  readonly range: BridgeRange;
  readonly credit: number;
}

export interface PageAckMessage {
  readonly kind: 'page-ack';
  readonly generation: string;
  readonly viewId: number;
  /** The run of the page: an acknowledgement of an older run releases no credit. */
  readonly runId: number;
  readonly sequence: number;
}

export interface CalculateMessage {
  readonly kind: 'calculate';
  readonly generation: string;
  readonly revision: number;
  readonly scope:
    { readonly kind: 'workbook' } | { readonly kind: 'sheet'; readonly sheet: string };
}

export interface ReleaseViewMessage {
  readonly kind: 'release-view';
  readonly generation: string;
  readonly viewId: number;
}

export type BridgeClientMessage =
  | HelloMessage
  | CommandMessage
  | ViewMessage
  | PageAckMessage
  | CalculateMessage
  | ReleaseViewMessage;

// ---- Messages to the client -------------------------------------------------------------------

export interface OpenedMessage {
  readonly kind: 'opened';
  readonly generation: string;
  readonly revision: number;
  readonly lastRequestId: number;
  readonly oldestRequestId: number;
  readonly receipts: readonly BridgeReceipt[];
  readonly calculation: BridgeCalculationState;
  /** The reason of that state, as the last calculation message carried it. */
  readonly calculationReason?: CalculationReason;
}

export interface ReceiptMessage {
  readonly kind: 'receipt';
  readonly generation: string;
  readonly receipt: BridgeReceipt;
  readonly duplicate: boolean;
  readonly invalidation: BridgeInvalidation;
}

export interface RefusedMessage {
  readonly kind: 'refused';
  readonly generation: string;
  readonly requestId: number;
  readonly code: BridgeRefusalCode;
  readonly revision: number;
}

export interface InvalidatedMessage {
  readonly kind: 'invalidated';
  readonly generation: string;
  readonly revision: number;
  readonly invalidation: BridgeInvalidation;
}

/** A reason for a failed run or a run that published only some results. */
export type CalculationReason = 'forbidden' | 'busy' | 'limits' | 'unavailable' | 'text-conversion';

export interface CalculationMessage {
  readonly kind: 'calculation';
  readonly generation: string;
  readonly revision: number;
  readonly runId: number;
  readonly state: BridgeCalculationState;
  readonly reason?: CalculationReason;
}

export interface PageMessage {
  readonly kind: 'page';
  readonly generation: string;
  readonly revision: number;
  /** The latest run that the bridge announced for `revision`, or 0 for none. */
  readonly runId: number;
  readonly viewId: number;
  readonly sequence: number;
  readonly last: boolean;
  readonly bytes: number;
  readonly cells: readonly BridgeCell[];
}

export interface DeniedMessage {
  readonly kind: 'denied';
  readonly code: 'unauthorized' | 'revoked' | 'expired';
}

/** Why a view gives no pages. */
export type ViewRefusalCode =
  'unknown-sheet' | 'too-large' | 'forbidden' | 'unavailable' | 'closed';

/** A typed refusal of one view: the view gives no more pages. */
export interface ViewRefusedMessage {
  readonly kind: 'view-refused';
  readonly generation: string;
  readonly viewId: number;
  readonly revision: number;
  readonly code: ViewRefusalCode;
}

export type BridgeHostMessage =
  | OpenedMessage
  | ReceiptMessage
  | RefusedMessage
  | InvalidatedMessage
  | CalculationMessage
  | PageMessage
  | DeniedMessage
  | ViewRefusedMessage;

// ---- Bounds -----------------------------------------------------------------------------------

/** The longest generation, as the command decoder takes it (`maxGenerationLength`). */
export const MAX_GENERATION_LENGTH = 64;
/** The longest sheet name that a command may name: the stored bound of the store. */
export const MAX_SHEET_NAME = 32_767;
/** The longest cell reference text (`ST_CellRef`, ECMA-376 Part 1, 18.18.7): `XFD1048576`. */
export const MAX_REF_LENGTH = 10;
/** The longest cell text, in UTF-16 code units: the command decoder's `MAX_CELL_TEXT`. */
export const MAX_CELL_TEXT = 32_767;
/** The longest formula and date text that the bridge copies. The store checks it again. */
export const MAX_FORMULA_TEXT = 8_192;
const MAX_ISO_TEXT = 64;
/** The most ranges of a selection: the history's own bound. */
export const MAX_SELECTION_RANGES = 64;
/** The most operations of one edit: the command decoder's `maxOps`. */
export const MAX_OPS = 1_024;
/** The largest credit that a view may give: four outstanding pages per session (design section 6). */
export const MAX_CREDIT = 4;
const MAX_ROW = 1_048_575;
const MAX_COL = 16_383;

// ---- Reading a client message ------------------------------------------------------------------

type Fields = Readonly<Record<string, unknown>>;

const isRecord = (v: unknown): v is Fields =>
  typeof v === 'object' && v !== null && !Array.isArray(v);
/** An own data field, so neither a prototype nor a getter supplies a value. */
function own(o: Fields, key: string): unknown {
  const d = Object.getOwnPropertyDescriptor(o, key);
  return d !== undefined && 'value' in d ? d.value : undefined;
}
const isCount = (v: unknown, max = Number.MAX_SAFE_INTEGER): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v >= 0 && v <= max;
const isText = (v: unknown, max: number): v is string =>
  typeof v === 'string' && v.length > 0 && v.length <= max;

function isGeneration(v: unknown): v is string {
  if (!isText(v, MAX_GENERATION_LENGTH)) return false;
  for (let i = 0; i < v.length; i += 1) {
    const unit = v.charCodeAt(i);
    if (unit < 0x21 || unit > 0x7e) return false;
  }
  return true;
}

function range(v: unknown): BridgeRange | null {
  if (!isRecord(v)) return null;
  const top = own(v, 'top');
  const left = own(v, 'left');
  const bottom = own(v, 'bottom');
  const right = own(v, 'right');
  if (!isCount(top, MAX_ROW) || !isCount(bottom, MAX_ROW) || top > bottom) return null;
  if (!isCount(left, MAX_COL) || !isCount(right, MAX_COL) || left > right) return null;
  return Object.freeze({ top, left, bottom, right });
}

/** A copy of a command with a running size, refused past `budget` UTF-16 code units. */
class Copier {
  #left: number;
  constructor(budget: number) {
    this.#left = budget;
  }
  get over(): boolean {
    return this.#left < 0;
  }
  charge(units: number): void {
    this.#left -= units;
  }
  text(v: unknown, max: number, empty = false): string | null {
    if (typeof v !== 'string' || v.length > max || (!empty && v.length === 0)) return null;
    this.#left -= v.length + 2;
    return v;
  }
}

function cellOf(v: unknown): { readonly row: number; readonly col: number } | null {
  if (!isRecord(v)) return null;
  const row = own(v, 'row');
  const col = own(v, 'col');
  return isCount(row, MAX_ROW) && isCount(col, MAX_COL) ? Object.freeze({ row, col }) : null;
}

function boxOf(v: unknown): BridgeBox | null {
  if (!Array.isArray(v) || v.length !== 4) return null;
  const [top, left, bottom, right] = [0, 1, 2, 3].map((i) =>
    own(v as unknown as Fields, String(i))
  );
  if (!isCount(top, MAX_ROW) || !isCount(bottom, MAX_ROW) || top > bottom) return null;
  if (!isCount(left, MAX_COL) || !isCount(right, MAX_COL) || left > right) return null;
  return Object.freeze([top, left, bottom, right] as const);
}

function selectionOf(v: unknown, copy: Copier): BridgeSelection | null | undefined {
  if (v === null) return null;
  if (!isRecord(v)) return undefined;
  const sheet = copy.text(own(v, 'sheet'), MAX_SHEET_NAME);
  const box = boxOf(own(v, 'range'));
  const active = cellOf(own(v, 'active'));
  const anchor = cellOf(own(v, 'anchor'));
  const focus = cellOf(own(v, 'focus'));
  if (sheet === null || !box || !active || !anchor || !focus) return undefined;
  const list = own(v, 'ranges');
  const index = own(v, 'activeRange');
  copy.charge(64);
  if (list === undefined && index === undefined)
    return Object.freeze({ sheet, range: box, active, anchor, focus });
  if (!Array.isArray(list) || list.length > MAX_SELECTION_RANGES || !isCount(index, list.length))
    return undefined;
  const ranges: BridgeBox[] = [];
  for (let i = 0; i < list.length; i += 1) {
    const b = boxOf(own(list as unknown as Fields, String(i)));
    if (!b) return undefined;
    ranges.push(b);
  }
  copy.charge(ranges.length * 24);
  return Object.freeze({
    sheet,
    range: box,
    active,
    anchor,
    focus,
    ranges: Object.freeze(ranges),
    activeRange: index,
  });
}

function valueOf(v: unknown, copy: Copier): BridgeCellInput | null {
  if (!isRecord(v)) return null;
  const type = own(v, 'type');
  copy.charge(24);
  switch (type) {
    case 'number': {
      const value = own(v, 'value');
      return typeof value === 'number' && Number.isFinite(value)
        ? Object.freeze({ type, value })
        : null;
    }
    case 'string': {
      const value = copy.text(own(v, 'value'), MAX_CELL_TEXT, true);
      return value === null ? null : Object.freeze({ type, value });
    }
    case 'boolean': {
      const value = own(v, 'value');
      return typeof value === 'boolean' ? Object.freeze({ type, value }) : null;
    }
    case 'formula': {
      const text = copy.text(own(v, 'text'), MAX_FORMULA_TEXT, true);
      return text === null ? null : Object.freeze({ type, text });
    }
    case 'date': {
      const iso = copy.text(own(v, 'iso'), MAX_ISO_TEXT);
      return iso === null ? null : Object.freeze({ type, iso });
    }
    case 'empty':
      return Object.freeze({ type });
    default:
      return null;
  }
}

/**
 * A checked copy of a command, `'too-large'` when it passes `budget` code units, or `null` when a
 * field is out of its type or bound.
 */
export function readCommand(v: unknown, budget: number): BridgeCommand | 'too-large' | null {
  if (!isRecord(v)) return null;
  const kind = own(v, 'kind');
  if (kind === 'undo' || kind === 'redo') return Object.freeze({ kind });
  if (kind !== 'edit') return null;
  const list = own(v, 'ops');
  if (!Array.isArray(list)) return null;
  if (list.length > MAX_OPS) return 'too-large';
  const copy = new Copier(budget);
  const ops: BridgeOp[] = [];
  for (let i = 0; i < list.length; i += 1) {
    const o = own(list as unknown as Fields, String(i));
    if (!isRecord(o)) return null;
    const op = own(o, 'op');
    if (op !== 'setCellValue' && op !== 'clearValues') return null;
    const sheet = copy.text(own(o, 'sheet'), MAX_SHEET_NAME);
    const ref = copy.text(
      own(o, 'ref'),
      op === 'clearValues' ? MAX_REF_LENGTH * 2 + 1 : MAX_REF_LENGTH
    );
    if (sheet === null || ref === null) return null;
    copy.charge(40);
    if (copy.over) return 'too-large';
    if (op === 'clearValues') {
      if (Object.hasOwn(o, 'value')) return null;
      ops.push(Object.freeze({ op, sheet, ref }));
    } else {
      const value = valueOf(own(o, 'value'), copy);
      if (value === null) return null;
      ops.push(Object.freeze({ op, sheet, ref, value }));
    }
  }
  const selectionBefore = selectionOf(own(v, 'selectionBefore'), copy);
  const selectionAfter = selectionOf(own(v, 'selectionAfter'), copy);
  if (selectionBefore === undefined || selectionAfter === undefined) return null;
  if (copy.over) return 'too-large';
  return Object.freeze({ kind, ops: Object.freeze(ops), selectionBefore, selectionAfter });
}

/** What `readClientMessage` found. A command that is too large keeps its request id. */
export type ReadMessage =
  | { readonly ok: true; readonly message: BridgeClientMessage }
  | {
      readonly ok: false;
      readonly code: 'malformed' | 'too-large';
      /** The generation and request id of a command whose envelope is valid, else absent. */
      readonly command?: { readonly generation: string; readonly requestId: number };
    };

/**
 * The message as a typed client message. A command with a valid envelope but a faulty body is
 * reported with its request id, so the bridge can refuse it as a definite refusal.
 */
export function readClientMessage(raw: unknown, commandBudget: number): ReadMessage {
  const bad = { ok: false, code: 'malformed' } as const;
  if (!isRecord(raw)) return bad;
  const kind = own(raw, 'kind');
  const generation = own(raw, 'generation');
  if (kind === 'hello') {
    const lastRequestId = own(raw, 'lastRequestId');
    if ((generation !== null && !isGeneration(generation)) || !isCount(lastRequestId)) return bad;
    const textConversion = own(raw, 'textConversion');
    if (textConversion !== undefined && textConversion !== true) return bad;
    return {
      ok: true,
      message: Object.freeze({
        kind,
        generation,
        lastRequestId,
        ...(textConversion ? { textConversion } : {}),
      }),
    };
  }
  if (!isGeneration(generation)) return bad;
  switch (kind) {
    case 'command': {
      const requestId = own(raw, 'requestId');
      const baseRevision = own(raw, 'baseRevision');
      if (!isCount(requestId) || requestId < 1 || !isCount(baseRevision)) return bad;
      const command = readCommand(own(raw, 'command'), commandBudget);
      if (command === null || command === 'too-large')
        return {
          ok: false,
          code: command === null ? 'malformed' : 'too-large',
          command: Object.freeze({ generation, requestId }),
        };
      return {
        ok: true,
        message: Object.freeze({ kind, generation, requestId, baseRevision, command }),
      };
    }
    case 'view': {
      const revision = own(raw, 'revision');
      const viewId = own(raw, 'viewId');
      const sheet = own(raw, 'sheet');
      const credit = own(raw, 'credit');
      const r = range(own(raw, 'range'));
      if (!isCount(revision) || !isCount(viewId) || viewId < 1 || !r) return bad;
      if (!isText(sheet, MAX_SHEET_NAME) || !isCount(credit) || credit < 1) return bad;
      return {
        ok: true,
        message: Object.freeze({ kind, generation, revision, viewId, sheet, range: r, credit }),
      };
    }
    case 'page-ack': {
      const viewId = own(raw, 'viewId');
      const runId = own(raw, 'runId');
      const sequence = own(raw, 'sequence');
      if (!isCount(viewId) || viewId < 1 || !isCount(runId) || !isCount(sequence)) return bad;
      return { ok: true, message: Object.freeze({ kind, generation, viewId, runId, sequence }) };
    }
    case 'calculate': {
      const revision = own(raw, 'revision');
      const scope = own(raw, 'scope');
      if (!isCount(revision) || !isRecord(scope)) return bad;
      const scopeKind = own(scope, 'kind');
      if (scopeKind === 'workbook')
        return {
          ok: true,
          message: Object.freeze({
            kind,
            generation,
            revision,
            scope: Object.freeze({ kind: scopeKind }),
          }),
        };
      const sheet = own(scope, 'sheet');
      if (scopeKind !== 'sheet' || !isText(sheet, MAX_SHEET_NAME)) return bad;
      return {
        ok: true,
        message: Object.freeze({
          kind,
          generation,
          revision,
          scope: Object.freeze({ kind: scopeKind, sheet }),
        }),
      };
    }
    case 'release-view': {
      const viewId = own(raw, 'viewId');
      if (!isCount(viewId) || viewId < 1) return bad;
      return { ok: true, message: Object.freeze({ kind, generation, viewId }) };
    }
    default:
      return bad;
  }
}
