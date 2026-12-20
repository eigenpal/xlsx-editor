// The worker-side operation meter (`openspec/changes/server-workbook-calculation/diagnostics.md`,
// "Correlation without authority" and "Account for each boundary"; task 8.1). Test-side only. It
// imports nothing, so a trusted test payload bundle can include it.
//
// A meter keeps fixed-size records of the operations of one worker clock domain: start, work
// done, the end that the payload saw, and a count of the records it had to drop. Each record has
// five numbers: kind, operation, attempt, time and value.
// - The time is the meter's own clock in whole microseconds: `performance.now` of the worker
//   process. It is comparable only inside that process, never with another worker or the
//   supervisor.
// - The value is the work units of a `work` record, the dropped records of a `dropped` record,
//   and 0 for every other kind. A 0 is measured. A missing record is unavailable, never 0.
//
// Bounds. The table is allocated once. `record` never allocates for a record, throws or waits.
// - At most `capacity` records (at most 4,096) for the whole meter.
// - At most `perOperation` records (at most 64) for one operation, one of them reserved for its
//   `dropped` record. Past either cap the record is dropped and counted.
// - At most `openOperations` operations (at most 64) open at once.
// - A time that goes back drops the record.
//
// `encodeWorkerImage` gives a fixed layout of little-endian float64 values: a header (magic,
// version, count, dropped) and `count` records of five values. `decodeWorkerImage` copies a
// bounded, validated image and refuses the whole image on any invalid value.

export const METER_KINDS = Object.freeze({
  start: 1,
  work: 2,
  complete: 3,
  refused: 4,
  cancel: 5,
  fail: 6,
  dropped: 7,
} as const);
export type MeterKind = (typeof METER_KINDS)[keyof typeof METER_KINDS];

/** The kinds that end an operation. */
const END_KINDS: ReadonlySet<number> = new Set([3, 4, 5, 6]);

export const METER_LIMITS = Object.freeze({
  capacity: 4096,
  perOperation: 64,
  openOperations: 64,
});

const MAGIC = 0x574d31; // 'WM1'
const VERSION = 1;
const HEADER = 4;
const FIELDS = 5;
const BYTES = 8;

/** The largest image of `capacity` records, in bytes. */
export const imageBytes = (capacity: number): number => (HEADER + capacity * FIELDS) * BYTES;

export interface WorkerMeterStats {
  readonly kept: number;
  readonly dropped: number;
  readonly open: number;
}

export interface WorkerMeter {
  /** Records one event of an operation. False when it was dropped. Never throws. */
  record(kind: MeterKind, operation: number, attempt: number, value?: number): boolean;
  stats(): WorkerMeterStats;
  /** The fixed-layout image of every kept record. */
  encode(): Uint8Array;
}

export interface WorkerMeterOptions {
  readonly capacity?: number;
  readonly perOperation?: number;
  /** The local clock in milliseconds. Defaults to `performance.now`. */
  readonly clock?: () => number;
}

const isCount = (v: unknown): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v >= 0;
const isOrdinal = (v: unknown): v is number => isCount(v) && v > 0;

function bounded(value: number | undefined, cap: number, floor: number, what: string): number {
  if (value === undefined) return cap;
  if (!Number.isSafeInteger(value) || value < floor || value > cap)
    throw new TypeError(`${what} is outside ${floor} to ${cap}`);
  return value;
}

export function createWorkerMeter(options: WorkerMeterOptions = {}): WorkerMeter {
  const capacity = bounded(options.capacity, METER_LIMITS.capacity, 2, 'capacity');
  const perOperation = bounded(options.perOperation, METER_LIMITS.perOperation, 2, 'perOperation');
  const clock = options.clock ?? (() => performance.now());
  const table = new Float64Array(capacity * FIELDS);
  // Open operations: records kept and dropped so far. A fixed number of slots, reused.
  const openOp = new Float64Array(METER_LIMITS.openOperations);
  const openKept = new Float64Array(METER_LIMITS.openOperations);
  const openDropped = new Float64Array(METER_LIMITS.openOperations);
  let open = 0;
  let count = 0;
  let dropped = 0;
  let last = 0;

  const slotOf = (operation: number): number => {
    for (let i = 0; i < open; i++) if (openOp[i] === operation) return i;
    return -1;
  };
  const close = (slot: number): void => {
    open -= 1;
    openOp[slot] = openOp[open]!;
    openKept[slot] = openKept[open]!;
    openDropped[slot] = openDropped[open]!;
  };
  const now = (): number | null => {
    let t: unknown;
    try {
      t = clock();
    } catch {
      return null;
    }
    if (typeof t !== 'number' || !Number.isFinite(t) || t < 0) return null;
    const micros = Math.floor(t * 1000);
    if (!Number.isSafeInteger(micros) || micros < last) return null;
    return micros;
  };
  const put = (kind: number, operation: number, attempt: number, t: number, value: number) => {
    const at = count * FIELDS;
    table[at] = kind;
    table[at + 1] = operation;
    table[at + 2] = attempt;
    table[at + 3] = t;
    table[at + 4] = value;
    count += 1;
    last = t;
  };

  return {
    record(kind, operation, attempt, value = 0) {
      if (!isOrdinal(operation) || !isOrdinal(attempt) || !isCount(value)) {
        dropped += 1;
        return false;
      }
      if (
        kind === METER_KINDS.dropped ||
        !(kind >= 1 && kind <= 6) ||
        (kind !== 2 && value !== 0)
      ) {
        dropped += 1;
        return false;
      }
      let slot = slotOf(operation);
      if (kind === METER_KINDS.start) {
        if (slot !== -1 || open >= METER_LIMITS.openOperations) {
          dropped += 1;
          return false;
        }
        slot = open;
        openOp[slot] = operation;
        openKept[slot] = 0;
        openDropped[slot] = 0;
        open += 1;
      } else if (slot === -1) {
        dropped += 1;
        return false;
      }
      const end = END_KINDS.has(kind);
      const t = now();
      // One slot of each operation stays reserved for its `dropped` record.
      const room = count < capacity - 1 && openKept[slot]! < perOperation - 1;
      if (t === null || !room) {
        dropped += 1;
        openDropped[slot] = openDropped[slot]! + 1;
        if (end) {
          if (t !== null && count < capacity)
            put(METER_KINDS.dropped, operation, attempt, t, openDropped[slot]!);
          close(slot);
        }
        return false;
      }
      put(kind, operation, attempt, t, value);
      openKept[slot] = openKept[slot]! + 1;
      if (end) {
        if (openDropped[slot]! > 0 && count < capacity)
          put(METER_KINDS.dropped, operation, attempt, t, openDropped[slot]!);
        close(slot);
      }
      return true;
    },
    stats: () => Object.freeze({ kept: count, dropped, open }),
    encode() {
      const out = new Float64Array(HEADER + count * FIELDS);
      out[0] = MAGIC;
      out[1] = VERSION;
      out[2] = count;
      out[3] = dropped;
      out.set(table.subarray(0, count * FIELDS), HEADER);
      // Float64Array is little-endian on every supported platform; the decoder checks it.
      return new Uint8Array(out.buffer);
    },
  };
}

export interface WorkerRecord {
  readonly kind: MeterKind;
  readonly operation: number;
  readonly attempt: number;
  /** Microseconds on the worker's own clock. */
  readonly tMicros: number;
  readonly value: number;
}

export type DecodedImage =
  | { readonly ok: true; readonly records: readonly WorkerRecord[]; readonly dropped: number }
  | { readonly ok: false; readonly reason: 'size' | 'header' | 'field' | 'order' };

/**
 * The field rule of one worker record, for an image and for a single record: a kind from 1 to 7,
 * ordinals for the operation and attempt, a count for the time, and a value only on a `work`
 * record (any count) or a `dropped` record (at least 1). Every other kind carries a measured 0.
 */
export function validWorkerRecord(
  kind: unknown,
  operation: unknown,
  attempt: unknown,
  tMicros: unknown,
  value: unknown
): boolean {
  if (!Number.isInteger(kind) || (kind as number) < 1 || (kind as number) > 7) return false;
  if (!isOrdinal(operation) || !isOrdinal(attempt) || !isCount(tMicros) || !isCount(value))
    return false;
  if (kind === METER_KINDS.dropped) return value > 0;
  return kind === METER_KINDS.work || value === 0;
}

/** Copies a bounded, validated image. Any invalid value refuses the whole image. */
export function decodeWorkerImage(
  bytes: unknown,
  maxRecords: number = METER_LIMITS.capacity
): DecodedImage {
  if (!(bytes instanceof Uint8Array)) return { ok: false, reason: 'size' };
  const length = bytes.byteLength;
  if (length < HEADER * BYTES || length % (FIELDS * BYTES) !== (HEADER * BYTES) % (FIELDS * BYTES))
    return { ok: false, reason: 'size' };
  if (length > imageBytes(maxRecords)) return { ok: false, reason: 'size' };
  const view = new DataView(bytes.buffer, bytes.byteOffset, length);
  const at = (i: number): number => view.getFloat64(i * BYTES, true);
  const count = at(2);
  const dropped = at(3);
  if (at(0) !== MAGIC || at(1) !== VERSION || !isCount(count) || !isCount(dropped))
    return { ok: false, reason: 'header' };
  if (length !== imageBytes(count)) return { ok: false, reason: 'size' };
  const records: WorkerRecord[] = [];
  let last = 0;
  for (let r = 0; r < count; r++) {
    const base = HEADER + r * FIELDS;
    const kind = at(base);
    const operation = at(base + 1);
    const attempt = at(base + 2);
    const tMicros = at(base + 3);
    const value = at(base + 4);
    if (!validWorkerRecord(kind, operation, attempt, tMicros, value))
      return { ok: false, reason: 'field' };
    if (tMicros < last) return { ok: false, reason: 'order' };
    last = tMicros;
    records.push(Object.freeze({ kind: kind as MeterKind, operation, attempt, tMicros, value }));
  }
  return { ok: true, records: Object.freeze(records), dropped };
}
