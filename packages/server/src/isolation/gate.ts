/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The worker entry (server-workbook-calculation, design section 6: "Apply a hard process-group
 * memory limit and CPU quota before accepting bytes").
 *
 * It runs inside the worker container only, as a bundled ESM file. It announces `R1` and then
 * accepts exactly one release line. It loads no other code and reads no other input before the
 * release, and the supervisor sends the release only after it has verified the worker group from
 * outside. After release it loads the trusted payload bundle beside this file, and stdio carries
 * the records of `mux.ts`. The payload gets a byte link for its transport. The link carries data
 * only after the supervisor opens it with `L`.
 *
 * Exit codes: 0 done, 1 payload failure, 2 protocol violation, 3 gate timeout, 4 input closed
 * before release, 5 input closed after release.
 */
import type { ByteLink, ByteLinkHandlers } from './byte-link';
import {
  DONE_CANCELLED,
  DONE_FAILED,
  DONE_OK,
  MAX_CONTROL_LINE,
  PHASE_FINISHING,
  PHASE_LOADED,
  PHASE_WORKING,
  type WorkerMessage,
  formatWorkerMessage,
  parseSupervisorLine,
} from './control';
import { MUX_END, MuxDecoder, muxControl, muxData, muxRecord } from './mux';
import { createGateMeter } from './gate-meter';

/**
 * The test-only meter switch. A bundle defines it as `true` or `false` at build time, and a
 * normal build folds it to `false` and removes the meter code. Unbundled source sees it as
 * undefined, so the meter stays off.
 */
declare const __XLSX_TEST_METER__: boolean | undefined;
// Each use writes the guard out in full: the bundler folds only the literal expression, not a
// variable that holds it.

/** Time to wait for the release before the worker exits by itself. */
export const GATE_TIMEOUT_MS = 30_000;
/** Time to finish after the supervisor closes the input. */
export const CLOSE_GRACE_MS = 250;
/** Control bytes that the supervisor may send in one run. */
export const MAX_INPUT_CONTROL_BYTES = 4096;
/**
 * Link bytes held before the payload starts its link, or before the supervisor opens it. The
 * transport sends only small control frames before it grants credit, so a larger amount is a
 * protocol violation.
 */
export const MAX_PENDING_LINK_BYTES = 64 * 1024;

/** What a payload receives. It reports progress only through these members. */
export interface PayloadControl {
  readonly job: number;
  readonly attempt: number;
  readonly mode: number;
  readonly signal: AbortSignal;
  /** Confirm that the payload works or finishes. */
  phase(phase: typeof PHASE_WORKING | typeof PHASE_FINISHING): void;
  /** The byte link to the supervisor transport. Data flows after the supervisor opens it. */
  readonly link: ByteLink;
  /**
   * Resident mode only: take operations, one at a time. Call it once. Returns false in single-job
   * mode or on a second call. The supervisor learns that the worker is ready from this call.
   */
  operations(handler: OperationHandler): boolean;
  /** `true` when the supervisor released this worker as a resident worker. */
  readonly resident: boolean;
  /**
   * Test builds only: report a meter record of the current operation. Kinds: 1 start, 2 work,
   * 3 complete, 4 refused, 5 cancel, 6 fail. `value` is work units for kind 2 and 0 otherwise.
   * The gate adds the time; the supervisor adds the operation. Returns false when the record was
   * dropped. A normal build has no such member.
   */
  readonly meter?: (kind: 1 | 2 | 3 | 4 | 5 | 6, value: number) => boolean;
}

/** One operation of a resident worker. `signal` aborts on cancellation or worker shutdown. */
export interface OperationRequest {
  readonly job: number;
  readonly attempt: number;
  readonly signal: AbortSignal;
  /** Confirm that the operation works or finishes. Ignored after the operation ended. */
  phase(phase: typeof PHASE_WORKING | typeof PHASE_FINISHING): void;
}

/** Resolves with a non-negative safe integer. */
export type OperationHandler = (op: OperationRequest) => Promise<number>;

/** A payload module exports `run`, which resolves with a non-negative safe integer. */
export interface PayloadModule {
  run(control: PayloadControl): Promise<number>;
}

/** The process effects of the gate, so a test can run it without a process. */
export interface GateIo {
  /** Write bytes to the supervisor. Returns false when the caller should wait for drain. */
  write(bytes: Uint8Array, done?: () => void): boolean;
  onDrain(listener: () => void): void;
  onInput(listener: (chunk: Uint8Array) => void): void;
  onInputEnd(listener: () => void): void;
  pauseInput(): void;
  exit(code: number): void;
  setTimer(ms: number, fn: () => void): { cancel(): void };
  load(): Promise<PayloadModule>;
  /**
   * The heap in use of this process, in bytes, or `null` when unavailable. The supervisor keeps
   * it as a diagnostic only: it never lowers or replaces a reading taken from outside.
   */
  heapBytes?(): number | null;
}

const ascii = (text: string): Uint8Array => {
  const out = new Uint8Array(text.length);
  for (let i = 0; i < text.length; i++) out[i] = text.charCodeAt(i);
  return out;
};

export function runGate(io: GateIo): void {
  const abort = new AbortController();
  let released = false;
  let finished = false;
  let line = '';
  let mux: MuxDecoder | null = null;

  const stop = (code: number): void => {
    if (finished) return;
    finished = true;
    link.fail();
    io.pauseInput();
    io.exit(code);
  };
  const send = (m: WorkerMessage, done?: () => void): void => {
    if (finished) return;
    const text = formatWorkerMessage(m);
    // Before release only `R1` is a line. After release every message is a control record.
    io.write(released ? muxControl(text.slice(0, -1)) : ascii(text), done);
  };

  // The worker side of the payload link.
  const link = (() => {
    let handlers: ByteLinkHandlers | null = null;
    let open = false;
    let live = true;
    let endSent = false;
    let endPending = false;
    let peerEnded = false;
    let pendingInBytes = 0;
    const pendingIn: Uint8Array[] = [];
    const pendingOut: { chunks: Uint8Array[]; written: () => void }[] = [];
    let pendingOutBytes = 0;
    const sendEnd = (): void => {
      if (endSent || finished) return;
      endSent = true;
      io.write(muxRecord(MUX_END));
    };
    const writeNow = (chunks: readonly Uint8Array[], written: () => void): boolean => {
      const records = chunks.flatMap((c) => muxData(c));
      if (records.length === 0) {
        written();
        return true;
      }
      let ready = true;
      records.forEach((r, i) => {
        ready = io.write(r, i === records.length - 1 ? written : undefined) && ready;
      });
      return ready;
    };
    const api: ByteLink = {
      start(next) {
        if (handlers !== null) throw new Error('A byte link starts once.');
        handlers = next;
        for (const chunk of pendingIn.splice(0)) if (live) next.data(chunk);
        pendingInBytes = 0;
        if (peerEnded && live) next.end();
      },
      write(chunks, written) {
        if (!live || endSent || endPending || finished) return false;
        if (open) return writeNow(chunks, written);
        const size = chunks.reduce((n, c) => n + c.length, 0);
        if (pendingOutBytes + size > MAX_PENDING_LINK_BYTES) {
          stop(2);
          return false;
        }
        pendingOutBytes += size;
        pendingOut.push({ chunks: chunks.map((c) => c.slice()), written });
        return false;
      },
      end() {
        if (!live) return;
        live = false;
        if (open) sendEnd();
        else endPending = true;
      },
      destroy() {
        if (!live && endSent) return;
        live = false;
        pendingOut.length = 0;
        if (open) sendEnd();
        else endPending = true;
      },
    };
    return {
      api,
      /** The supervisor opened the link. Returns false on a second `L`. */
      opened(): boolean {
        if (open) return false;
        open = true;
        for (const p of pendingOut.splice(0)) writeNow(p.chunks, p.written);
        pendingOutBytes = 0;
        if (endPending) sendEnd();
        else if (live) handlers?.drain();
        return true;
      },
      data(fragment: Uint8Array): boolean {
        if (!open || peerEnded) return false;
        if (!live) return true;
        if (handlers !== null) {
          handlers.data(fragment);
          return true;
        }
        if (pendingInBytes + fragment.length > MAX_PENDING_LINK_BYTES) return false;
        pendingInBytes += fragment.length;
        pendingIn.push(fragment.slice());
        return true;
      },
      peerEnd(): boolean {
        if (!open || peerEnded) return false;
        peerEnded = true;
        if (live) handlers?.end();
        return true;
      },
      drained(): void {
        if (open && live && !endSent) handlers?.drain();
      },
      fail(): void {
        if (live) {
          live = false;
          handlers?.error();
        }
      },
    };
  })();
  io.onDrain(() => link.drained());

  // Folded at build time: a normal build keeps none of the meter code below.
  const meter =
    typeof __XLSX_TEST_METER__ !== 'undefined' && __XLSX_TEST_METER__ === true
      ? createGateMeter({
          now: () => performance.now(),
          send: (line) => {
            if (!finished) io.write(muxControl(line));
          },
        })
      : null;

  const timer = io.setTimer(GATE_TIMEOUT_MS, () => stop(3));
  let resident = false;
  let handler: OperationHandler | null = null;
  let active: AbortController | null = null;

  const runOperation = (job: number, attempt: number): boolean => {
    if (!resident || handler === null || active !== null) return false;
    const op = new AbortController();
    active = op;
    if (
      typeof __XLSX_TEST_METER__ !== 'undefined' &&
      __XLSX_TEST_METER__ === true &&
      meter !== null
    )
      meter.begin();
    const end = (status: 0 | 1 | 2, value: number): void => {
      if (active !== op || finished) return;
      active = null;
      if (
        typeof __XLSX_TEST_METER__ !== 'undefined' &&
        __XLSX_TEST_METER__ === true &&
        meter !== null
      )
        meter.end();
      let heap: number | null = null;
      try {
        heap = io.heapBytes?.() ?? null;
      } catch {
        heap = null;
      }
      if (heap !== null && Number.isSafeInteger(heap) && heap >= 0)
        send({ kind: 'heap', bytes: heap });
      send({ kind: 'operation-end', status, value });
    };
    const request: OperationRequest = {
      job,
      attempt,
      signal: op.signal,
      phase: (p) => {
        if (active === op && !finished && (p === PHASE_WORKING || p === PHASE_FINISHING))
          send({ kind: 'phase', phase: p });
      },
    };
    let pending: Promise<number>;
    try {
      pending = Promise.resolve(handler(request));
    } catch {
      pending = Promise.reject(new Error('operation'));
    }
    pending.then(
      (value) => {
        if (op.signal.aborted) return end(DONE_CANCELLED, 0);
        const good = typeof value === 'number' && Number.isSafeInteger(value) && value >= 0;
        end(good ? DONE_OK : DONE_FAILED, good ? value : 0);
      },
      () => end(op.signal.aborted ? DONE_CANCELLED : DONE_FAILED, 0)
    );
    return true;
  };
  abort.signal.addEventListener('abort', () => active?.abort());

  const start = (job: number, attempt: number, mode: number): void => {
    released = true;
    timer.cancel();
    io.load().then(
      (mod) => {
        if (finished) return;
        if (typeof mod?.run !== 'function') {
          send({ kind: 'done', status: DONE_FAILED, value: 0 }, () => stop(1));
          return;
        }
        send({ kind: 'phase', phase: PHASE_LOADED });
        const control: PayloadControl = {
          job,
          attempt,
          mode,
          signal: abort.signal,
          link: link.api,
          resident,
          ...(typeof __XLSX_TEST_METER__ !== 'undefined' &&
          __XLSX_TEST_METER__ === true &&
          meter !== null
            ? { meter: (kind: 1 | 2 | 3 | 4 | 5 | 6, value: number) => meter.record(kind, value) }
            : {}),
          operations: (next) => {
            if (!resident || handler !== null || finished || typeof next !== 'function')
              return false;
            handler = next;
            send({ kind: 'operations-ready' });
            return true;
          },
          phase: (p) => {
            if (!finished && (p === PHASE_WORKING || p === PHASE_FINISHING))
              send({ kind: 'phase', phase: p });
          },
        };
        let pending: Promise<number>;
        try {
          pending = Promise.resolve(mod.run(control));
        } catch {
          pending = Promise.reject(new Error('payload'));
        }
        pending.then(
          (value) => {
            if (finished) return;
            if (abort.signal.aborted)
              return send({ kind: 'done', status: DONE_CANCELLED, value: 0 }, () => stop(0));
            const good = typeof value === 'number' && Number.isSafeInteger(value) && value >= 0;
            send(
              { kind: 'done', status: good ? DONE_OK : DONE_FAILED, value: good ? value : 0 },
              () => stop(good ? 0 : 1)
            );
          },
          () => {
            if (finished) return;
            const status = abort.signal.aborted ? DONE_CANCELLED : DONE_FAILED;
            send({ kind: 'done', status, value: 0 }, () => stop(status === DONE_CANCELLED ? 0 : 1));
          }
        );
      },
      () => send({ kind: 'done', status: DONE_FAILED, value: 0 }, () => stop(1))
    );
  };

  const afterRelease = new MuxDecoder(
    {
      control: (text) => {
        const m = parseSupervisorLine(text);
        if (m === null || m.kind === 'release' || m.kind === 'resident') return false;
        if (m.kind === 'link') return link.opened();
        if (m.kind === 'begin') return runOperation(m.job, m.attempt);
        if (resident) {
          // Cancel the current operation. A cancel that crosses the end of its operation is still
          // acknowledged, so the supervisor can match every `C` with one `A`.
          active?.abort();
          send({ kind: 'cancel-ack' });
          return true;
        }
        if (!abort.signal.aborted) {
          abort.abort();
          send({ kind: 'cancel-ack' });
        }
        return true;
      },
      data: (fragment) => link.data(fragment),
      end: () => link.peerEnd(),
    },
    MAX_INPUT_CONTROL_BYTES
  );

  io.onInput((chunk) => {
    if (finished) return;
    if (mux !== null) {
      mux.push(chunk);
      if (mux.violation) stop(2);
      return;
    }
    // Before release: one line of at most MAX_CONTROL_LINE bytes, and it must be the release.
    for (let i = 0; i < chunk.length; i++) {
      const b = chunk[i];
      if (b !== 0x0a) {
        if (b < 0x20 || b > 0x7e || line.length + 2 > MAX_CONTROL_LINE) return stop(2);
        line += String.fromCharCode(b);
        continue;
      }
      const m = parseSupervisorLine(line);
      if (m === null || (m.kind !== 'release' && m.kind !== 'resident')) return stop(2);
      mux = afterRelease;
      if (m.kind === 'resident') {
        resident = true;
        start(0, 0, m.mode);
      } else {
        start(m.job, m.attempt, m.mode);
      }
      const rest = chunk.subarray(i + 1);
      if (rest.length > 0) {
        mux.push(rest);
        if (mux.violation) stop(2);
      }
      return;
    }
  });
  io.onInputEnd(() => {
    if (finished) return;
    if (!released) return stop(4);
    abort.abort();
    link.fail();
    io.setTimer(CLOSE_GRACE_MS, () => stop(5));
  });
  send({ kind: 'ready', version: 1 });
}

/** The real process effects. Used by the bundled entry only. */
export function processGateIo(payloadUrl: URL): GateIo {
  return {
    write: (bytes, done) => process.stdout.write(bytes, done ? () => done() : undefined),
    onDrain: (listener) => {
      process.stdout.on('drain', listener);
    },
    onInput: (listener) => {
      process.stdin.on('data', (chunk: Uint8Array) => listener(chunk));
    },
    onInputEnd: (listener) => {
      process.stdin.on('end', listener);
      process.stdin.on('error', listener);
    },
    pauseInput: () => {
      process.stdin.pause();
    },
    exit: (code) => process.exit(code),
    setTimer: (ms, fn) => {
      const t = setTimeout(fn, ms);
      return { cancel: () => clearTimeout(t) };
    },
    load: () => import(payloadUrl.href) as Promise<PayloadModule>,
    heapBytes: () => process.memoryUsage().heapUsed,
  };
}
