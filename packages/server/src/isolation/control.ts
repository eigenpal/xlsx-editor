/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The control channel between the supervisor and the worker entry, version 1
 * (server-workbook-calculation, design section 6: "Keep the supervisor on bounded messages").
 *
 * Each message is one short line of printable ASCII. Only numbers and fixed letters appear: no
 * text, path or identifier from the worker reaches a diagnostic. Workbook data does not use this
 * channel. This module imports nothing, because the worker bundle includes it.
 *
 * Worker to supervisor: `R1` ready, `P<n>` phase, `A` cancellation acknowledged,
 * `D<status>:<value>` done. Supervisor to worker: `G<job>:<attempt>:<mode>` release, `C` cancel,
 * `L` payload link open. `R1` and the release are lines; after the release every message is a
 * control record of the multiplex in `mux.ts`.
 *
 * Resident workers: the supervisor releases with `H<mode>` instead of `G`. The worker reports `K`
 * when its payload takes operations. The supervisor starts one operation with `B<job>:<attempt>`;
 * the worker ends it with `E<status>:<value>`. `C` cancels the current operation and `A`
 * acknowledges it. `P4` and `P5` inside an operation confirm its phase. Before `E` the worker may
 * send `M<bytes>`, its own heap reading: a diagnostic only, never an input to enforcement. `D`
 * still ends the whole worker.
 */

export const CONTROL_VERSION = 1;
/** Longest line in either direction, newline included. */
export const MAX_CONTROL_LINE = 64;
/** Total bytes that a worker may write to its output in one run. */
export const MAX_CONTROL_OUTPUT = 16 * 1024;
/** Highest payload mode. A mode selects a branch of trusted code; it carries no data. */
export const MAX_MODE = 15;

/** Phase numbers that a worker reports after release. */
export const PHASE_LOADED = 3;
export const PHASE_WORKING = 4;
export const PHASE_FINISHING = 5;

export const DONE_OK = 0;
export const DONE_FAILED = 1;
export const DONE_CANCELLED = 2;

export type WorkerMessage =
  | { readonly kind: 'ready'; readonly version: number }
  | { readonly kind: 'phase'; readonly phase: 3 | 4 | 5 }
  | { readonly kind: 'cancel-ack' }
  | { readonly kind: 'done'; readonly status: 0 | 1 | 2; readonly value: number }
  | { readonly kind: 'operations-ready' }
  | { readonly kind: 'operation-end'; readonly status: 0 | 1 | 2; readonly value: number }
  | { readonly kind: 'heap'; readonly bytes: number };

export type SupervisorMessage =
  | {
      readonly kind: 'release';
      readonly job: number;
      readonly attempt: number;
      readonly mode: number;
    }
  | { readonly kind: 'resident'; readonly mode: number }
  | { readonly kind: 'begin'; readonly job: number; readonly attempt: number }
  | { readonly kind: 'cancel' }
  | { readonly kind: 'link' };

const ordinal = (text: string): number | null => {
  if (!/^[1-9]\d{0,15}$/.test(text)) return null;
  const n = Number(text);
  return Number.isSafeInteger(n) ? n : null;
};

export function parseWorkerLine(line: string): WorkerMessage | null {
  if (line === 'R1') return { kind: 'ready', version: 1 };
  if (line === 'A') return { kind: 'cancel-ack' };
  if (line === 'K') return { kind: 'operations-ready' };
  if (line === 'P3' || line === 'P4' || line === 'P5')
    return { kind: 'phase', phase: Number(line[1]) as 3 | 4 | 5 };
  const h = /^M(0|[1-9]\d{0,15})$/.exec(line);
  if (h) {
    const bytes = Number(h[1]);
    return Number.isSafeInteger(bytes) ? { kind: 'heap', bytes } : null;
  }
  const d = /^([DE])([012]):(0|[1-9]\d{0,15})$/.exec(line);
  if (d) {
    const value = Number(d[3]);
    if (!Number.isSafeInteger(value)) return null;
    const status = Number(d[2]) as 0 | 1 | 2;
    return d[1] === 'D'
      ? { kind: 'done', status, value }
      : { kind: 'operation-end', status, value };
  }
  return null;
}

export function parseSupervisorLine(line: string): SupervisorMessage | null {
  if (line === 'C') return { kind: 'cancel' };
  if (line === 'L') return { kind: 'link' };
  const h = /^H(0|[1-9]\d?)$/.exec(line);
  if (h) return Number(h[1]) <= MAX_MODE ? { kind: 'resident', mode: Number(h[1]) } : null;
  const b = /^B(\d{1,16}):(\d{1,16})$/.exec(line);
  if (b) {
    const job = ordinal(b[1]);
    const attempt = ordinal(b[2]);
    return job === null || attempt === null ? null : { kind: 'begin', job, attempt };
  }
  const g = /^G(\d{1,16}):(\d{1,16}):(\d{1,2})$/.exec(line);
  if (!g) return null;
  const job = ordinal(g[1]);
  const attempt = ordinal(g[2]);
  const mode = Number(g[3]);
  if (job === null || attempt === null || !/^(0|[1-9]\d?)$/.test(g[3]) || mode > MAX_MODE)
    return null;
  return { kind: 'release', job, attempt, mode };
}

export function formatWorkerMessage(m: WorkerMessage): string {
  switch (m.kind) {
    case 'ready':
      return `R${m.version}\n`;
    case 'phase':
      return `P${m.phase}\n`;
    case 'cancel-ack':
      return 'A\n';
    case 'done':
      return `D${m.status}:${m.value}\n`;
    case 'operations-ready':
      return 'K\n';
    case 'operation-end':
      return `E${m.status}:${m.value}\n`;
    case 'heap':
      return `M${m.bytes}\n`;
  }
}

export function formatSupervisorMessage(m: SupervisorMessage): string {
  if (m.kind === 'cancel') return 'C\n';
  if (m.kind === 'link') return 'L\n';
  if (m.kind === 'resident') return `H${m.mode}\n`;
  if (m.kind === 'begin') return `B${m.job}:${m.attempt}\n`;
  return `G${m.job}:${m.attempt}:${m.mode}\n`;
}

export type DecodeViolation =
  'line-too-long' | 'output-too-large' | 'byte-not-allowed' | 'message-unknown';

/**
 * Splits a byte stream into lines under fixed caps. After the first violation it accepts nothing
 * more, so a hostile writer cannot make the reader allocate past the caps.
 */
export class LineDecoder<M> {
  readonly #parse: (line: string) => M | null;
  readonly #maxLine: number;
  readonly #maxTotal: number;
  #line = '';
  #total = 0;
  #violation: DecodeViolation | null = null;

  constructor(
    parse: (line: string) => M | null,
    maxLine = MAX_CONTROL_LINE,
    maxTotal = MAX_CONTROL_OUTPUT
  ) {
    this.#parse = parse;
    this.#maxLine = maxLine;
    this.#maxTotal = maxTotal;
  }

  get violation(): DecodeViolation | null {
    return this.#violation;
  }
  get totalBytes(): number {
    return this.#total;
  }

  /** Decode one chunk. Returns the complete messages in it, or stops at the first violation. */
  push(chunk: Uint8Array): readonly M[] {
    if (this.#violation) return [];
    const out: M[] = [];
    if (this.#total + chunk.length > this.#maxTotal) {
      this.#violation = 'output-too-large';
      return out;
    }
    this.#total += chunk.length;
    for (let i = 0; i < chunk.length; i++) {
      const b = chunk[i];
      if (b === 0x0a) {
        const m = this.#parse(this.#line);
        this.#line = '';
        if (m === null) {
          this.#violation = 'message-unknown';
          return out;
        }
        out.push(m);
        continue;
      }
      if (b < 0x20 || b > 0x7e) {
        this.#violation = 'byte-not-allowed';
        return out;
      }
      if (this.#line.length + 2 > this.#maxLine) {
        this.#violation = 'line-too-long';
        return out;
      }
      this.#line += String.fromCharCode(b);
    }
    return out;
  }
}
