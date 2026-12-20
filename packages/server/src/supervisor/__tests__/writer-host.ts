/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * An in-process host for editable sessions (server task 2.3): the real supervisor in `editable`
 * format, the production writer handlers (`open`, `view`, `write`, `confirm`) inside the normal
 * capsule of the fake executor, the real runner, transport, admission, residency, journal,
 * command processor and writer, and a memory region store with one fault control. Only small
 * synthetic workbooks from the fixture builder; no external input.
 *
 * Command bytes for `supervisor.write` (usable from any test):
 *
 *   import { editCommand, undoCommand, redoCommand } from './writer-host';
 *   const bytes = editCommand({ generation, requestId: 1, baseRevision: 1, cells: [['B2', 4]] });
 *   const undo = undoCommand({ generation, requestId: 2, baseRevision: 2 });
 *
 * `generation` is `supervisor.open(...).value.writerGeneration` (32 lowercase hex digits). The
 * bytes are the exact raw command protocol of `workbook-command/decode.ts` (protocol 1): one
 * `setCellValue` op per cell, all on one sheet. A number becomes `{type:'number'}`, a string
 * `{type:'string'}`, a boolean `{type:'boolean'}`, `null` `{type:'empty'}`. The helper builds the
 * object in a fixed key order and encodes it as UTF-8 JSON; it validates nothing, so a test can
 * also build a malformed command with `rawCommand`.
 */
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { layoutFor } from '../../residency/region-store';
import { createManualClock, type ManualClock } from '../../transport/clock';
import { type WriterHandlers, writerHandlers } from '../../workbook-writer/handlers';
import type { ViewCell, ViewPage, ViewQuery, WorkbookInput } from '../../workbook/protocol';
import type { CapsuleHandlers } from '../capsule';
import type { SupervisorLimitsInput } from '../limits';
import { type SupervisorOptions, WorkbookSupervisor } from '../supervisor';
import type { SupervisorEvent } from '../telemetry';
import type { WriteRequest } from '../writer-types';
import { FakeExecutor, MemoryStore, TINY, recordingSink, type WorkerScript } from './fakes';

/** The whole grid: every listed cell of a sheet. */
export const AREA_ALL = Object.freeze({ r0: 0, c0: 0, r1: 1_048_575, c1: 16_383 });

const KiB = 1024;
/** The residency I/O chunk, and so the journal chunk and the open stream base frame bound. */
export const WRITER_CHUNK = KiB;

/**
 * Limits that hold a small workbook and its journal in the 64 KiB test store: two 16 KiB active
 * regions, four 7 KiB idle regions (the whole journal must fit one), a 4 KiB save slot, 1 KiB I/O.
 * The job channel holds the open stream; the edit channel holds the largest write reply
 * (`WRITE_REPLY_MAX_BYTES`, 512 KiB, the admission edit bound per session).
 */
export const WRITER_LIMITS: SupervisorLimitsInput = (() => {
  const t = TINY.transport ?? {};
  return {
    ...TINY,
    residency: {
      ...TINY.residency,
      activeStorageBytes: 16 * KiB,
      idleStorageBytes: 7 * KiB,
      saveSlotBytes: 4 * KiB,
      ioChunkBytes: WRITER_CHUNK,
      totalStorageBytes: 64 * KiB,
    },
    transport: {
      ...t,
      maxPageBytes: KiB,
      channels: {
        ...(t.channels as object),
        job: { pageBytes: KiB, windowPages: 2, maxBodyBytes: 64 * KiB },
        edit: { pageBytes: KiB, windowPages: 1, maxBodyBytes: 512 * KiB },
      },
    } as SupervisorLimitsInput['transport'],
  };
})();

/** A session key of the host. */
export interface WriterKey {
  readonly tenant: number;
  readonly workbook: number;
  readonly session: number;
}

export const WRITER_KEY: WriterKey = Object.freeze({ tenant: 7, workbook: 70, session: 701 });

/** The synthetic workbook of these tests: sheet `S` with A1 = 1 and B2 = 2. */
export const writerBook = (): Uint8Array =>
  buildXlsx({
    sheets: [{ name: 'S', rows: row(1, [c('A1', 1)]) + row(2, [c('B2', 2)]) }],
  });

/** A memory region store whose next sync can fail once (`failNextSync`). */
export class FaultRegionStore extends MemoryStore {
  failNextSync = false;
  syncs = 0;
  override async sync(): Promise<void> {
    this.syncs++;
    if (this.failNextSync) {
      this.failNextSync = false;
      throw new Error('injected sync failure');
    }
    return super.sync();
  }
}

export interface WriterHostOptions {
  readonly limits?: SupervisorLimitsInput;
  /** Worker scripts, in launch order. */
  readonly scripts?: readonly WorkerScript[];
  readonly handoff?: SupervisorOptions['handoff'];
}

export type WriterHost = ReturnType<typeof writerHost>;

/** One supervisor over the fake executor with the production writer handlers. */
export function writerHost(options: WriterHostOptions = {}) {
  const limits = options.limits ?? WRITER_LIMITS;
  const clock: ManualClock = createManualClock(1_000);
  /** The writer handlers of each worker, in launch order. */
  const workers: WriterHandlers[] = [];
  const handlers = (): CapsuleHandlers => {
    const w = writerHandlers({
      maxInputBytes: 64 * KiB,
      maxPageBytes: 4 * KiB,
      maxChunkBytes: WRITER_CHUNK,
    });
    workers.push(w);
    return { open: w.open, view: w.view, write: w.write, confirm: w.confirm, save: w.save };
  };
  const exec = new FakeExecutor(clock, handlers, limits);
  exec.scripts.push(...(options.scripts ?? []));
  const store = new FaultRegionStore(layoutFor(exec.limits.residency));
  const events: SupervisorEvent[] = [];
  const created = WorkbookSupervisor.create({
    executor: exec,
    store,
    clock,
    limits,
    sessionFormat: 'editable',
    handoff: options.handoff ?? (async () => ({ kind: 'handed-off' })),
    onEvent: (event) => events.push(event),
  });
  if (!created.ok) throw new Error(`supervisor: ${created.reason}`);
  const supervisor = created.value;

  /** Moves the clock in 50 ms steps and delivers every queued link byte after each step. */
  async function advance(ms: number): Promise<void> {
    for (let left = ms; left > 0; left -= 50) {
      clock.advance(Math.min(50, left));
      await exec.flush();
    }
  }
  /** Waits for `promise` while the clock moves, at most 5 s of test time. */
  async function settle<T>(promise: Promise<T>): Promise<T> {
    let done = false;
    void promise.then(
      () => (done = true),
      () => (done = true)
    );
    for (let i = 0; i < 100 && !done; i++) await advance(50);
    return promise;
  }
  let request = 0;
  /** The next transport request number of this host (views and writes share it). */
  const nextRequest = () => ++request;

  return {
    clock,
    exec,
    store,
    supervisor,
    events,
    workers,
    advance,
    settle,
    nextRequest,
    /** Opens a session: with `bytes` a new one, without them a restore or a recovery. */
    open(bytes?: Uint8Array, key: WriterKey = WRITER_KEY) {
      return settle(
        supervisor.open(bytes === undefined ? { ...key } : { ...key, input: input(bytes) })
      );
    },
    /** Reads the first page of the whole sheet `sheet` at `revision`. */
    async view(revision: number, key: WriterKey = WRITER_KEY, maxCells = 64) {
      const out = recordingSink();
      const pages: ViewPage[] = [];
      const query: ViewQuery = {
        revision,
        generation: 0,
        sheet: 0,
        area: AREA_ALL,
        maxCells,
        after: null,
      };
      const sent = supervisor.submit({
        kind: 'view',
        ...key,
        request: nextRequest(),
        revision,
        query,
        sink: { ...out.sink, view: (page) => pages.push(page) },
      });
      for (let i = 0; i < 40 && out.ended.length === 0; i++) await advance(50);
      return { sent, ended: out.ended[0], page: pages[0] };
    },
    /** Sends one write through `supervisor.write`, with a new transport request number. */
    write(bytes: Uint8Array, generation: string, extra: Partial<WriteRequest> = {}) {
      return settle(
        supervisor.write({
          ...WRITER_KEY,
          request: nextRequest(),
          generation,
          bytes,
          signal: new AbortController().signal,
          checkExecution: () => true,
          checkCommit: () => true,
          ...extra,
        })
      );
    },
  };
}

/** The upload of `bytes` in 700-byte chunks. */
export function input(bytes: Uint8Array): WorkbookInput {
  return {
    declaredBytes: bytes.length,
    chunks: (async function* () {
      for (let at = 0; at < bytes.length; at += 700) yield bytes.slice(at, at + 700);
    })(),
  };
}

/** The stored numbers of a page by A1 reference, for example `{ A1: 1, B2: 4 }`. */
export function cellsOf(page: ViewPage | undefined): Record<string, unknown> {
  if (page === undefined || !page.ok) return { refused: page?.ok === false ? page.refusal : null };
  const out: Record<string, unknown> = {};
  for (const cell of page.cells as readonly ViewCell[]) {
    const ref = `${String.fromCharCode(65 + cell.col)}${cell.row + 1}`;
    out[ref] = 'value' in cell.value ? cell.value.value : cell.value.kind;
  }
  return out;
}

// ---- Command bytes ------------------------------------------------------------------------------

export type CellValue = number | string | boolean | null;

const valueOf = (v: CellValue) =>
  v === null
    ? { type: 'empty' }
    : typeof v === 'number'
      ? { type: 'number', value: v }
      : typeof v === 'string'
        ? { type: 'string', value: v }
        : { type: 'boolean', value: v };

/** The exact UTF-8 JSON of any command object, for malformed and edge cases. */
export const rawCommand = (command: object): Uint8Array =>
  new TextEncoder().encode(JSON.stringify(command));

/** An edit of one or more cells of one sheet (default `S`). */
export function editCommand(c: {
  readonly generation: string;
  readonly requestId: number;
  readonly baseRevision: number;
  readonly cells: readonly (readonly [string, CellValue])[];
  readonly sheet?: string;
}): Uint8Array {
  return rawCommand({
    protocol: 1,
    generation: c.generation,
    requestId: c.requestId,
    baseRevision: c.baseRevision,
    kind: 'edit',
    ops: c.cells.map(([ref, v]) => ({
      op: 'setCellValue',
      sheet: c.sheet ?? 'S',
      ref,
      value: valueOf(v),
    })),
  });
}

const step =
  (kind: 'undo' | 'redo') =>
  (c: { readonly generation: string; readonly requestId: number; readonly baseRevision: number }) =>
    rawCommand({
      protocol: 1,
      generation: c.generation,
      requestId: c.requestId,
      baseRevision: c.baseRevision,
      kind,
    });

export const undoCommand = step('undo');
export const redoCommand = step('redo');
