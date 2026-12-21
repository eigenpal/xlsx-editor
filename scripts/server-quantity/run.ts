// The manual quantity study (server-workbook-calculation tasks 3.7 and 8.3;
// `openspec/changes/workbook-pro-modules/acceptance.md`, case `quantity.manual`; work check
// `quantity.manual`). Development-only. Nothing here starts a run: a caller gives the parts of one
// case, as `liveWriterParts(config, id)` in `scripts/server-writer/study-run.ts` makes them, and
// owns the envelope, the executor, the store and every cleanup of the case.
//
// `runQuantity` composes the production supervisor of editable sessions once, through the parts,
// with their own limits, and drives one session through the supervisor API only:
//
// 1. Check the input against the fixture, before any composition.
// 2. Open the input. The open evaluates nothing, and the page shows the stored values.
// 3. One explicit manual calculation: three evaluations, because no proof exists yet.
// 4. Edit B2 from 2 to 4, and send the same command again: one receipt and one duplicate.
// 5. The page shows the stored totals as stale, and the old result generation is refused.
// 6. One explicit manual calculation: exactly two evaluations (D2 and D4), D3 reused.
// 7. A second explicit calculation of the same revision: zero evaluations, three results reused,
//    the same result sequence and writer generation. Then a second read with no calculation.
// 8. Save: the copy names current calculated values. Undo, calculate, and read 10, 21, 31.
// 9. Redo, calculate and read 20, 21, 41. Close the session.
// 10. Open the copy as a new session: zero evaluations, stored 20, 21, 41. Close the copy.
//
// The `recover` variant loses the worker after the edit is durable (`CaseParts.loseWorker`, the
// production loss gate of the `recover` case), waits until the supervisor retires it, and opens the
// session again: residency activates it from its checkpoint and journal (`mode: 'recover'`), with
// the same revision and writer generation. The same command again gets the same receipt as a
// duplicate. The page shows the stored totals as stale, and the first calculation of the new worker
// is cold: no proof survives a lost worker, so it evaluates D2, D3 and D4. Steps 7 to 10 follow.
//
// Every answer is read once inside a guard and checked against its type and the fixture. An
// answer of another shape is `bad-reply`, and the study stops at the first step that is not `ok`.
// The result holds fixed codes and bounded counts only (`metrics.ts`). ECMA-376 is silent on
// server scheduling; the cell values are those of `x:c` (`CT_Cell`, ECMA-376 Part 1, 18.3.1.4)
// with the formula `x:f` (`CT_CellFormula`, 18.3.1.40) and its stored value `x:v` (18.3.1.96).
import { createHash } from 'node:crypto';
import { COMMITTED_DIGESTS } from '../server-writer/exercise';
import type { CalculateRequest } from '../../packages/server/src/supervisor/calculation-types';
import type { SupervisorEvent } from '../../packages/server/src/supervisor/telemetry';
import type { WorkbookSupervisor } from '../../packages/server/src/supervisor/supervisor';
import type { ViewPage, ViewQuery } from '../../packages/server/src/workbook/protocol';
import { validateCalculationRequest } from '../../packages/server/src/workbook-calculation/request/validate';
import {
  type CalculationReplySuccess,
  decodeCalculationReply,
  encodeCalculationReply,
} from '../../packages/server/src/workbook-wire/calculation-reply';
import { WORKBOOK_PROFILE } from '../server-calculation/profile';
import type { CaseParts } from '../server-calculation/study-run';
import {
  CELLS,
  EXPECTED_METRICS,
  type ExpectedCounts,
  PAGES,
  type PageExpectation,
  QUANTITY_EDIT,
  QUANTITY_INPUT,
  QUANTITY_MAX_OUTPUT_BYTES,
  QUANTITY_COPY,
  isQuantityInput,
  readQuantityInput,
} from './fixture';
import {
  MAX_SEQUENCES,
  type QuantityOutcome,
  type QuantityRun,
  type QuantityStep,
  type QuantityVariant,
  emptyMetrics,
  quantityPass,
} from './metrics';

/**
 * The parts that the study uses: the composition, the launch count and the clock of the case, and
 * the planned loss. `liveWriterParts(config, 'recover')` gives the only parts whose loss is allowed.
 */
export type QuantityParts = Pick<CaseParts, 'compose' | 'now' | 'launches' | 'loseWorker'>;

export interface QuantityOptions {
  /** Stops the study. The caller still owns every cleanup of the case. */
  readonly signal?: AbortSignal;
  /** Run the `recover` variant: lose the worker after the durable edit. Default: `normal`. */
  readonly recover?: boolean;
}

/** The session of the input, and the session of the reopened copy: a new workbook. */
const FIRST = Object.freeze({ tenant: 1, workbook: 1, session: 1 });
const COPY = Object.freeze({ tenant: 1, workbook: 2, session: 2 });
const AREA = Object.freeze({ r0: 0, c0: 0, r1: 3, c1: 3 });
const MAX_CELLS = 64;
const HEX32 = /^[0-9a-f]{32}$/;
const OPEN_MODES = ['new', 'restore', 'recover', 'resident'] as const;
const encoder = new TextEncoder();

type Key = typeof FIRST | typeof COPY;

/** Ends the study at a step that is not `ok`. */
class Stop extends Error {
  constructor(readonly outcome: QuantityOutcome) {
    super(outcome);
  }
}

const isCount = (v: unknown): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v >= 0;

/** The checked success of a calculation answer, or the outcome of its refusal. */
function calculated(
  raw: unknown,
  revision: number,
  generation: string
): { reply: CalculationReplySuccess; writerToken: number } | QuantityOutcome {
  try {
    if (raw === null || typeof raw !== 'object') return 'bad-reply';
    const { ok, reply, writerToken, joined, reason } = raw as Record<string, unknown>;
    if (ok === false) return typeof reason === 'string' ? 'refused' : 'bad-reply';
    if (ok !== true || joined !== false) return 'bad-reply';
    // The codec checks every field, bound and relation, and the decoded value is an own copy.
    const bytes = encodeCalculationReply(reply);
    const copy = bytes === null ? null : decodeCalculationReply(bytes);
    if (copy?.ok !== true || writerToken !== copy.writerToken) return 'bad-reply';
    if (copy.revision !== revision || copy.generation !== generation) return 'bad-reply';
    return { reply: copy, writerToken };
  } catch {
    return 'bad-reply';
  }
}

/** The outcome of a page against its expectation. */
function pageOutcome(raw: unknown, query: ViewQuery, want: PageExpectation): QuantityOutcome {
  try {
    if (raw === null || typeof raw !== 'object') return 'bad-reply';
    const page = raw as Record<string, unknown>;
    if (page.ok !== true) return page.ok === false ? 'refused' : 'bad-reply';
    const { revision, generation, cells } = page;
    if (
      revision !== query.revision ||
      generation !== query.generation ||
      page.writerToken !== query.writerToken ||
      page.sequence !== 0 ||
      page.sheet !== query.sheet ||
      page.next !== null
    )
      return 'bad-reply';
    if (!Array.isArray(cells) || cells.length > MAX_CELLS) return 'bad-reply';
    let previous = -1;
    for (const item of cells) {
      const { row, col } = item;
      if (!isCount(row) || !isCount(col) || row > AREA.r1 || col > AREA.c1) return 'bad-reply';
      const index = row * (AREA.c1 + 1) + col;
      if (index <= previous) return 'bad-reply';
      previous = index;
    }
    const at = (row: number, col: number) => {
      const cell = cells.find((c: unknown) => {
        const { row: r, col: k } = (c ?? {}) as Record<string, unknown>;
        return r === row && k === col;
      }) as Record<string, unknown> | undefined;
      if (cell === undefined) return null;
      const { value, origin, stale, formula } = cell;
      const { kind, value: number } = (value ?? {}) as Record<string, unknown>;
      return { kind, number, origin, stale, formula };
    };
    const b2 = at(...CELLS.b2);
    const totals = [at(...CELLS.d2), at(...CELLS.d3), at(...CELLS.d4)];
    if (b2 === null || totals.some((t) => t === null)) return 'value-mismatch';
    if (
      b2.kind !== 'number' ||
      b2.number !== want.b2 ||
      b2.formula !== false ||
      b2.origin !== 'stored' ||
      b2.stale !== false
    )
      return 'value-mismatch';
    for (const [i, t] of totals.entries()) {
      if (t!.kind !== 'number' || t!.number !== want.d[i] || t!.formula !== true)
        return 'value-mismatch';
      if (t!.origin !== want.origin) return 'value-mismatch';
      // D3 keeps its value either way; only D2 and D4 must show the staleness of the edit.
      if ((i !== 1 || !want.stale) && t!.stale !== want.stale) return 'value-mismatch';
    }
    return 'ok';
  } catch {
    return 'bad-reply';
  }
}

/**
 * Reads the fixture input within its bound, then runs the study. A file that is not the fixture
 * ends the run at the step `input` with `refused`, before any composition.
 */
export function runQuantityFixture(
  parts: QuantityParts,
  options: QuantityOptions & { readonly path?: string } = {}
): Promise<QuantityRun> {
  const { path = QUANTITY_INPUT.path, ...rest } = options;
  return runQuantity(parts, readQuantityInput(path), rest);
}

/** Runs the study over the parts of one case. It never closes the executor or the store. */
export async function runQuantity(
  parts: QuantityParts,
  input: Uint8Array | null,
  options: QuantityOptions = {}
): Promise<QuantityRun> {
  const variant: QuantityVariant = options.recover === true ? 'recover' : 'normal';
  const want: ExpectedCounts = EXPECTED_METRICS[variant];
  const steps: { step: QuantityStep; outcome: QuantityOutcome }[] = [];
  const metrics = emptyMetrics();
  const start = parts.now();
  const deadlineAt = start + WORKBOOK_PROFILE.caseDeadlineMs * 1000;
  const stopper = new AbortController();
  const stopOn = () => stopper.abort();
  options.signal?.addEventListener('abort', stopOn, { once: true });
  if (options.signal?.aborted) stopOn();
  const timer = setTimeout(stopOn, WORKBOOK_PROFILE.caseDeadlineMs);
  const stopped = new Promise<'stopped'>((resolve) => {
    if (stopper.signal.aborted) resolve('stopped');
    stopper.signal.addEventListener('abort', () => resolve('stopped'), { once: true });
  });
  /** Waits for `work` until the study stops. */
  const within = async <T>(work: Promise<T>): Promise<T> => {
    const out = await Promise.race([work, stopped]);
    if (out === 'stopped' || parts.now() > deadlineAt)
      throw new Stop(options.signal?.aborted ? 'aborted' : 'deadline');
    return out as T;
  };
  const step = async (name: QuantityStep, run: () => Promise<QuantityOutcome>) => {
    let outcome: QuantityOutcome;
    try {
      outcome = stopper.signal.aborted
        ? options.signal?.aborted
          ? 'aborted'
          : 'deadline'
        : await run();
    } catch (error) {
      outcome = error instanceof Stop ? error.outcome : 'threw';
    }
    steps.push({ step: name, outcome });
    if (outcome !== 'ok') throw new Stop(outcome);
  };

  let calculations = 0;
  let retired = 0;
  let onRetired: (() => void) | null = null;
  const onEvent = (e: SupervisorEvent) => {
    if (e.kind === 'worker-retired') {
      retired += 1;
      onRetired?.();
      return;
    }
    if (e.kind !== 'operation-began') return;
    if (e.command === 'calculate') metrics.calculateOperations += 1;
    if (e.command === 'view') metrics.viewOperations += 1;
  };
  let supervisor: WorkbookSupervisor | null = null;
  let request = 0;
  const next = () => ++request;
  let generation = '';
  /** The writer token of the last accepted calculation: 0 before one, and after a recovery. */
  let writerToken = 0;
  /** The result sequence of the last accepted calculation of that writer token. */
  let last = 0;
  /** The launches before the composition. Each launch count of the run is relative to it. */
  let baseLaunches = 0;
  const launched = (): number => {
    const n: unknown = parts.launches();
    if (!isCount(n) || n < baseLaunches) throw new Stop('bad-reply');
    return n - baseLaunches;
  };

  const view = async (key: Key, revision: number, result: number, token = writerToken) => {
    const query: ViewQuery = {
      revision,
      generation: result,
      ...(result > 0 ? { writerToken: token } : {}),
      sheet: 0,
      area: AREA,
      maxCells: MAX_CELLS,
      after: null,
    };
    let page: ViewPage | undefined;
    let finish!: (cause: unknown) => void;
    const ended = new Promise<unknown>((resolve) => {
      finish = resolve;
    });
    const sent = supervisor!.submit({
      kind: 'view',
      ...key,
      request: next(),
      revision,
      query,
      sink: {
        view: (p) => {
          page ??= p;
        },
        ended: (end) => finish(end?.cause),
      },
    });
    if (sent?.ok !== true) return { query, page: null, cause: 'refused' as const };
    const cause = await within(ended);
    return { query, page: page ?? null, cause };
  };
  /** One page. A read never runs a calculation: any calculation operation fails the step. */
  const readPage = async (key: Key, revision: number, result: number, want: PageExpectation) => {
    const before = metrics.calculateOperations;
    const read = await view(key, revision, result);
    if (read.cause !== 'completed') return 'refused';
    const out = pageOutcome(read.page, read.query, want);
    return out === 'ok' && metrics.calculateOperations !== before ? 'count-mismatch' : out;
  };
  /**
   * One explicit manual calculation. A launch numbers its publications: a new result has a sequence
   * above the last one of the same writer token, and `repeat` (a request with no work left) keeps
   * it. A new writer token is allowed only for the first calculation after the recovery.
   */
  const calculate = async (revision: number, repeat = false) => {
    const read = validateCalculationRequest({
      revision,
      job: 'explicit',
      mode: 'manual',
      scope: { kind: 'workbook' },
    });
    if (!read.ok) throw new Stop('threw');
    const sent: CalculateRequest = {
      ...FIRST,
      request: next(),
      generation,
      calculation: read.request,
      signal: stopper.signal,
      checkExecution: () => !stopper.signal.aborted,
    };
    const before = metrics.calculateOperations;
    const out = calculated(await within(supervisor!.calculate(sent)), revision, generation);
    if (typeof out === 'string') return out;
    calculations += 1;
    const { reply } = out;
    // One calculation operation for each request: no hidden reader run, no second evaluation.
    if (metrics.calculateOperations !== before + 1) throw new Stop('count-mismatch');
    const sameLaunch = writerToken === out.writerToken;
    if (writerToken !== 0 && !sameLaunch) throw new Stop('sequence-mismatch');
    if (repeat ? !sameLaunch || reply.resultSequence !== last : reply.resultSequence <= last)
      throw new Stop('sequence-mismatch');
    if (repeat) metrics.againSameSequence = 1;
    last = reply.resultSequence;
    writerToken = out.writerToken;
    metrics.resultSequences = [...metrics.resultSequences, reply.resultSequence].slice(
      0,
      MAX_SEQUENCES
    );
    if (reply.run === 'rebuild' && calculations > 1) metrics.warmRebuilds += 1;
    return reply;
  };
  const counted = (reply: CalculationReplySuccess, evaluations: number, reused: number) =>
    // `unsupported`, `missing` and the diagnostic must be clear: every formula has a value.
    reply.counts.evaluations === evaluations &&
    reply.counts.reused === reused &&
    reply.counts.current === 3 &&
    reply.counts.errors === 0 &&
    reply.counts.participants === 0 &&
    reply.counts.held === 0 &&
    reply.counts.passes === (evaluations === 0 ? 0 : 1) &&
    reply.counts.unsupported === 0 &&
    reply.counts.missing === 0 &&
    reply.diagnostic === null
      ? 'ok'
      : 'count-mismatch';
  const command = (fields: Record<string, unknown>) =>
    encoder.encode(JSON.stringify({ protocol: 1, generation, ...fields }));
  const write = async (bytes: Uint8Array, expected: 'edit' | 'undo' | 'redo' = 'edit') => {
    const raw: unknown = await within(
      supervisor!.write({
        ...FIRST,
        request: next(),
        generation,
        bytes,
        signal: stopper.signal,
        checkExecution: () => !stopper.signal.aborted,
        checkCommit: () => !stopper.signal.aborted,
      })
    );
    try {
      if (raw === null || typeof raw !== 'object') return null;
      const { ok, answer, summary } = raw as Record<string, unknown>;
      if (ok !== true) return ok === false ? 'refused' : null;
      const { kind, receipt } = (answer ?? {}) as Record<string, unknown>;
      const {
        revision,
        requestId,
        kind: receiptKind,
        baseRevision,
        contentDigest,
        outcome,
      } = (receipt ?? {}) as Record<string, unknown>;
      const base = expected === 'edit' ? 1 : expected === 'undo' ? 2 : 3;
      if (
        requestId !== base ||
        receiptKind !== expected ||
        baseRevision !== base ||
        contentDigest !== COMMITTED_DIGESTS[expected] ||
        outcome !== 'accepted'
      )
        return null;
      const s = (summary ?? {}) as Record<string, unknown>;
      if ((kind !== 'committed' && kind !== 'duplicate') || !isCount(revision)) return null;
      if (s.revision !== revision || s.evaluations !== 0) return null;
      return { kind, revision, summary: s.revision };
    } catch {
      return null;
    }
  };
  /** An open of new bytes, or with `null` an activation of the session that the supervisor holds. */
  const open = async (key: Key, bytes: Uint8Array | null) => {
    const raw: unknown = await within(
      supervisor!.open({
        ...key,
        ...(bytes === null
          ? {}
          : {
              input: {
                declaredBytes: bytes.length,
                chunks: (async function* () {
                  yield bytes.slice();
                })(),
              },
            }),
      })
    );
    try {
      if (raw === null || typeof raw !== 'object') return 'bad-reply';
      const { ok, value } = raw as Record<string, unknown>;
      if (ok !== true) return ok === false ? 'refused' : 'bad-reply';
      const { mode, workbook, writerGeneration } = (value ?? {}) as Record<string, unknown>;
      const { revision, evaluations } = (workbook ?? {}) as Record<string, unknown>;
      if (!isCount(revision) || !isCount(evaluations) || typeof writerGeneration !== 'string')
        return 'bad-reply';
      if (!HEX32.test(writerGeneration) || !OPEN_MODES.includes(mode as never)) return 'bad-reply';
      return { mode: mode as (typeof OPEN_MODES)[number], revision, evaluations, writerGeneration };
    } catch {
      return 'bad-reply';
    }
  };
  /** Resolves at the next `worker-retired` event after `seen` retirements, or when the study stops. */
  const retiredAfter = (seen: number) =>
    new Promise<void>((resolve) => {
      if (retired > seen) return resolve();
      onRetired = () => {
        if (retired > seen) resolve();
      };
    });

  let copy: Uint8Array | null = null;
  try {
    await step('input', async () => (isQuantityInput(input) ? 'ok' : 'refused'));
    await step('compose', async () => {
      const n: unknown = parts.launches();
      if (!isCount(n)) return 'bad-reply';
      baseLaunches = n;
      // The study owns the synthetic sessions and accepts the handoff on close.
      // The second session opens only the separately delivered bytes.
      const made = parts.compose({ onEvent, handoff: async () => ({ kind: 'handed-off' }) });
      if (!made.ok) return 'refused';
      supervisor = made.value;
      return 'ok';
    });
    await step('open', async () => {
      const opened = await open(FIRST, input);
      if (typeof opened === 'string') return opened;
      if (opened.mode !== 'new' || opened.revision !== 1) return 'bad-reply';
      generation = opened.writerGeneration;
      metrics.openEvaluations = opened.evaluations;
      return opened.evaluations === want.openEvaluations && launched() === 1
        ? 'ok'
        : 'count-mismatch';
    });
    await step('page-stored', () => readPage(FIRST, 1, 0, PAGES.stored));
    await step('calculate-initial', async () => {
      const reply = await calculate(1);
      if (typeof reply === 'string') return reply;
      metrics.initialEvaluations = reply.counts.evaluations;
      metrics.initialReused = reply.counts.reused;
      return counted(reply, want.initialEvaluations, want.initialReused);
    });
    await step('page-initial', () => readPage(FIRST, 1, last, PAGES.initial));
    const edit = command({
      requestId: 1,
      baseRevision: 1,
      kind: 'edit',
      ops: [
        {
          op: 'setCellValue',
          sheet: QUANTITY_EDIT.sheet,
          ref: QUANTITY_EDIT.ref,
          value: { type: 'number', value: QUANTITY_EDIT.to },
        },
      ],
    });
    await step('edit', async () => {
      const out = await write(edit);
      if (out === null || out === 'refused') return out ?? 'bad-reply';
      if (out.kind !== 'committed' || out.revision !== 2 || out.summary !== 2)
        return 'count-mismatch';
      metrics.acceptedReceipts += 1;
      return 'ok';
    });
    // The result of revision 1, as its writer published it: the edit and any loss make it old.
    const old = { token: writerToken, result: last };
    if (variant === 'recover') {
      // The planned loss of an idle worker, through the production gate. The supervisor must see
      // the worker retired before the session can be activated again.
      await step('worker-lost', async () => {
        const seen = retired;
        try {
          await within(parts.loseWorker());
        } catch (error) {
          if (error instanceof Stop) throw error;
          return 'refused';
        }
        await within(retiredAfter(seen));
        metrics.workerLosses = retired - seen;
        return metrics.workerLosses === 1 && launched() === 1 ? 'ok' : 'count-mismatch';
      });
      writerToken = 0;
      last = 0;
      await step('recover', async () => {
        const opened = await open(FIRST, null);
        if (typeof opened === 'string') return opened;
        if (opened.mode !== 'recover') return 'refused';
        metrics.recoveries += 1;
        // The durable edit survives the loss, and the session keeps its writer generation.
        if (opened.revision !== 2 || opened.writerGeneration !== generation) return 'bad-reply';
        return opened.evaluations === 0 && launched() === 2 ? 'ok' : 'count-mismatch';
      });
    }
    // The same bytes again: the receipt window answers, and the edit never applies twice.
    await step('retry', async () => {
      const out = await write(edit);
      if (out === null || out === 'refused') return out ?? 'bad-reply';
      if (out.kind !== 'duplicate' || out.revision !== 2 || out.summary !== 2)
        return 'count-mismatch';
      metrics.duplicateReceipts += 1;
      return 'ok';
    });
    await step(variant === 'recover' ? 'page-recovered' : 'page-edited', () =>
      readPage(FIRST, 2, 0, PAGES.edited)
    );
    await step('page-old-generation', async () => {
      const read = await view(FIRST, 2, old.result, old.token);
      if (read.cause !== 'completed') return 'refused';
      const page = read.page as Record<string, unknown> | null;
      if (page === null || typeof page !== 'object') return 'bad-reply';
      return page.ok === false && page.refusal === 'stale-generation' ? 'ok' : 'value-mismatch';
    });
    await step('calculate-edit', async () => {
      const reply = await calculate(2);
      if (typeof reply === 'string') return reply;
      metrics.editEvaluations = reply.counts.evaluations;
      metrics.editReused = reply.counts.reused;
      metrics.editInvalidated = reply.counts.invalidated;
      return reply.counts.invalidated === want.editInvalidated
        ? counted(reply, want.editEvaluations, want.editReused)
        : 'count-mismatch';
    });
    await step('page-calculated', () => readPage(FIRST, 2, last, PAGES.calculated));
    // The same settled revision again: no work is left, so the worker reuses its publication.
    await step('calculate-again', async () => {
      const reply = await calculate(2, true);
      if (typeof reply === 'string') return reply;
      metrics.againEvaluations = reply.counts.evaluations;
      metrics.againReused = reply.counts.reused;
      return reply.counts.invalidated === 0
        ? counted(reply, want.againEvaluations, want.againReused)
        : 'count-mismatch';
    });
    // A second reader of the same result: no calculation runs for it.
    await step('page-second', async () => {
      const before = metrics.calculateOperations;
      const out = await readPage(FIRST, 2, last, PAGES.calculated);
      metrics.secondReadCalculations = metrics.calculateOperations - before;
      return out !== 'ok' ? out : metrics.secondReadCalculations === 0 ? 'ok' : 'count-mismatch';
    });
    await step('save', async () => {
      const raw: unknown = await within(
        supervisor!.save({
          ...FIRST,
          request: next(),
          revision: 2,
          generation,
          kind: 'plain',
          unattended: false,
          maxOutputBytes: QUANTITY_MAX_OUTPUT_BYTES,
          signal: stopper.signal,
          checkExecution: () => !stopper.signal.aborted,
          checkPublication: () => !stopper.signal.aborted,
          checkDelivery: () => !stopper.signal.aborted,
        })
      );
      const saved = await readCopy(raw, within);
      if (typeof saved === 'string') return saved;
      copy = saved.bytes;
      metrics.savedBytes = saved.bytes.byteLength;
      metrics.savedCurrent = saved.current ? 1 : 0;
      return saved.current ? 'ok' : 'copy-mismatch';
    });
    await step('undo', async () => {
      const out = await write(command({ requestId: 2, baseRevision: 2, kind: 'undo' }), 'undo');
      if (out === null || out === 'refused') return out ?? 'bad-reply';
      if (out.kind !== 'committed' || out.revision !== 3) return 'count-mismatch';
      metrics.acceptedReceipts += 1;
      return 'ok';
    });
    await step('calculate-undo', async () => {
      const reply = await calculate(3);
      if (typeof reply === 'string') return reply;
      metrics.undoEvaluations = reply.counts.evaluations;
      metrics.undoReused = reply.counts.reused;
      return counted(reply, want.undoEvaluations, want.undoReused);
    });
    await step('page-undone', () => readPage(FIRST, 3, last, PAGES.undone));
    await step('redo', async () => {
      const out = await write(command({ requestId: 3, baseRevision: 3, kind: 'redo' }), 'redo');
      if (out === null || out === 'refused') return out ?? 'bad-reply';
      if (out.kind !== 'committed' || out.revision !== 4) return 'count-mismatch';
      metrics.acceptedReceipts += 1;
      return 'ok';
    });
    await step('calculate-redo', async () => {
      const reply = await calculate(4);
      if (typeof reply === 'string') return reply;
      metrics.redoEvaluations = reply.counts.evaluations;
      metrics.redoReused = reply.counts.reused;
      return counted(reply, want.redoEvaluations, want.redoReused);
    });
    await step('page-redone', () => readPage(FIRST, 4, last, PAGES.calculated));
    await step('close-first', async () => {
      const closed = (await within(supervisor!.closeSession(FIRST.session))) as unknown;
      return (closed as { ok?: unknown } | null)?.ok === true ? 'ok' : 'refused';
    });
    await step('reopen', async () => {
      const opened = await open(COPY, copy!);
      if (typeof opened === 'string') return opened;
      if (opened.mode !== 'new' || opened.revision !== 1) return 'bad-reply';
      metrics.reopenEvaluations = opened.evaluations;
      return opened.evaluations === want.reopenEvaluations &&
        opened.writerGeneration !== generation &&
        launched() === want.launches
        ? 'ok'
        : 'count-mismatch';
    });
    await step('page-reopened', () => readPage(COPY, 1, 0, PAGES.reopened));
    await step('close-copy', async () => {
      const closed = await within(supervisor!.closeSession(COPY.session));
      return closed?.ok === true ? 'ok' : 'refused';
    });
  } catch (error) {
    if (!(error instanceof Stop)) steps.push({ step: 'compose', outcome: 'threw' });
  } finally {
    // The launches of the case so far, also after a stop: a failed read leaves the count at 0.
    try {
      if (supervisor !== null) metrics.launches = launched();
    } catch {
      metrics.launches = 0;
    }
    onRetired = null;
    clearTimeout(timer);
    options.signal?.removeEventListener('abort', stopOn);
    stopper.abort();
    const s = supervisor as WorkbookSupervisor | null;
    // The study composed this supervisor, so it closes it. The parts stay with the caller.
    if (s !== null) await s.close().catch(() => undefined);
  }
  const result = {
    variant,
    steps: Object.freeze(steps.map((s) => Object.freeze({ ...s }))),
    metrics: Object.freeze({
      ...metrics,
      resultSequences: Object.freeze([...metrics.resultSequences]),
    }),
  };
  return Object.freeze({ ...result, pass: quantityPass(result) });
}

/**
 * The bytes of a saved copy, read to its end within the bound, and whether it names current
 * calculated values. The header must name revision 2, and the bytes must match its size and
 * digest. The copy is always released.
 */
async function readCopy(
  raw: unknown,
  within: <T>(work: Promise<T>) => Promise<T>
): Promise<{ bytes: Uint8Array; current: boolean } | QuantityOutcome> {
  let release: (() => Promise<void>) | null = null;
  try {
    if (raw === null || typeof raw !== 'object') return 'bad-reply';
    const { ok, header, delivery } = raw as Record<string, unknown>;
    if (ok !== true) return ok === false ? 'refused' : 'bad-reply';
    const { chunks, release: free } = (delivery ?? {}) as Record<string, unknown>;
    if (typeof free !== 'function') return 'bad-reply';
    release = () => Reflect.apply(free, delivery, []) as Promise<void>;
    const h = (header ?? {}) as Record<string, unknown>;
    if (h.ok !== true || h.revision !== 2 || !isCount(h.bytes) || typeof h.sha256 !== 'string')
      return 'bad-reply';
    if (h.bytes > QUANTITY_MAX_OUTPUT_BYTES) return 'copy-mismatch';
    const parts: Uint8Array[] = [];
    let total = 0;
    const iterator = (chunks as AsyncIterable<Uint8Array>)[Symbol.asyncIterator]();
    // Even a broken stream of empty chunks must terminate.
    for (let count = 0; ; count++) {
      if (count > QUANTITY_MAX_OUTPUT_BYTES) return 'copy-mismatch';
      const item = await within(iterator.next());
      if (item.done) break;
      const chunk = item.value;
      if (!(chunk instanceof Uint8Array)) return 'bad-reply';
      total += chunk.byteLength;
      if (total > h.bytes) return 'copy-mismatch';
      parts.push(chunk.slice());
    }
    const bytes = new Uint8Array(total);
    let at = 0;
    for (const p of parts) {
      bytes.set(p, at);
      at += p.byteLength;
    }
    const digest = createHash('sha256').update(bytes).digest('hex');
    if (
      total !== h.bytes ||
      digest !== h.sha256 ||
      total !== QUANTITY_COPY.bytes ||
      digest !== QUANTITY_COPY.sha256
    )
      return 'copy-mismatch';
    return { bytes, current: h.caches === 'current' };
  } catch (error) {
    if (error instanceof Stop) throw error;
    return 'bad-reply';
  } finally {
    await release?.().catch(() => undefined);
  }
}
