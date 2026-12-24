/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The production binding of the host bridge (`bridge.ts`, server task 5.1) to one authorized
 * session of the supervised edit facade (`attachWorkbookEdits`). The host opens and approves the
 * session; this module never opens, uploads or closes one. It gives the bridge:
 *
 * - reads and writes of that session, unchanged: the facade checks the caller's grant at every
 *   stage, and the session's revision, generation and continuations;
 * - the sheet map that the caller supplies, as ordinals of `x:sheet` (`CT_Sheet`, ECMA-376 Part 1,
 *   18.2.19), checked against the session summary when one is given;
 * - an explicit calculation through `edits.calculate`, the only path to the evaluator, with the
 *   calculation mode that the caller supplies (`ST_CalcMode`, 18.18.4; `x:calcPr`, `CT_CalcPr`,
 *   18.2.2). Its answer is checked before the bridge sees it: the revision of the request, the
 *   writer generation of the handle, a result sequence and the writer token of the publication.
 *   A transient refusal is retried a bounded number of times on the host's timer; an abort of the
 *   bridge cancels the wait and the facade call.
 *
 * The grant comes from the caller at each call, never from a client message, and is never kept.
 * The writer token stays between the facade, this module and the bridge: no client message holds
 * it. Diagnostics are counts only.
 */
import type { CalcMode, CalculationScope } from '../../workbook-calculation/request/types';
import type { WorkbookEdits } from '../../workbook-access/supervised-edits';
import type { DeliveredCalculation, ReadSessionHandle } from '../../workbook-access/types';
import type { OpenSummary } from '../../workbook/protocol';
import { createConnectionBridge } from '../bridge';
import type { CellText } from '../cells';
import type { BridgeHostMessage } from '../contract';
import type {
  BridgeCalculate,
  BridgeCalculationResult,
  BridgeLimits,
  BridgeScheduler,
  BridgeWatchOptions,
  ConnectionBridge,
} from '../ports';

/**
 * The delivered calculation with the writer token of its publication. The facade always delivers
 * the token. It stays optional here because the binding checks the value again: a missing or
 * invalid token is refused (`calculation-unavailable`), never guessed.
 */
export type DeliveredPublication = DeliveredCalculation & { readonly writerToken?: number };

/** The facade members that the binding uses: one session's reads, writes and calculations. */
export type BindingFacade = Pick<WorkbookEdits, 'read' | 'write' | 'calculate'>;

export interface BindingLimits {
  /** Retries of a transient calculation refusal, and the first delay (doubled each time). */
  readonly calculationRetries: number;
  readonly calculationRetryMs: number;
}

export const DEFAULT_BINDING_LIMITS: BindingLimits = Object.freeze({
  calculationRetries: 2,
  calculationRetryMs: 250,
});

export interface WorkbookConnectionOptions {
  /** The facade that opened the session (`attachWorkbookEdits`). */
  readonly edits: BindingFacade;
  /** The opened, approved session of the workbook. Passed unchanged; never copied. */
  readonly handle: ReadSessionHandle;
  /** The writer generation that the caller approved: must be the handle's. */
  readonly generation: string;
  /** The revision that the facade delivered last for the session. */
  readonly revision: number;
  /** The writer's last request id, 0 for a new open. */
  readonly lastRequestId?: number;
  /** The session summary, when the caller has it: the sheet map must name its sheet count. */
  readonly summary?: Pick<OpenSummary, 'sheets'>;
  /** The worksheet names of the workbook in `x:sheet` order, as the caller knows them. */
  readonly sheets: readonly string[];
  /** The calculation mode that the caller saw (`x:calcPr/@calcMode`). */
  readonly mode: CalcMode;
  /** The grant of the session owner at each call, or `null`. Never from a client. */
  readonly grant: () => string | null;
  readonly send: (message: BridgeHostMessage) => void;
  readonly disconnect?: () => void;
  readonly scheduler: BridgeScheduler;
  readonly limits?: Partial<BridgeLimits>;
  readonly bindingLimits?: Partial<BindingLimits>;
  readonly text?: CellText;
  /**
   * Opt-in: the bridge's watch endpoint for authorized audit clients (`bridge.watches`). Its
   * reads go through the same session of `edits`. Absent: no watch endpoint.
   */
  readonly watches?: BridgeWatchOptions;
}

/** Counts of the binding's own work. No value, name, token or identifier. */
export interface BindingCounters {
  readonly calculations: number;
  readonly calculationRetries: number;
  readonly calculationRefusals: number;
  readonly unpublished: number;
}

export interface WorkbookConnection {
  readonly bridge: ConnectionBridge;
  counters(): BindingCounters;
  /** Stops the bridge and every pending calculation wait. The host closes the session. */
  dispose(): void;
}

const MODES: readonly CalcMode[] = ['manual', 'auto', 'autoNoTable'];
/** The longest sheet name that the store keeps (`x:sheet/@name`): the client contract's bound. */
const MAX_SHEET_NAME = 32_767;
/** The most sheets of a map: a bound on the caller's list, not a workbook limit. */
const MAX_SHEETS = 4_096;
const GENERATION = /^[0-9a-f]{32}$/;

/** Facade failures after which the same request may go again: nothing ran. */
const TRANSIENT = new Set(['busy', 'document-busy', 'capacity', 'budget-exhausted', 'retry-rate']);

const isPositive = (v: unknown, max = Number.MAX_SAFE_INTEGER): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v >= 1 && v <= max;

function bindingLimits(overrides: Partial<BindingLimits> = {}): BindingLimits {
  const out: Record<string, number> = { ...DEFAULT_BINDING_LIMITS };
  for (const key of Object.keys(overrides)) {
    if (!Object.hasOwn(DEFAULT_BINDING_LIMITS, key)) throw new RangeError('binding limits');
    const v = overrides[key as keyof BindingLimits];
    const max = DEFAULT_BINDING_LIMITS[key as keyof BindingLimits];
    if (!Number.isSafeInteger(v) || (v as number) < 0 || (v as number) > max)
      throw new RangeError('binding limits');
    out[key] = v as number;
  }
  return Object.freeze(out as unknown as BindingLimits);
}

/** The sheet ordinals by name. Exact names; a repeated name refuses the whole map. */
function sheetMap(names: readonly string[], summary?: Pick<OpenSummary, 'sheets'>) {
  if (!Array.isArray(names) || names.length < 1 || names.length > MAX_SHEETS)
    throw new TypeError('connection sheets');
  if (summary !== undefined && summary.sheets !== names.length)
    throw new TypeError('connection sheets');
  const map = new Map<string, number>();
  const folded = new Set<string>();
  names.forEach((name, ordinal) => {
    if (typeof name !== 'string' || name.length < 1 || name.length > MAX_SHEET_NAME)
      throw new TypeError('connection sheets');
    // A map that repeats a name, also in another case, cannot name one sheet for each name.
    const key = name.toLowerCase();
    if (folded.has(key)) throw new TypeError('connection sheets');
    folded.add(key);
    map.set(name, ordinal);
  });
  return map;
}

/** Binds a bridge to one authorized facade session. */
export function bindWorkbookConnection(options: WorkbookConnectionOptions): WorkbookConnection {
  const { edits, handle, mode, scheduler } = options;
  if (
    edits === null ||
    typeof edits?.read !== 'function' ||
    typeof edits.write !== 'function' ||
    typeof edits.calculate !== 'function'
  )
    throw new TypeError('connection facade');
  if (
    handle === null ||
    typeof handle !== 'object' ||
    typeof handle.generation !== 'string' ||
    !GENERATION.test(handle.generation) ||
    options.generation !== handle.generation
  )
    throw new TypeError('connection generation');
  if (!MODES.includes(mode)) throw new TypeError('connection mode');
  const sheets = sheetMap(options.sheets, options.summary);
  const limits = bindingLimits(options.bindingLimits);
  const counts = { calculations: 0, calculationRetries: 0, calculationRefusals: 0, unpublished: 0 };
  const waits = new Set<{ handle: unknown; done: () => void }>();
  let disposed = false;

  /** Waits `ms` on the host timer, or less when `signal` aborts or the binding stops. */
  const pause = (ms: number, signal: AbortSignal) =>
    new Promise<void>((resolve) => {
      const wait = {
        handle: undefined as unknown,
        done: () => {
          // A cancelled callback can arrive after the host reuses its timer handle.
          if (!waits.delete(wait)) return;
          signal.removeEventListener('abort', wait.done);
          scheduler.clearTimeout(wait.handle);
          resolve();
        },
      };
      waits.add(wait);
      signal.addEventListener('abort', wait.done, { once: true });
      wait.handle = scheduler.setTimeout(wait.done, ms);
    });

  const refused = (
    state: 'unsupported' | 'cancelled' | 'failed' | 'stale',
    code?: string
  ): BridgeCalculationResult => {
    counts.calculationRefusals += 1;
    return code === undefined ? { ok: false, state } : { ok: false, state, code };
  };

  const calculate: BridgeCalculate = async (request, signal, progress) => {
    counts.calculations += 1;
    const scope: CalculationScope =
      request.scope.kind === 'sheet'
        ? { kind: 'sheet', sheet: request.scope.sheet, allFormulas: false }
        : { kind: 'workbook' };
    for (let attempt = 0; ; attempt += 1) {
      if (disposed || signal.aborted) return refused('cancelled');
      const token = options.grant();
      if (disposed || signal.aborted) return refused('cancelled');
      if (typeof token !== 'string' || token.length === 0)
        return refused('failed', 'unknown-grant');
      if (attempt === 0) progress('calculating');
      if (disposed || signal.aborted) return refused('cancelled');
      let result: Awaited<ReturnType<BindingFacade['calculate']>>;
      try {
        result = await edits.calculate(handle, token, {
          revision: request.revision,
          job: 'explicit',
          mode,
          scope,
          signal,
        });
      } catch {
        return refused('failed', 'backend-failed');
      }
      if (disposed || signal.aborted) return refused('cancelled');
      if (result.ok) return published(result.value, request.revision);
      const failure: string = result.failure;
      if (TRANSIENT.has(failure) && attempt < limits.calculationRetries) {
        counts.calculationRetries += 1;
        await pause(limits.calculationRetryMs * 2 ** attempt, signal);
        continue;
      }
      switch (failure) {
        case 'stale-revision':
        case 'preempted':
          // A later edit took the revision: the run is stale, its result never current.
          return refused('stale');
        case 'cancelled':
          return refused('cancelled');
        case 'calculation-refused':
        case 'calculation-unavailable':
          return refused('unsupported', failure);
        default:
          // A stopped run has its own code: the user can reduce its work.
          return refused('failed', result.calculation === 'work-limit' ? 'work-limit' : failure);
      }
    }
  };

  /** The checked publication of a delivered calculation, or a refusal. */
  function published(value: DeliveredPublication, revision: number): BridgeCalculationResult {
    if (
      value === null ||
      typeof value !== 'object' ||
      value.revision !== revision ||
      value.generation !== handle.generation ||
      !isPositive(value.resultSequence, 0xffff_ffff)
    )
      return refused('failed', 'calculation-failed');
    const writerToken = value.writerToken;
    if (!isPositive(writerToken)) {
      // Without a valid writer token, no read can name the publication.
      counts.unpublished += 1;
      return refused('unsupported', 'calculation-unavailable');
    }
    const publication = {
      ok: true,
      revision,
      generation: value.resultSequence,
      writerToken,
    } as const;
    return value.diagnostic === 'work-limit' || value.diagnostic === 'text-conversion'
      ? { ...publication, code: value.diagnostic }
      : publication;
  }

  const bridge = createConnectionBridge({
    session: {
      handle,
      revision: options.revision,
      ...(options.lastRequestId === undefined ? {} : { lastRequestId: options.lastRequestId }),
    },
    access: edits,
    grant: options.grant,
    sheetOrdinal: (name) => sheets.get(name) ?? null,
    calculate,
    send: options.send,
    ...(options.disconnect ? { disconnect: options.disconnect } : {}),
    scheduler,
    ...(options.limits ? { limits: options.limits } : {}),
    ...(options.text ? { text: options.text } : {}),
    ...(options.watches ? { watches: options.watches } : {}),
  });

  return {
    bridge,
    counters: () => Object.freeze({ ...counts }),
    dispose() {
      if (disposed) return;
      disposed = true;
      bridge.dispose();
      for (const wait of [...waits]) wait.done();
    },
  };
}
