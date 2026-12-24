/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The result ledger of one session in the worker (server task 2.4; design section 2, steps 3 to 5;
// section 4; section 7). It holds results outside the store tree and never writes the live store.
//
// - `observe` takes each committed writer view (`workbook-writer/writer.ts`). A higher logical
//   revision makes the published generation stale for the view; a no-op keeps the same view and
//   schedules nothing. Without a dependency graph (server task 3.1), each accepted change
//   invalidates the whole workbook, in constant space.
// - Nothing calculates on its own: `request` records an explicit request for the committed
//   revision, and `begin` pins one run to that revision, its snapshot, the session generation and
//   the lease token. One run runs and one request waits. An explicit request that has not
//   published moves to each later committed revision, so the next run covers the later edits;
//   with no request, an edit starts nothing. A proven current revision is never calculated again.
// - `stage` takes supplied results in bounded chunks. Each names a calculable formula cell of the
//   pinned snapshot with its formula text, and a typed value or an unsupported result. A bad
//   result rejects the whole run: nothing of it is published.
// - `publish` checks the run, the session generation, the lease token, the revision and the
//   snapshot, then builds one immutable generation and swaps it in. A failed check publishes
//   nothing and keeps the previous generation.
// - `end` records a cancelled, superseded, timed out or lost run. Its invalidations stay pending.
//   A cancelled, timed out or lost run is never retried on its own. An end clears only the request
//   that the run took: a request made after `begin` stays for the next run.
// - A `withdrawn` run found that it cannot calculate the workbook: no user cancelled it. It leaves
//   the last recorded end, so each cell keeps its state. Over a current generation it is recorded
//   as `rejected`: a save must not take a partial generation as the result of the revision.
//   `counters` counts it as rejected.
// - A current generation with missing results (not reached, blocked or unavailable) leaves work:
//   an explicit request runs again. So does a generation whose scan stopped at `maxScan`: it
//   cannot prove that no result is missing. Unsupported results are final and are never asked
//   again.
// - The ledger retains the last proven value of each formula cell across publications, with the
//   formula text that proved it, bounded by `maxResults` cells and `maxTextUnits` of text.
//   `retained` gives them to a pinned save, which writes a value only for an unchanged formula,
//   and `cell` gives one as `previous` only while the committed cell keeps that formula text. A
//   value that no cell can hold (a text longer than `MAX_CACHED_TEXT`) does not replace the last
//   value that a save can write: the save keeps that one as a previous value.
// - A save pin holds the sequence of the published generation. A publication after the pin
//   changes the current and the retained values together, so the save of that pin is refused.
// - `stage` runs to the end of its iterable before anything else: a publication, an end or a
//   second stage from inside it is refused, so a published generation never changes. An iterable
//   that throws rejects the run (`source-failed`): nothing of it is published, and the previous
//   generation stays.
import { MAX_COLS, MAX_ROWS, cellKey, keyAddress } from '@xlsx-editor.dev/core/store';
import type { CalculatedValue } from '../formula/formula-values';
import type { SheetId } from '../formula-engine/source';
import type { LogicalRevision, SessionGeneration } from '../workbook-command/types';
import type { ProofLayer } from '../workbook-source/proven-source';
import { provenCellSource } from '../workbook-source/proven-source';
import { snapshotCellSource } from '../workbook-source/sheet-reader';
import type { WorkbookSnapshot } from '../workbook-source/snapshot';
import { keepsPriorFormulas } from '../workbook-writer/input-write';
import type { WriterView } from '../workbook-writer/writer';
import { calcSettings } from './calc-settings';
import { checkedResult } from './checked-results';
import { finishScan } from '../workbook-source/steps';
import { ordered } from './order';
import {
  generationSteps,
  updatedGeneration,
  inGrid,
  otherSheetsMayHoldFormulas,
} from './generation';
import { allowRefresh, refreshFor } from './refresh';
import { unseenFormulaSheets } from './unseen-formulas';
import type { SaveFacts } from './save-policy';
import { cacheable, type SavePin } from './save-plan';
import type {
  CellOutcome,
  CellResultState,
  LastRun,
  LedgerActivity,
  LedgerCounters,
  LedgerRefusal,
  LedgerRefusalCode,
  LedgerStatus,
  ResultGeneration,
  ResultLimits,
  RunEnd,
  RunId,
  RetainedResult,
  RunTicket,
  SuppliedResult,
} from './types';

/** The default limits: 262,144 results, a scan of 1,048,576 formulas, 16 Mi code units of text. */
export const DEFAULT_RESULT_LIMITS: ResultLimits = Object.freeze({
  maxResults: 262_144,
  maxScan: 1_048_576,
  maxTextUnits: 16 * 1024 * 1024,
});

export interface ResultLedgerInit {
  readonly generation: SessionGeneration;
  /** The lease token of the writer: a positive integer. */
  readonly writerToken: number;
  /** The committed view at creation. */
  readonly view: WriterView;
  /** The revision of the published file. Default: the revision of `view`. */
  readonly baseline?: number;
  /** Lower limits only: each must be a positive integer at most its default. */
  readonly limits?: Partial<ResultLimits>;
}

type Published = { readonly ok: true; readonly generation: ResultGeneration } | LedgerRefusal;
type Prepared = { readonly ok: true; readonly commit: () => Published } | LedgerRefusal;

export interface ResultLedger {
  /** Take the committed view after a writer commit. A lower revision is refused. */
  observe(view: WriterView): { readonly ok: true; readonly advanced: boolean } | LedgerRefusal;
  /** A forced or volatile calculation can replace even a settled generation. */
  request(
    refresh?: boolean
  ): { readonly ok: true; readonly state: 'current' | 'queued' | 'calculating' } | LedgerRefusal;
  /** Pin a run to the committed revision. */
  begin(): { readonly ok: true; readonly ticket: RunTicket } | LedgerRefusal;
  /** Whether a run may continue, for the evaluator between chunks. */
  check(ticket: RunTicket): 'live' | LedgerRefusalCode;
  stage(
    ticket: RunTicket,
    results: Iterable<SuppliedResult>
  ): { readonly ok: true; readonly staged: number } | LedgerRefusal;
  /** Prepare the immutable result off to the side. Check the ticket again at commit. */
  prepare(ticket: RunTicket, maxFormulas: number): Generator<void, Prepared>;
  publish(
    ticket: RunTicket,
    maxFormulas?: number
  ): { readonly ok: true; readonly generation: ResultGeneration } | LedgerRefusal;
  /** End a run without publication. `withdrawn`: the run itself refused the calculation. */
  end(
    ticket: RunTicket,
    end: Exclude<RunEnd, 'lease-lost'> | 'withdrawn'
  ): { readonly ok: true } | LedgerRefusal;
  /**
   * A new lease token. `held`: this worker holds it, and its running run can no longer publish.
   * Not held: another worker holds the lease, and the ledger closes.
   */
  lease(writerToken: number, held: boolean): { readonly ok: true } | LedgerRefusal;
  /** The published generation, current or not. */
  published(): ResultGeneration | null;
  /**
   * The retained results for a save pinned to `pin`: the last proven value of each formula cell
   * that is not current now, with the formula text of its proof, in sheet order, then row, then
   * column. The ledger does not check the formula identity: the save checks `formula` against the
   * cell of `pin.snapshot`. Refused with `closed` or a pin code when `verifySave(pin)` is not ok.
   */
  retained(pin: SavePin): Iterable<RetainedResult> | LedgerRefusal;
  /** The proof layer of the current generation when it serves `snapshot`, else null. */
  proof(snapshot: WorkbookSnapshot): ProofLayer | null;
  /** The state of a formula cell for the committed revision. */
  cell(sheet: SheetId, row: number, col: number): CellResultState;
  status(): LedgerStatus;
  /** `calculated`: the host confirmed a result of the committed revision, in any worker. */
  saveFacts(calculated?: boolean): SaveFacts;
  /** The pin of a save copy of the committed revision, or null when closed or with no snapshot. */
  savePin(): SavePin | null;
  /**
   * Whether a save pinned to `pin` may publish its file: the ledger is open, the session
   * generation, the lease token, the revision and the snapshot are still the committed ones, and
   * no generation published after a pin of this ledger (`republished`).
   */
  verifySave(pin: SavePin): 'ok' | LedgerRefusalCode;
  counters(): LedgerCounters;
  dispose(): void;
}

interface Run {
  readonly ticket: RunTicket;
  readonly staged: Map<SheetId, Map<number, CellOutcome>>;
  /** The formula text of each staged cell: the identity of its proof. */
  readonly formulas: Map<SheetId, Map<number, string>>;
  /** The request epoch that the run took at `begin`. */
  readonly epoch: number;
  count: number;
  textUnits: number;
}

/** One retained value with the formula text and the generation of its proof. */
interface Prior {
  readonly formula: string;
  readonly value: CalculatedValue;
  readonly sequence: number;
  /** The text of a string value, in UTF-16 code units: its charge against `maxTextUnits`. */
  readonly units: number;
}

const isCount = (v: unknown, min: number): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v >= min;

/** The limits of `given`, lower than or equal to the defaults, or undefined. */
function resolveLimits(given: Partial<ResultLimits> | undefined): ResultLimits | undefined {
  const out = { ...DEFAULT_RESULT_LIMITS };
  for (const key of Object.keys(DEFAULT_RESULT_LIMITS) as (keyof ResultLimits)[]) {
    const v = given?.[key];
    if (v === undefined) continue;
    if (!isCount(v, 1) || v > DEFAULT_RESULT_LIMITS[key]) return undefined;
    out[key] = v;
  }
  return Object.freeze(out);
}

const refusal = (code: LedgerRefusalCode): LedgerRefusal => Object.freeze({ ok: false, code });

/** A ledger over the committed view of one writer. */
export function createResultLedger(
  init: ResultLedgerInit
): { readonly ok: true; readonly ledger: ResultLedger } | LedgerRefusal {
  const limits = resolveLimits(init.limits);
  const baseline = init.baseline ?? init.view.revision;
  if (
    !limits ||
    !isCount(init.writerToken, 1) ||
    typeof init.generation !== 'string' ||
    !isCount(baseline, 1) ||
    baseline > init.view.revision
  )
    return refusal('bad-argument');
  return { ok: true, ledger: makeLedger(init, limits, baseline as LogicalRevision) };
}

function makeLedger(
  init: ResultLedgerInit,
  limits: ResultLimits,
  baseline: LogicalRevision
): ResultLedger {
  const generation = init.generation;
  let writerToken = init.writerToken;
  let closed = false;
  let committed: { revision: LogicalRevision; snapshot: WorkbookSnapshot | null } = {
    revision: init.view.revision as number as LogicalRevision,
    snapshot: init.view.snapshot,
  };
  let published: ResultGeneration | null = null;
  let running: Run | null = null;
  let requested: LogicalRevision | null = null;
  /** Counts `request` calls: an end clears the request only when no later call came. */
  let epoch = 0;
  let staging = false;
  /** The last proven value of each formula cell, by sheet, then cell key. */
  let prior = new Map<SheetId, Map<number, Prior>>();
  let priorUnits = 0;
  // An incremental publication proves every retained value at the same
  // sequence. Delay recording that age until a full merge needs it.
  let priorSequence = 0;
  let priorFormulasKept: boolean | undefined;
  let memo: {
    snapshot: WorkbookSnapshot;
    text: (s: SheetId, r: number, c: number) => string | null;
  } | null = null;
  let last: LastRun | null = null;
  let nextRun = 1;
  let nextSequence = 1;
  const tickets = new WeakSet<RunTicket>();
  const c = {
    requests: 0,
    runs: 0,
    staged: 0,
    published: 0,
    rejected: 0,
    superseded: 0,
    cancelled: 0,
    failed: 0,
    scanned: 0,
    refused: {} as Partial<Record<LedgerRefusalCode, number>>,
  };

  const refuse = (code: LedgerRefusalCode): LedgerRefusal => {
    c.refused[code] = (c.refused[code] ?? 0) + 1;
    return refusal(code);
  };
  const isCurrent = (g: ResultGeneration | null): g is ResultGeneration =>
    g !== null && g.identity.revision === committed.revision && g.snapshot === committed.snapshot;

  /** End the running run; `request` stays for a superseded or fenced run. */
  function finish(reason: LastRun['end'] | 'withdrawn'): void {
    const run = running!;
    running = null;
    const end = reason === 'withdrawn' ? 'rejected' : reason;
    if (reason !== 'withdrawn' || isCurrent(published))
      last = Object.freeze({
        runId: run.ticket.identity.runId,
        revision: run.ticket.identity.revision,
        end,
      });
    if (end === 'superseded' || end === 'lease-lost') c.superseded += 1;
    else if (end === 'cancelled') c.cancelled += 1;
    else if (end === 'timeout' || end === 'worker-lost') c.failed += 1;
    else if (end === 'rejected') c.rejected += 1;
    // A published run satisfies its request. A cancelled, timed out, lost or rejected run is not
    // retried. A superseded or fenced run keeps the request for the next run.
    // A request made after `begin` is a new request: it stays.
    if (end === 'published') {
      if (requested === run.ticket.identity.revision) requested = null;
    } else if (end !== 'superseded' && end !== 'lease-lost' && epoch === run.epoch)
      requested = null;
  }

  /** The formula text of a calculable formula cell of `snapshot`, or null. One source per snapshot. */
  function formulaOf(snapshot: WorkbookSnapshot, sheet: SheetId, row: number, col: number) {
    if (memo?.snapshot !== snapshot) {
      const made = provenCellSource(snapshot, null);
      const source = made.ok ? made.source : null;
      memo = {
        snapshot,
        text: (s, r, c) => {
          if (!source || !inGrid(r, MAX_ROWS) || !inGrid(c, MAX_COLS)) return null;
          const cell = source.cell(s, r, c);
          return cell.kind === 'formula' && (cell.type === 'normal' || cell.type === 'shared')
            ? cell.text
            : null;
        },
      };
    }
    return memo.text(sheet, row, col);
  }

  /** The retained value of a cell while the committed cell keeps the formula of its proof. */
  function priorOf(sheet: SheetId, row: number, col: number): Prior | null {
    if (!inGrid(row, MAX_ROWS) || !inGrid(col, MAX_COLS)) return null;
    const entry = prior.get(sheet)?.get(cellKey(row, col));
    const snapshot = committed.snapshot;
    if (!entry || !snapshot) return null;
    // Publication checked each retained x:f (CT_CellFormula, ECMA-376 Part 1,
    // 18.3.1.40). After one input edit, check the changed cell or restored row
    // once. Opening a new formula source here would visit every row before the
    // graph can reuse its index. This value remains previous until publication.
    if (published?.snapshot === snapshot) return entry;
    if (published && (priorFormulasKept ??= keepsPriorFormulas(published.snapshot, snapshot)))
      return entry;
    return formulaOf(snapshot, sheet, row, col) === entry.formula ? entry : null;
  }

  /**
   * The retained values after a publication on `snapshot`: every new current value, then the
   * older values of cells that are unsupported or missing now and keep their formula text, most
   * recent first while the cell count stays within `maxResults` and the string text within
   * `maxTextUnits`. A run is bounded by the same limits, so a new value is never dropped for an
   * older one: only the least recent older values go when the map is full.
   */
  function* mergePrior(run: Run, snapshot: WorkbookSnapshot, sequence: number) {
    const next = new Map<SheetId, Map<number, Prior>>();
    let count = 0;
    let units = 0;
    const put = (sheet: SheetId, key: number, entry: Prior) => {
      let cells = next.get(sheet);
      if (!cells) next.set(sheet, (cells = new Map()));
      cells.set(key, entry);
      count += 1;
      units += entry.units;
    };
    for (const [sheet, cells] of run.staged)
      for (const [key, outcome] of cells) {
        yield;
        // A value that no cell can hold leaves the older value of the cell in place.
        if (outcome.kind === 'current' && cacheable(outcome.value)) {
          const formula = run.formulas.get(sheet)!.get(key)!;
          const value = outcome.value;
          const charge = value.kind === 'string' ? value.text.length : 0;
          put(sheet, key, Object.freeze({ formula, value, sequence, units: charge }));
        }
      }
    const cacheableCount = count;
    const older: { sheet: SheetId; key: number; entry: Prior }[] = [];
    for (const [sheet, cells] of prior)
      for (const [key, entry] of cells) {
        yield;
        if (next.get(sheet)?.has(key)) continue;
        const { row, col } = keyAddress(key);
        if (formulaOf(snapshot, sheet, row, col) === entry.formula)
          older.push({
            sheet,
            key,
            entry: priorSequence ? { ...entry, sequence: priorSequence } : entry,
          });
      }
    const byAge = yield* ordered(
      older,
      (a, b) => b.entry.sequence - a.entry.sequence || a.key - b.key
    );
    for (const { sheet, key, entry } of byAge) {
      yield;
      if (count >= limits.maxResults) break;
      if (units + entry.units > limits.maxTextUnits) continue;
      put(sheet, key, entry);
    }
    return {
      units,
      complete: cacheableCount === run.count && count === cacheableCount,
      apply: () => {
        prior = next;
        priorSequence = 0;
      },
    };
  }

  // The predecessor contains exactly the cacheable current values. Check
  // the total text charge after replacements, then change only private
  // retained entries at commit. No earlier publication reads this map.
  function* updatePrior(run: Run, sequence: number) {
    let units = priorUnits;
    const writes: { cells: Map<number, Prior>; key: number; entry: Prior }[] = [];
    for (const [sheet, staged] of run.staged) {
      const cells = prior.get(sheet);
      if (!cells) return;
      for (const [key, outcome] of staged) {
        yield;
        const old = cells.get(key);
        if (
          !old ||
          old.formula !== run.formulas.get(sheet)?.get(key) ||
          outcome.kind !== 'current' ||
          !cacheable(outcome.value)
        )
          return;
        const value = outcome.value;
        const charge = value.kind === 'string' ? value.text.length : 0;
        units += charge - old.units;
        writes.push({
          cells,
          key,
          entry: Object.freeze({ formula: old.formula, value, sequence, units: charge }),
        });
      }
    }
    return {
      units,
      complete: true,
      apply: () => {
        for (const { cells, key, entry } of writes) cells.set(key, entry);
        priorSequence = sequence;
      },
    };
  }

  /**
   * The checks of a run, in order: the ledger, the ticket, the session generation, the lease, the
   * revision, the snapshot. A run that fails a later check ends with it.
   */
  function live(ticket: RunTicket): 'live' | LedgerRefusalCode {
    if (closed) return 'closed';
    if (!tickets.has(ticket)) return 'unknown-run';
    if (!running || running.ticket !== ticket) return 'run-ended';
    const id = ticket.identity;
    if (id.generation !== generation) return 'wrong-generation';
    if (id.writerToken !== writerToken) return 'wrong-lease';
    if (id.revision !== committed.revision) return 'stale-revision';
    if (ticket.snapshot !== committed.snapshot) return 'wrong-snapshot';
    return 'live';
  }

  /** `live`, and the end of the run when a later check fails. */
  function guard(ticket: RunTicket): LedgerRefusal | undefined {
    const state = live(ticket);
    if (state === 'live') return undefined;
    if (state === 'wrong-lease') finish('lease-lost');
    else if (state === 'stale-revision' || state === 'wrong-snapshot') finish('superseded');
    else if (state === 'wrong-generation') finish('rejected');
    return refuse(state);
  }

  /** Reject the run of `ticket` and refuse with `code`. */
  function reject(code: LedgerRefusalCode): LedgerRefusal {
    finish('rejected');
    return refuse(code);
  }

  function stage(ticket: RunTicket, results: Iterable<SuppliedResult>) {
    if (staging) return refuse('busy');
    const bad = guard(ticket);
    if (bad) return bad;
    staging = true;
    const run = running!;
    try {
      return stageAll(run, ticket, results);
    } catch {
      // The supplied results stopped with a fault: the run cannot be complete, so it is rejected.
      if (running === run && !closed) return reject('source-failed');
      return refuse(closed ? 'closed' : 'source-failed');
    } finally {
      staging = false;
    }
  }

  function stageAll(run: Run, ticket: RunTicket, results: Iterable<SuppliedResult>) {
    const made = provenCellSource(ticket.snapshot, null);
    if (!made.ok) return reject('wrong-snapshot');
    const source = made.source;
    const sheets = new Set(ticket.snapshot.sheets.map((s) => s.id));
    let staged = 0;
    for (const given of results) {
      // The iterable can call back into the ledger: a closed ledger or an ended run stops here.
      if (closed || running !== run) return refuse(closed ? 'closed' : 'run-ended');
      // Each field is read once: every check and the stored outcome use the same values.
      const { sheet, row, col, formula, result } = given;
      if (run.count >= limits.maxResults) return reject('too-many-results');
      if (typeof sheet !== 'string' || !sheets.has(sheet)) return reject('not-formula');
      if (!inGrid(row, MAX_ROWS) || !inGrid(col, MAX_COLS)) return reject('not-formula');
      const value = checkedResult(result);
      if (!value) return reject('bad-result');
      if (value.kind === 'string') {
        run.textUnits += value.text.length;
        if (run.textUnits > limits.maxTextUnits) return reject('too-many-results');
      }
      // The proven source gives report output and disagreeing branches as `unknown`.
      const cell = source.cell(sheet, row, col);
      if (cell.kind !== 'formula' || (cell.type !== 'normal' && cell.type !== 'shared'))
        return reject('not-formula');
      if (typeof formula !== 'string' || formula !== cell.text) return reject('wrong-formula');
      let cells = run.staged.get(sheet);
      if (!cells) run.staged.set(sheet, (cells = new Map()));
      const key = cellKey(row, col);
      if (cells.has(key)) return reject('duplicate-result');
      cells.set(
        key,
        Object.freeze(
          value.kind === 'unsupported'
            ? { kind: 'unsupported' as const, result: value }
            : { kind: 'current' as const, value }
        )
      );
      let texts = run.formulas.get(sheet);
      if (!texts) run.formulas.set(sheet, (texts = new Map()));
      texts.set(key, formula);
      run.count += 1;
      staged += 1;
    }
    if (closed || running !== run) return refuse(closed ? 'closed' : 'run-ended');
    c.staged += staged;
    return { ok: true as const, staged };
  }

  function publish(ticket: RunTicket, maxFormulas = Number.MAX_SAFE_INTEGER): Published {
    const ready = finishScan(prepare(ticket, maxFormulas));
    return ready.ok ? ready.commit() : ready;
  }

  function* prepare(ticket: RunTicket, maxFormulas: number): Generator<void, Prepared> {
    if (staging) return refuse('busy');
    const bad = guard(ticket);
    if (bad) return bad;
    const run = running!;
    // Staging is append-only. A later addition makes both a suspended
    // preparation and its commit obsolete. The same ticket can try again.
    const count = run.count;
    const changed = () =>
      guard(ticket) ?? (staging || count !== run.count ? refuse('busy') : undefined);
    const update = refreshFor(ticket);
    if (update && (update.previous !== published || update.count !== count))
      return reject('proof-refused');
    const built = update
      ? yield* updatedGeneration(
          ticket.identity,
          nextSequence,
          ticket.snapshot,
          update.previous,
          run.staged
        )
      : yield* generationSteps(
          ticket.identity,
          nextSequence,
          ticket.snapshot,
          run.staged,
          limits.maxScan
        );
    const stale = changed();
    if (stale) return stale;
    if (!built.ok) return reject(built.code);
    // A worker must be able to describe the generation in its bounded
    // response. Reject before changing either the sequence or the proof.
    const { current, missing, unsupported } = built.generation.counts;
    if (!Number.isSafeInteger(maxFormulas) || current + missing + unsupported > maxFormulas)
      return reject('too-many-results');
    const retained = update
      ? yield* updatePrior(run, built.generation.sequence)
      : yield* mergePrior(run, ticket.snapshot, built.generation.sequence);
    const latest = changed();
    if (latest) return latest;
    if (!retained) return reject('proof-refused');
    if (retained.units > limits.maxTextUnits) return reject('too-many-results');
    return {
      ok: true,
      commit: () => {
        const expired = changed();
        if (expired) return expired;
        nextSequence += 1;
        c.scanned += built.scanned;
        c.published += 1;
        // The swap: one assignment each, after every check.
        retained.apply();
        priorUnits = retained.units;
        if (retained.complete) allowRefresh(built.generation);
        published = built.generation;
        finish('published');
        return { ok: true as const, generation: built.generation };
      },
    };
  }

  function activity(): LedgerActivity {
    if (closed) return 'idle';
    if (running && running.ticket.identity.revision === committed.revision) return 'calculating';
    return requested === committed.revision ? 'queued' : 'idle';
  }

  /** How the last run of the committed revision ended without publication, or null. */
  function lastEnd(): RunEnd | 'rejected' | null {
    if (!last || last.revision !== committed.revision || last.end === 'published') return null;
    return last.end;
  }

  /**
   * Whether the committed snapshot can hold a formula cell: one step of its formula list, then the
   * conservative tests of the generation for a formula that the source does not give and for a
   * sheet that is not a modeled worksheet.
   */
  function hasFormulas(): boolean {
    const snapshot = committed.snapshot;
    const base = snapshot ? snapshotCellSource(snapshot) : undefined;
    if (!snapshot || !base) return true;
    for (const _ of base.formulas()) return true;
    return unseenFormulaSheets(snapshot).size > 0 || otherSheetsMayHoldFormulas(snapshot);
  }

  /**
   * A current generation of the committed revision with no missing result, and a scan that did
   * not stop at its limit: nothing to run.
   */
  const settled = (g: ResultGeneration | null) =>
    isCurrent(g) && g.counts.missing === 0 && !g.scanLimited;

  const ledger: ResultLedger = {
    observe(view) {
      if (closed) return refuse('closed');
      const revision = view.revision as number as LogicalRevision;
      if (revision === committed.revision) {
        if (view.snapshot !== committed.snapshot) return refuse('revision-order');
        return { ok: true, advanced: false };
      }
      if (!(revision > committed.revision)) return refuse('revision-order');
      committed = { revision, snapshot: view.snapshot };
      priorFormulasKept = undefined;
      // An explicit request that has not published covers the later edits too: the next run
      // takes the union of the unpublished invalidations (spec "A later edit overtakes calculation").
      if (requested !== null) requested = revision;
      return { ok: true, advanced: true };
    },
    request(refresh = false) {
      if (closed) return refuse('closed');
      if (!committed.snapshot) return refuse('no-snapshot');
      c.requests += 1;
      if (!refresh && settled(published)) return { ok: true, state: 'current' };
      // A request that the running run already covers is the same request; any other is new.
      if (running?.ticket.identity.revision !== committed.revision) epoch += 1;
      requested = committed.revision;
      return { ok: true, state: activity() === 'calculating' ? 'calculating' : 'queued' };
    },
    begin() {
      if (closed) return refuse('closed');
      if (running) return refuse('busy');
      const snapshot = committed.snapshot;
      if (!snapshot) return refuse('no-snapshot');
      if (requested !== committed.revision) return refuse('not-requested');
      const ticket: RunTicket = Object.freeze({
        identity: Object.freeze({
          generation,
          writerToken,
          revision: committed.revision,
          runId: nextRun as RunId,
        }),
        snapshot,
      });
      nextRun += 1;
      tickets.add(ticket);
      running = { ticket, staged: new Map(), formulas: new Map(), epoch, count: 0, textUnits: 0 };
      c.runs += 1;
      return { ok: true, ticket };
    },
    check: live,
    stage,
    prepare,
    publish,
    end(ticket, end) {
      if (closed) return refuse('closed');
      if (!tickets.has(ticket)) return refuse('unknown-run');
      if (!running || running.ticket !== ticket) return refuse('run-ended');
      if (staging) return refuse('busy');
      if (
        end !== 'superseded' &&
        end !== 'cancelled' &&
        end !== 'timeout' &&
        end !== 'worker-lost' &&
        end !== 'withdrawn'
      )
        return refuse('bad-argument');
      finish(end);
      return { ok: true };
    },
    lease(token, held) {
      if (closed) return refuse('closed');
      if (!isCount(token, 1) || token <= writerToken) return refuse('bad-argument');
      writerToken = token;
      if (!held) ledger.dispose();
      return { ok: true };
    },
    published: () => published,
    retained(pin) {
      const verified = ledger.verifySave(pin);
      if (verified !== 'ok') return refuse(verified);
      const now = isCurrent(published) ? published : null;
      const out: RetainedResult[] = [];
      for (const s of pin.snapshot.sheets) {
        const cells = prior.get(s.id);
        if (!cells) continue;
        for (const key of [...cells.keys()].sort((a, b) => a - b)) {
          const { row, col } = keyAddress(key);
          // A value that is current now is the current cache, never a retained one, unless no
          // cell can hold it: the save then writes the retained value as a previous value.
          const outcome = now?.outcome(s.id, row, col);
          if (outcome?.kind === 'current' && cacheable(outcome.value)) continue;
          const { formula, value } = cells.get(key)!;
          out.push(Object.freeze({ sheet: s.id, row, col, formula, value }));
        }
      }
      return Object.freeze(out);
    },
    proof: (snapshot) =>
      !closed && isCurrent(published) && published.snapshot === snapshot ? published.proof : null,
    cell(sheet, row, col) {
      const older = closed ? null : priorOf(sheet, row, col);
      if (isCurrent(published) && !closed) {
        const outcome = published.outcome(sheet, row, col);
        if (outcome?.kind === 'current')
          return { state: 'current', value: outcome.value, sequence: published.sequence };
        if (outcome?.kind === 'unsupported')
          return {
            state: 'unsupported',
            result: outcome.result,
            sequence: published.sequence,
            previous: older?.value ?? null,
          };
      }
      const previous = older?.value ?? null;
      const now = activity();
      if (now !== 'idle') return { state: now, previous };
      const ended = lastEnd();
      if (ended === 'cancelled') return { state: 'cancelled', previous };
      if (ended !== null && ended !== 'superseded') return { state: 'failed', previous };
      if (committed.revision === baseline && previous === null) return { state: 'stored' };
      return { state: 'stale', previous };
    },
    status() {
      const current = isCurrent(published);
      return Object.freeze({
        state: closed ? 'closed' : 'open',
        revision: committed.revision,
        baseline,
        activity: activity(),
        published: published?.sequence ?? null,
        current,
        pending: committed.revision !== baseline && !current,
        last,
      });
    },
    saveFacts(calculated = false) {
      const current = !closed && isCurrent(published) ? published : null;
      const unchanged = committed.revision === baseline;
      const missing = current === null && (calculated || !unchanged) && hasFormulas();
      const pending = missing && !unchanged;
      const lost = missing && calculated;
      return Object.freeze({
        open: !closed,
        revision: committed.revision,
        unchanged,
        current,
        pending,
        lost,
        activity: activity(),
        lastEnd: lastEnd(),
        settings: committed.snapshot ? (calcSettings(committed.snapshot) ?? null) : null,
      });
    },
    savePin() {
      const snapshot = committed.snapshot;
      if (closed || !snapshot) return null;
      return Object.freeze({
        generation,
        writerToken,
        revision: committed.revision,
        snapshot,
        sequence: published?.sequence ?? null,
      });
    },
    verifySave(pin) {
      if (closed) return 'closed';
      if (pin.generation !== generation) return 'wrong-generation';
      if (pin.writerToken !== writerToken) return 'wrong-lease';
      if (pin.revision !== committed.revision) return 'stale-revision';
      if (pin.snapshot !== committed.snapshot) return 'wrong-snapshot';
      if (pin.sequence !== undefined && pin.sequence !== (published?.sequence ?? null))
        return 'republished';
      return 'ok';
    },
    counters: () => Object.freeze({ ...c, refused: Object.freeze({ ...c.refused }) }),
    dispose() {
      if (closed) return;
      if (running) finish('lease-lost');
      closed = true;
      // A closed ledger offers no activity and keeps no request or prior value.
      requested = null;
      prior = new Map();
      memo = null;
    },
  };
  return ledger;
}
