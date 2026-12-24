/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The save copy of a connected session (server task 2.4; design section 5, "Save and recovery").
// It joins the result ledger (`workbook-results/`) and the typed save-copy store of core, and
// returns the bytes to publish. It never changes the live store: it reads the committed view and
// the checkpoint bytes of the writer, which are the save copy of the live store at its committed
// revision (`saveXlsx(store.saveCopy())`, with the pivot cache flags of the session).
//
// 1. A closed ledger (a lost lease) saves nothing, before any decision: it can neither calculate
//    nor pin a save.
// 2. The save policy decides (`decideSave`). A decision that writes nothing returns as it is: no
//    run starts, no byte is read or written.
// 3. The pin (`savePin`) fixes the session generation, the lease token, the logical revision and
//    the snapshot. The view and the checkpoint of the writer must be of that revision and
//    snapshot: the checkpoint names its snapshot, and another one is refused (`pin-mismatch`).
//    The retained results of the ledger (`retained`) are read for the same pin: the
//    last verified value of each formula, which the plan writes as a previous value of an
//    unresolved cell with the same formula (`workbook-results/save-plan.ts`).
// 4. An unchanged round trip, or an edit with no formula, saves the checkpoint bytes as they are.
// 5. Otherwise the checkpoint bytes open as the pinned package, within the zip limits of core.
//    `createSaveCopyStore` makes a disposable store over it, and one `cachedResultsWrite` puts the
//    typed caches and the flags of `x:calcPr` (`CT_CalcPr`, ECMA-376 Part 1, 18.2.2) and
//    `x:sheetCalcPr` (`CT_SheetCalcPr`, 18.3.1.79) on it, at base revision 0. A refusal of core
//    writes nothing; a refused cell or sheet falls back to an incomplete write, bounded
//    (`cache-write-fallback.ts`). `saveXlsx` serializes the store package, and the store is
//    dropped. A workbook whose `x:calcPr` the write cannot update without doubt
//    (`calc-properties.ts`) takes no cache write: a save with a plan is refused
//    (`ambiguous-calc-properties`), also after an explicit run on an unchanged revision, whose
//    values the checkpoint bytes do not hold. A save with no plan (step 4) returns those bytes.
//    A worksheet with such an `x:sheetCalcPr` keeps its flag and its cells
//    (`cached-results-of.ts`).
// 6. The output is at most `maxOutputBytes` (1 GiB by default: design section 6, "Storage"), and
//    the pin is checked again before the bytes return: the committed view of the source, after
//    the image is made and again at the end, then the ledger (`verifySave`), then the decision
//    of the facts at that time. A save whose revision, lease or snapshot moved, or whose source
//    closed, returns no bytes, also before the ledger observes the change. A run that ended in
//    the meantime without publication changes the decision: the new one returns, with no bytes.
// 7. A generation that publishes after the pin changes the current and the retained values
//    together: the pin then refuses the save (`republished`), so one save never mixes two
//    generations.
import {
  createSaveCopyStore,
  readXlsxCounted,
  saveXlsx,
  workbookIndex,
  xmlPartOf,
  type OpRejection,
  type ZipLimits,
} from '@xlsx-editor.dev/core/store';
import type { ResultLedger } from '../workbook-results/ledger';
import { decideSave, type SaveDecision, type SaveRequest } from '../workbook-results/save-policy';
import { cacheWritePlan, type CacheWritePlan } from '../workbook-results/save-plan';
import type { LedgerRefusalCode, ResultIdentity } from '../workbook-results/types';
import type { WorkbookWriter } from '../workbook-writer/writer';
import { writeWithFallback, type RefusedCell } from './cache-write-fallback';
import { calcPropertyAmbiguous } from './calc-properties';
import { cachedResultsOf, type UncachedCell } from './cached-results-of';

/** The most bytes of one saved file: one temporary save slot (design section 6). */
export const MAX_SAVE_BYTES = 1024 * 1024 * 1024;

/** What the save reads of the writer: its committed view and its checkpoint image. */
export type SaveSource = Pick<WorkbookWriter, 'view' | 'checkpoint'>;

export interface SaveCopyLimits {
  /** At most `MAX_SAVE_BYTES`, for the checkpoint and for the output. */
  readonly maxOutputBytes?: number;
  /** The zip limits of the read of the checkpoint bytes. The defaults of core when absent. */
  readonly zip?: ZipLimits;
}

export type SaveCopyResult =
  | {
      readonly ok: true;
      /** `none`: the checkpoint bytes; `current` or `kept`: a save copy with a cache write. */
      readonly caches: 'none' | 'current' | 'kept';
      readonly bytes: Uint8Array;
      readonly revision: number;
      /** The generation whose values the file holds, or null. */
      readonly results: ResultIdentity | null;
      /** The file records incomplete calculation; null: its flags are as the checkpoint holds them. */
      readonly incomplete: boolean | null;
      /** The caches written, previous values included. */
      readonly written: number;
      /** The previous values written: last verified values that are not current. */
      readonly previous: number;
      /** The plan's cells that keep their prior cache, or null with no plan. */
      readonly unresolved: CacheWritePlan['unresolved'] | null;
      /** Values of the plan that the file does not hold (`UncachedCell`). */
      readonly uncached: readonly UncachedCell[];
      /** Distinct plan cells skipped by the mapper or refused by the writer. */
      readonly uncachedCount: number;
      /** Cells whose write core refused: each keeps its prior cache and markup. */
      readonly refused: readonly RefusedCell[];
    }
  /** The policy writes nothing: calculate first, a calculation is required, or a refusal. */
  | { readonly ok: false; readonly stage: 'decision'; readonly decision: SaveDecision }
  | {
      readonly ok: false;
      readonly stage: 'pin';
      readonly code:
        LedgerRefusalCode | 'no-checkpoint' | 'pin-mismatch' | 'bad-plan' | 'wrong-generation';
    }
  | { readonly ok: false; readonly stage: 'read'; readonly code: 'unreadable-checkpoint' }
  | {
      readonly ok: false;
      readonly stage: 'write';
      /** A refusal of core, or a workbook `x:calcPr` that the write cannot update without doubt. */
      readonly code: OpRejection['code'] | 'ambiguous-calc-properties';
      readonly subject?: string;
    }
  | { readonly ok: false; readonly stage: 'size'; readonly code: 'too-large' | 'bad-limit' };

/** A writer revision and a logical revision are the same count under two brands. */
const sameRevision = (a: number, b: number): boolean => a === b;

/** Whether `a` saves the same way as the save `b`: the same caches, generation and flags. */
function sameDecision(a: SaveDecision, b: Extract<SaveDecision, { action: 'save' }>): boolean {
  if (a.action !== 'save' || a.caches !== b.caches) return false;
  if (a.caches === 'current' && b.caches === 'current')
    return a.generation === b.generation && a.incomplete === b.incomplete;
  if (a.caches === 'none' && b.caches === 'none') return a.reason === b.reason;
  return a.caches === 'kept' && b.caches === 'kept' && a.reason === b.reason;
}

const isCount = (v: unknown, min: number): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v >= min;

/** The save of the committed revision of `source` under `request`, with the results of `ledger`. */
export function saveWorkbookCopy(
  source: SaveSource,
  ledger: ResultLedger,
  request: SaveRequest,
  limits: SaveCopyLimits = {}
): SaveCopyResult {
  const maxBytes = limits.maxOutputBytes ?? MAX_SAVE_BYTES;
  if (!isCount(maxBytes, 1) || maxBytes > MAX_SAVE_BYTES)
    return { ok: false, stage: 'size', code: 'bad-limit' };
  // A closed ledger offers no action: closure comes before the decision.
  if (ledger.status().state === 'closed') return { ok: false, stage: 'pin', code: 'closed' };
  const facts = ledger.saveFacts(request.calculated);
  const decision = decideSave(facts, request);
  if (decision.action !== 'save') return { ok: false, stage: 'decision', decision };

  const pin = ledger.savePin();
  if (!pin) return { ok: false, stage: 'pin', code: 'closed' };
  /** Whether the committed view of the source is still the one of the pin. */
  const sourceAtPin = (): boolean => {
    const view = source.view();
    return !!view && view.snapshot === pin.snapshot && sameRevision(view.revision, pin.revision);
  };
  if (!sourceAtPin()) return { ok: false, stage: 'pin', code: 'stale-revision' };
  const image = source.checkpoint();
  if (!image) return { ok: false, stage: 'pin', code: 'no-checkpoint' };
  // The source can commit or close while it makes the image, before the ledger observes it.
  if (!sourceAtPin()) return { ok: false, stage: 'pin', code: 'stale-revision' };
  if (!sameRevision(image.revision, pin.revision))
    return { ok: false, stage: 'pin', code: 'stale-revision' };
  // The image must be of the pinned snapshot: bytes of another writer, or of a reopened one, at
  // the same revision number are not the pinned package.
  if (image.snapshot !== pin.snapshot) return { ok: false, stage: 'pin', code: 'pin-mismatch' };
  if (image.bytes.byteLength > maxBytes) return { ok: false, stage: 'size', code: 'too-large' };

  // The last verified values, for the same pin: the ledger checks the pin, the plan checks each
  // formula against the pinned snapshot.
  const retained = decision.caches === 'none' ? [] : ledger.retained(pin);
  if ('ok' in retained) return { ok: false, stage: 'pin', code: retained.code };
  const planned = cacheWritePlan(decision, pin, retained);
  if (!planned.ok)
    return {
      ok: false,
      stage: 'pin',
      code: planned.code === 'wrong-generation' ? planned.code : 'pin-mismatch',
    };
  const plan = planned.plan;

  /** The bytes, after the pin is checked again. */
  const done = (
    bytes: Uint8Array,
    fields: Omit<Extract<SaveCopyResult, { ok: true }>, 'ok' | 'bytes' | 'revision'>
  ): SaveCopyResult => {
    // The source first: a commit or a disposal that the ledger has not observed yet moves it.
    if (!sourceAtPin()) return { ok: false, stage: 'pin', code: 'stale-revision' };
    const verified = ledger.verifySave(pin);
    if (verified !== 'ok') return { ok: false, stage: 'pin', code: verified };
    // A run can end while the save runs, for example in the callback of the image: the decision
    // of the facts now must still be this save, or the bytes do not return.
    const now = decideSave(ledger.saveFacts(request.calculated), request);
    if (!sameDecision(now, decision)) return { ok: false, stage: 'decision', decision: now };
    return { ok: true, bytes, revision: pin.revision, ...fields };
  };

  if (!plan)
    return done(image.bytes, {
      caches: 'none',
      results: null,
      incomplete: null,
      written: 0,
      previous: 0,
      unresolved: null,
      uncached: [],
      uncachedCount: 0,
      refused: [],
    });

  const read = readXlsxCounted(image.bytes, limits.zip);
  if (!read.result.ok || read.counts.inflation !== 'complete')
    return { ok: false, stage: 'read', code: 'unreadable-checkpoint' };
  const pinned = read.result.pkg;
  const book = workbookIndex(pinned);
  // A plan writes caches or flags: also after an explicit run on an unchanged revision, whose
  // values the checkpoint does not hold. With no certain place for them, nothing is saved.
  if (calcPropertyAmbiguous(book ? xmlPartOf(pinned, book.mainPart)?.root : undefined, 'calcPr'))
    return { ok: false, stage: 'write', code: 'ambiguous-calc-properties' };
  const mapped = cachedResultsOf(plan, pinned);
  if (!mapped.ok) return { ok: false, stage: 'pin', code: mapped.code };
  const store = createSaveCopyStore(pinned);
  const written = writeWithFallback(store, mapped.results);
  if (!written.ok) {
    const { code, subject } = written.rejection;
    return { ok: false, stage: 'write', code, ...(subject === undefined ? {} : { subject }) };
  }
  const bytes = saveXlsx(store.package);
  if (bytes.byteLength > maxBytes) return { ok: false, stage: 'size', code: 'too-large' };
  // A refused cell leaves the write: it is neither written nor, when it was one, a previous value.
  const dropped = new Set(written.refused.map((r) => `${r.sheet}!${r.ref}`));
  let lost = 0;
  let lostPrevious = 0;
  let uncachedCount = mapped.uncached.length;
  for (const w of mapped.cells)
    if (w.written && dropped.has(w.at)) {
      lost += 1;
      if (!w.skipped) uncachedCount += 1;
      if (w.previous) lostPrevious += 1;
    }
  return done(bytes, {
    caches: decision.caches,
    results: plan.results,
    incomplete: !written.results.workbookCurrent,
    written: mapped.written - lost,
    previous: mapped.previous - lostPrevious,
    unresolved: plan.unresolved,
    uncached: mapped.uncached,
    uncachedCount,
    refused: written.refused,
  });
}
