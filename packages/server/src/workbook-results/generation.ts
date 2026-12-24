/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// One immutable published result generation (server task 2.4; design section 2, step 5: "Publish
// an immutable result layer outside the tree"). It is built once, at publication, from the
// staged results of one run, and never changes.
//
// - The current typed values become a proof layer of the pinned snapshot (`proofLayer` of
//   `workbook-source/proven-source.ts`), so later runs and the read path take them as proven. An
//   unsupported result is a diagnostic and is not proven. An imported cache is never a staged
//   result, so it is never proven (design section 3: "An imported cache alone supplies no proof").
// - Completion is proven by one scan of the formula cells of the snapshot (`x:f`, `CT_CellFormula`,
//   ECMA-376 Part 1, 18.3.1.40), bounded by `maxScan`. A sheet is complete when each of its formula
//   cells is current; the workbook is complete when every sheet is. A formula cell that a run
//   cannot calculate (report output, branches that disagree, an array or data table formula, a
//   sheet the source cannot give) has no result, so its sheet stays incomplete. A scan that stops
//   at its limit proves nothing: every sheet stays incomplete. A worksheet whose part holds a
//   formula that the source does not give (`unseen-formulas.ts`) stays incomplete too.
// - A sheet that is not a modeled worksheet has no formula cells in the snapshot source, but its
//   part can hold some: a macro sheet kept as bytes. It is incomplete unless its part is absent,
//   is not XML, or is a Chartsheet Part (Part 1, 12.3.2) or a Dialogsheet Part (12.3.7), whose
//   roots hold no cells. This is the rule of the save-copy store of core, which refuses to record
//   a complete workbook otherwise; a parsed part with no formula counts as incomplete too.
import {
  MAX_COLS,
  MAX_ROWS,
  cellKey,
  contentTypeOf,
  keyAddress,
  partOf,
} from '@xlsx-editor.dev/core/store';
import type { SheetId } from '../formula-engine/source';
import { finishScan } from '../workbook-source/steps';
import { ordered } from './order';
import {
  proofLayerSteps,
  replaceProofSteps,
  type ProofEntry,
  type ProofLayer,
} from '../workbook-source/proven-source';
import { snapshotCellSource } from '../workbook-source/sheet-reader';
import { snapshotState, type WorkbookSnapshot } from '../workbook-source/snapshot';
import { unseenSheetSteps } from './unseen-formulas';
import type {
  CellOutcome,
  GenerationCounts,
  ResultGeneration,
  ResultIdentity,
  SheetCompletion,
} from './types';

/** The staged outcomes of one run: by sheet id, then by cell key. */
export type StagedOutcomes = ReadonlyMap<SheetId, ReadonlyMap<number, CellOutcome>>;

export type BuildResult =
  | { readonly ok: true; readonly generation: ResultGeneration; readonly scanned: number }
  | { readonly ok: false; readonly code: 'proof-refused' };

/** A 0-based index below `max`: a cell key of another cell never aliases it. */
export const inGrid = (n: unknown, max: number): n is number =>
  typeof n === 'number' && Number.isInteger(n) && n >= 0 && n < max;

/** The media types of the sheet parts whose roots hold no cells, in ASCII lower case. */
const CELL_FREE_SHEETS: ReadonlySet<string> = new Set([
  'application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml',
  'application/vnd.openxmlformats-officedocument.spreadsheetml.dialogsheet+xml',
]);

const asciiLower = (s: string) => s.replace(/[A-Z]/g, (c) => c.toLowerCase());

/** Whether the part of a sheet that is not a modeled worksheet can hold formula cells. */
function otherSheetMayHoldFormula(snapshot: WorkbookSnapshot, ordinal: number): boolean {
  const state = snapshotState(snapshot);
  const partName = state?.book.sheets[ordinal]?.partName;
  if (!state || !partName || !partOf(state.pkg, partName)) return false;
  const type = contentTypeOf(state.pkg, partName);
  // A content type can carry parameters after `;`: the media type alone decides.
  const media = type === undefined ? undefined : asciiLower(type.split(';')[0]!.trim());
  return media === undefined || (!CELL_FREE_SHEETS.has(media) && media.endsWith('xml'));
}

/**
 * Whether a sheet of `snapshot` that is not a modeled worksheet can hold a formula cell. The same
 * conservative test makes such a sheet incomplete in a generation, so pending work and completion
 * agree (an opaque worksheet with the only formula of the workbook is pending work).
 */
export function otherSheetsMayHoldFormulas(snapshot: WorkbookSnapshot): boolean {
  return snapshot.sheets.some((s) => !s.worksheet && otherSheetMayHoldFormula(snapshot, s.ordinal));
}

// A cell key retains the row and column of x:c/@r (CT_Cell, ST_CellRef,
// ECMA-376 Part 1, 18.3.1.4 and 18.18.7). Store a sheet ID only once.
interface Positions {
  readonly size: number;
  readonly groups: readonly { sheet: SheetId; keys: readonly number[] }[];
}

// Keep only the ordered positions, never the earlier generation or its snapshot.
const orderOf = new WeakMap<ResultGeneration, Positions>();

function fromProof(
  identity: ResultIdentity,
  proof: ProofLayer,
  positions: Positions,
  sheets: readonly SheetCompletion[],
  scanned = 0
): ResultGeneration {
  function outcome(sheet: SheetId, row: number, col: number): CellOutcome | undefined {
    const value = proof.get(sheet, row, col);
    return value && Object.freeze({ kind: 'current' as const, value });
  }
  const generation: ResultGeneration = Object.freeze({
    identity,
    sequence: proof.generation,
    snapshot: proof.snapshot,
    proof,
    complete: true,
    scanLimited: false,
    sheets,
    counts: Object.freeze({ current: proof.size, unsupported: 0, missing: 0, scanned }),
    outcome,
    *outcomes() {
      for (const { sheet, keys } of positions.groups) {
        for (const key of keys) {
          const { row, col } = keyAddress(key);
          yield Object.freeze({ sheet, row, col, outcome: outcome(sheet, row, col)! });
        }
      }
    },
  });
  orderOf.set(generation, positions);
  return generation;
}

/** Reuse the verified ordering only for a complete predecessor with the
 * same x:f positions. Every supplied replacement still needs proof on
 * the new x:c (CT_CellFormula, CT_Cell, Part 1, 18.3.1.40 and 18.3.1.4). */
export function* updatedGeneration(
  identity: ResultIdentity,
  sequence: number,
  snapshot: WorkbookSnapshot,
  previous: ResultGeneration,
  given: StagedOutcomes
): Generator<void, BuildResult> {
  const positions = orderOf.get(previous);
  const refused = { ok: false, code: 'proof-refused' } as const;
  if (
    !positions ||
    !previous.complete ||
    previous.proof.size !== positions.size ||
    previous.counts.current !== positions.size
  )
    return refused;
  const entries: ProofEntry[] = [];
  for (const [sheet, cells] of given) {
    for (const [key, result] of cells) {
      yield;
      if (result.kind !== 'current') return refused;
      entries.push({ sheet, ...keyAddress(key), value: result.value });
    }
  }
  const fresh = yield* proofLayerSteps(snapshot, sequence, entries);
  if (!fresh.ok) return refused;
  const proof = yield* replaceProofSteps(previous.proof, fresh.layer);
  if (!proof) return refused;
  return {
    ok: true,
    generation: fromProof(identity, proof, positions, previous.sheets),
    scanned: 0,
  };
}

/** The generation of `staged` over `snapshot`, or a refusal of the proof layer. */
export function buildGeneration(
  identity: ResultIdentity,
  sequence: number,
  snapshot: WorkbookSnapshot,
  given: StagedOutcomes,
  maxScan: number
): BuildResult {
  return finishScan(generationSteps(identity, sequence, snapshot, given, maxScan));
}

/** The writer charges the copy, the proof, the completion scan and ordering
 * to the same budget as calculation. A stopped scan never publishes. */
export function* generationSteps(
  identity: ResultIdentity,
  sequence: number,
  snapshot: WorkbookSnapshot,
  given: StagedOutcomes,
  maxScan: number
): Generator<void, BuildResult> {
  const staged = new Map<SheetId, ReadonlyMap<number, CellOutcome>>();
  const entries: ProofEntry[] = [];
  for (const [sheet, cells] of given) {
    yield;
    const copied = new Map<number, CellOutcome>();
    for (const [key, outcome] of cells) {
      yield;
      copied.set(key, outcome);
      if (outcome.kind === 'current')
        entries.push({ sheet, ...keyAddress(key), value: outcome.value });
    }
    staged.set(sheet, copied);
  }
  const made = yield* proofLayerSteps(snapshot, sequence, entries);
  if (!made.ok) return { ok: false, code: 'proof-refused' };
  entries.length = 0;

  // The completion scan: every formula cell of the snapshot, in the order of the source.
  const base = snapshotCellSource(snapshot);
  const incomplete = new Set<SheetId>();
  let scanned = 0;
  let current = 0;
  let unsupported = 0;
  let missing = 0;
  let scanLimited = base === undefined;
  if (base)
    for (const place of base.formulaSteps?.() ?? base.formulas()) {
      yield;
      if (!place) continue;
      if (scanned >= maxScan) {
        scanLimited = true;
        break;
      }
      scanned += 1;
      const outcome = place.available
        ? staged.get(place.sheet)?.get(cellKey(place.row, place.col))
        : undefined;
      if (outcome?.kind === 'current') current += 1;
      else {
        incomplete.add(place.sheet);
        if (outcome?.kind === 'unsupported') unsupported += 1;
        else missing += 1;
      }
    }
  const unseen = yield* unseenSheetSteps(snapshot);
  const sheets: SheetCompletion[] = [];
  for (const s of snapshot.sheets) {
    yield;
    if (unseen.has(s.id) || (!s.worksheet && otherSheetMayHoldFormula(snapshot, s.ordinal)))
      incomplete.add(s.id);
    sheets.push(
      Object.freeze({
        ordinal: s.ordinal,
        id: s.id,
        complete: !scanLimited && !incomplete.has(s.id),
      })
    );
  }
  Object.freeze(sheets);
  const counts: GenerationCounts = Object.freeze({ current, unsupported, missing, scanned });

  // The outcomes in sheet order, then row, then column: a cell key orders rows first.
  const groups: { sheet: SheetId; keys: readonly number[] }[] = [];
  let size = 0;
  for (const s of snapshot.sheets) {
    yield;
    const cells = staged.get(s.id);
    if (!cells) continue;
    const keys: number[] = [];
    let sorted = true;
    for (const key of cells.keys()) {
      yield;
      if (keys.length && key < keys[keys.length - 1]!) sorted = false;
      keys.push(key);
    }
    const sortedKeys = sorted ? keys : yield* ordered(keys, (a, b) => a - b);
    groups.push({ sheet: s.id, keys: sortedKeys });
    size += sortedKeys.length;
  }
  // Keep only one set of verified values after a complete scan. A partial
  // run still needs its diagnostics, which the proof deliberately omits.
  if (!scanLimited && incomplete.size === 0 && size === current && made.layer.size === size) {
    const generation = fromProof(identity, made.layer, { size, groups }, sheets, scanned);
    return { ok: true, generation, scanned };
  }

  const generation: ResultGeneration = Object.freeze({
    identity,
    sequence,
    snapshot,
    proof: made.layer,
    complete: !scanLimited && incomplete.size === 0,
    scanLimited,
    counts,
    sheets,
    outcome: (sheet: SheetId, row: number, col: number) =>
      inGrid(row, MAX_ROWS) && inGrid(col, MAX_COLS)
        ? staged.get(sheet)?.get(cellKey(row, col))
        : undefined,
    *outcomes() {
      for (const { sheet, keys } of groups) {
        for (const key of keys) {
          const { row, col } = keyAddress(key);
          yield Object.freeze({ sheet, row, col, outcome: staged.get(sheet)!.get(key)! });
        }
      }
    },
  });
  return { ok: true, generation, scanned };
}
