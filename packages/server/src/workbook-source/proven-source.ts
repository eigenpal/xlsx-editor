/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The calculation source of a snapshot (server task 2.2, design section 3): "An imported cache
// alone supplies no proof." A run reads a formula cell outside its reach by the value of that
// cell, so this source gives such a value only when a proof layer of the same snapshot holds it.
//
// - The cached `x:v` of a formula cell (`CT_Cell`, ECMA-376 Part 1, 18.3.1.4; 18.3.1.96: "the last
//   calculated result of the formula") is an imported cache. Its `stored` becomes the proven
//   value, or null, so a reader gets `unknown-input` with the cell as the subject.
// - `fullCalcOnLoad` and `calcCompleted` (`CT_CalcPr`, 18.2.2; `CT_SheetCalcPr`, 18.3.1.79) are
//   flags of the file. A flag never makes a value proven.
// - A position inside the output of a pivot table (`x:location/@ref`, `CT_Location`, 18.10.1.49)
//   is written by a report refresh, not by a user, and core cannot tell whether it is current. It
//   is `unknown`, with or without an `x:c`, with or without a formula, also when its owner is
//   ambiguous. The owner check comes before any other read. A formula there is not listed by
//   `formulas`, so no run calculates it, and no proof can name it: a report result needs the
//   report job contract (server task 7.0). A range read gives the first such position of its
//   area in sheet order as `unknown`, so a reader that stops at its first unknown input stops
//   there.
// - A formula cell whose markup-compatibility branches (ECMA-376 Part 3, 7.5) can read as
//   different contents (`wrappedDisagree`, compared once for each cell of a snapshot) is
//   `unknown` and is not listed either. The display and
//   the stored source keep the branch choice of core. A shared formula child (`@t="shared"`,
//   `CT_CellFormula`, 18.3.1.40) reads the text of its master, so a child whose master has
//   disagreeing branches or is report output is `unknown` and not listed too.
// - A proof layer belongs to one snapshot and so to one store revision. A layer of another
//   snapshot or another revision is refused, never read. A proof names a normal or shared formula
//   cell (`ST_CellFormulaType`, 18.18.6) that a run can calculate, with a value of the engine.
import { MAX_COLS, MAX_ROWS, attr, cellKey } from '@xlsx-editor.dev/core/store';
import { isResultError, type CalculatedValue } from '../formula/formula-values';
import type {
  CellArea,
  CellSource,
  FormulaCell,
  SheetId,
  SourceCell,
} from '../formula-engine/source';
import { finishScan } from './steps';
import { isInputWrite } from '../workbook-writer/input-write';
import { sharedMasterOf, snapshotCellSource } from './sheet-reader';
import {
  reportAt,
  reportIndex,
  sheetIndexOf,
  snapshotState,
  wrappedDisagree,
  type SnapshotState,
  type WorkbookSnapshot,
} from './snapshot';

/** The longest text of a proven value, in UTF-16 code units: the bound of a read value. */
export const MAX_PROOF_TEXT = 64 * 1024;

/** One proven result: a cell of a sheet of the snapshot and its value. */
export interface ProofEntry {
  readonly sheet: SheetId;
  readonly row: number;
  readonly col: number;
  readonly value: CalculatedValue;
}

/** The proven results of one result generation over one snapshot. Immutable. */
export interface ProofLayer {
  readonly snapshot: WorkbookSnapshot;
  /** The store revision of the snapshot. */
  readonly revision: number;
  /** The result generation: a positive integer. */
  readonly generation: number;
  readonly size: number;
  get(sheet: SheetId, row: number, col: number): CalculatedValue | undefined;
}

export type ProofRefusal =
  | 'unknown-snapshot'
  | 'bad-generation'
  | 'unknown-sheet'
  | 'bad-cell'
  | 'bad-value'
  | 'duplicate-cell'
  /** The cell is not a normal or shared formula that a run can calculate. */
  | 'not-formula'
  /** The cell is inside the output of a pivot table. */
  | 'report-output'
  /** The branches of the cell can read as different contents. */
  | 'ambiguous-formula';

export type ProofLayerResult =
  | { readonly ok: true; readonly layer: ProofLayer }
  | { readonly ok: false; readonly refusal: ProofRefusal };

// Dense offsets identify only existing results. A value edit copies the
// directory and the affected groups and pages. There is no chain of
// snapshots and no periodic scan after many edits to distinct cells.
const WIDTH = 64;
const GROUP = WIDTH * WIDTH;
type Pages = CalculatedValue[][][];
interface Values {
  positions: ReadonlyMap<SheetId, ReadonlyMap<number, number>>;
  pages: Pages;
}
const layers = new WeakMap<ProofLayer, Values>();
const MAX_REPLACEMENTS = 256;

function read(pages: Pages, index: number) {
  return pages[Math.floor(index / GROUP)]![Math.floor(index / WIDTH) % WIDTH]![index % WIDTH]!;
}

function* copy<T>(items: T[]) {
  const result: T[] = [];
  for (const item of items) {
    yield;
    result.push(item);
  }
  return result;
}

function issued(
  snapshot: WorkbookSnapshot,
  generation: number,
  size: number,
  values: Values
): ProofLayer {
  const layer: ProofLayer = Object.freeze({
    snapshot,
    revision: snapshot.revision,
    generation,
    size,
    get: (sheet: SheetId, row: number, col: number) => {
      if (!inGrid(row, MAX_ROWS) || !inGrid(col, MAX_COLS)) return;
      const offset = values.positions.get(sheet)?.get(cellKey(row, col));
      return offset === undefined ? undefined : read(values.pages, offset);
    },
  });
  layers.set(layer, values);
  return layer;
}

/** A larger change uses the ordinary full scan, including its text and work limits. */
export function canReplaceProof(
  previous: ProofLayer,
  next: WorkbookSnapshot,
  count: number,
  step?: () => void
): boolean {
  const values = layers.get(previous);
  return (
    !!values &&
    Number.isSafeInteger(count) &&
    count >= 0 &&
    count <= MAX_REPLACEMENTS &&
    isInputWrite(previous.snapshot, next, step)
  );
}

/** Only replace positions checked in both layers. The writer separately
 * verifies dirty coverage and the ledger checks the exact predecessor.
 * A stored x:v is never an input (ST_Xstring, Part 1, 18.3.1.96). */
export function* replaceProofSteps(
  previous: ProofLayer,
  changes: ProofLayer
): Generator<void, ProofLayer | undefined> {
  const known = layers.get(previous),
    fresh = layers.get(changes);
  if (
    !known ||
    !fresh ||
    changes.generation !== previous.generation + 1 ||
    !canReplaceProof(previous, changes.snapshot, changes.size)
  )
    return;
  const pages = changes.size ? yield* copy(known.pages) : known.pages;
  for (const [sheet, cells] of fresh.positions) {
    yield;
    for (const [key, index] of cells) {
      yield;
      const offset = known.positions.get(sheet)?.get(key);
      if (offset === undefined) return;
      const group = Math.floor(offset / GROUP),
        slot = Math.floor(offset / WIDTH) % WIDTH;
      const original = known.pages[group]!;
      if (pages[group] === original) pages[group] = yield* copy(original);
      const target = pages[group]!;
      if (target[slot] === original[slot]) target[slot] = yield* copy(original[slot]!);
      target[slot]![offset % WIDTH] = read(fresh.pages, index);
    }
  }
  return issued(changes.snapshot, changes.generation, previous.size, {
    positions: known.positions,
    pages,
  });
}

const inGrid = (n: unknown, max: number): n is number =>
  typeof n === 'number' && Number.isInteger(n) && n >= 0 && n < max;

/**
 * A value of the engine, checked field by field, as a new frozen object; undefined if not one.
 * Each field is read once, and the copy holds the value that was checked: a getter that gives
 * another value on a second read changes nothing.
 */
function checkedValue(value: unknown): CalculatedValue | undefined {
  if (typeof value !== 'object' || value === null) return undefined;
  const v = value as Record<string, unknown>;
  const kind = v.kind;
  if (kind === 'number' || kind === 'boolean') {
    const field = v.value;
    if (kind === 'number')
      return typeof field === 'number' && Number.isFinite(field)
        ? Object.freeze({ kind, value: field })
        : undefined;
    return typeof field === 'boolean' ? Object.freeze({ kind, value: field }) : undefined;
  }
  if (kind === 'string') {
    const text = v.text;
    return typeof text === 'string' && text.length <= MAX_PROOF_TEXT
      ? Object.freeze({ kind, text })
      : undefined;
  }
  if (kind === 'error') {
    const code = v.code;
    return typeof code === 'string' && isResultError(code)
      ? Object.freeze({ kind, code })
      : undefined;
  }
  return undefined;
}

/** The cells of a snapshot that a run must not read or calculate. */
function cellRules(
  snapshot: WorkbookSnapshot,
  state: SnapshotState,
  base: CellSource,
  purpose: 'proof' | 'calculation'
) {
  const ordinals = new Map(snapshot.sheets.map((s) => [s.id, s]));
  const owned = (sheet: SheetId, row: number, col: number) => {
    const info = ordinals.get(sheet);
    return info !== undefined && reportAt(state, info.name, row, col) !== undefined;
  };
  const disagree = (sheet: SheetId, row: number, col: number) => {
    const info = ordinals.get(sheet);
    const index = info ? sheetIndexOf(state, info.ordinal) : undefined;
    const entry = index?.cells.get(cellKey(row, col));
    // The expression alone cannot prove an attached value metadata
    // record (x:c@vm, CT_Cell, 18.3.1.4, and x:valueMetadata,
    // CT_MetadataBlocks, 18.9.17). A checked scalar can still identify
    // a result for display and save. It cannot supply these fields.
    return (
      entry !== undefined &&
      ((purpose === 'calculation' && attr(entry.el, 'vm') !== undefined) ||
        wrappedDisagree(state, entry.el))
    );
  };
  return {
    name: (sheet: SheetId) => ordinals.get(sheet)?.name ?? '',
    owned,
    // Exclude a formula with ambiguous branches or unproven metadata.
    // Also check a shared child's master and the report that owns it.
    ambiguous: (sheet: SheetId, row: number, col: number) => {
      if (disagree(sheet, row, col)) return true;
      const master = sharedMasterOf(base, sheet, row, col);
      return (
        master !== undefined &&
        (owned(sheet, master.row, master.col) || disagree(sheet, master.row, master.col))
      );
    },
  };
}

/**
 * Identify the formula for a supplied result without treating its cache
 * or metadata as input. The save transaction separately checks whether
 * the cell can take that result (x:c@vm, CT_Cell, 18.3.1.4).
 */
export function resultFormulaReader(snapshot: WorkbookSnapshot) {
  const state = snapshotState(snapshot);
  const source = state ? snapshotCellSource(snapshot) : undefined;
  if (!source || !state) return null;
  const rules = cellRules(snapshot, state, source, 'proof');
  return (sheet: SheetId, row: number, col: number) => {
    if (!inGrid(row, MAX_ROWS) || !inGrid(col, MAX_COLS) || rules.owned(sheet, row, col))
      return null;
    const cell = source.cell(sheet, row, col);
    if (
      cell.kind !== 'formula' ||
      (cell.type !== 'normal' && cell.type !== 'shared') ||
      rules.ambiguous(sheet, row, col)
    )
      return null;
    return cell.text;
  };
}

/** A proof layer of a snapshot. */
export function proofLayer(
  snapshot: WorkbookSnapshot,
  generation: number,
  entries: Iterable<ProofEntry>
): ProofLayerResult {
  return finishScan(proofLayerSteps(snapshot, generation, entries));
}

/** The same validation for callers that suspend between entries. */
export function* proofLayerSteps(
  snapshot: WorkbookSnapshot,
  generation: number,
  entries: Iterable<ProofEntry>
): Generator<void, ProofLayerResult> {
  const state = snapshotState(snapshot);
  const base = state ? snapshotCellSource(snapshot) : undefined;
  if (!state || !base) return { ok: false, refusal: 'unknown-snapshot' };
  if (!Number.isSafeInteger(generation) || generation < 1)
    return { ok: false, refusal: 'bad-generation' };
  const rules = cellRules(snapshot, state, base, 'proof');
  const sheets = new Set(state.ids);
  const values = new Map<SheetId, Map<number, number>>();
  const pages: Pages = [];
  let size = 0;
  for (const entry of entries) {
    yield;
    // Each field is read once: every check and the stored proof use the same values.
    const { sheet: id, row, col, value: given } = entry;
    if (!sheets.has(id)) return { ok: false, refusal: 'unknown-sheet' };
    if (!inGrid(row, MAX_ROWS) || !inGrid(col, MAX_COLS)) return { ok: false, refusal: 'bad-cell' };
    const value = checkedValue(given);
    if (!value) return { ok: false, refusal: 'bad-value' };
    if (rules.owned(id, row, col)) return { ok: false, refusal: 'report-output' };
    const cell = base.cell(id, row, col);
    if (cell.kind !== 'formula' || (cell.type !== 'normal' && cell.type !== 'shared'))
      return { ok: false, refusal: 'not-formula' };
    if (rules.ambiguous(id, row, col)) return { ok: false, refusal: 'ambiguous-formula' };
    let sheet = values.get(id);
    if (!sheet) values.set(id, (sheet = new Map()));
    const key = cellKey(row, col);
    if (sheet.has(key)) return { ok: false, refusal: 'duplicate-cell' };
    sheet.set(key, size);
    if (size % GROUP === 0) pages.push([]);
    const group = pages[pages.length - 1]!;
    if (size % WIDTH === 0) group.push([]);
    group[group.length - 1]!.push(value);
    size += 1;
  }
  return { ok: true, layer: issued(snapshot, generation, size, { positions: values, pages }) };
}

/** Why a proof layer cannot serve a snapshot, or undefined when it can. */
export function proofMismatch(
  snapshot: WorkbookSnapshot,
  proof: ProofLayer
): 'proof-snapshot' | 'proof-revision' | undefined {
  if (!layers.has(proof) || proof.snapshot !== snapshot) return 'proof-snapshot';
  if (proof.revision !== snapshot.revision) return 'proof-revision';
  return undefined;
}

/** The work of one proven source. Each read counts, also of one cell. */
export interface ProvenWork {
  /** Reads of a formula cell that a proof gave. */
  readonly provenReads: number;
  /** Reads of a formula cell whose stored `x:v` was withheld. */
  readonly importedCacheDrops: number;
  /** Reads of a report output position, or of an ambiguous owner, given as `unknown`. */
  readonly ownerRefusals: number;
  /** Reads of formulas with ambiguous branches or unproven value metadata. */
  readonly ambiguousRefusals: number;
  /** Formula cells that `formulas` did not list, for each pass: report output or branches that disagree. */
  readonly blockedFormulas: number;
}

export type ProvenSourceResult =
  | {
      readonly ok: true;
      readonly source: CellSource;
      allowed(place: FormulaCell): boolean;
      work(): ProvenWork;
    }
  | {
      readonly ok: false;
      readonly refusal: 'unknown-snapshot' | 'proof-snapshot' | 'proof-revision';
    };

const UNKNOWN: SourceCell = Object.freeze({ kind: 'unknown' });

/**
 * The source that a run reads: the snapshot source, with each imported cache withheld, each
 * report output position unknown, and each formula with disagreeing branches unknown, unless
 * `proof` holds the value of a formula cell.
 */
export function provenCellSource(
  snapshot: WorkbookSnapshot,
  proof: ProofLayer | null
): ProvenSourceResult {
  const state = snapshotState(snapshot);
  const base = state ? snapshotCellSource(snapshot) : undefined;
  if (!state || !base) return { ok: false, refusal: 'unknown-snapshot' };
  const mismatch = proof ? proofMismatch(snapshot, proof) : undefined;
  if (mismatch) return { ok: false, refusal: mismatch };
  const rules = cellRules(snapshot, state, base, 'calculation');
  const work = {
    provenReads: 0,
    importedCacheDrops: 0,
    ownerRefusals: 0,
    ambiguousRefusals: 0,
    blockedFormulas: 0,
  };

  /** The first position of `area` in sheet order inside a report output range, or undefined. */
  const firstOwned = (sheet: SheetId, area: CellArea) => {
    let first: { row: number; col: number } | undefined;
    for (const b of reportIndex(state, rules.name(sheet)).meeting(area)) {
      const at = { row: Math.max(b.top, area.top), col: Math.max(b.left, area.left) };
      if (!first || at.row < first.row || (at.row === first.row && at.col < first.col)) first = at;
    }
    return first;
  };

  const resolve = (sheet: SheetId, row: number, col: number, input: SourceCell): SourceCell => {
    if (input.kind === 'unknown') return input;
    // The owner first: a report output position is unknown whatever it holds.
    if (rules.owned(sheet, row, col)) {
      work.ownerRefusals += 1;
      return UNKNOWN;
    }
    if (input.kind !== 'formula') return input;
    if (rules.ambiguous(sheet, row, col)) {
      work.ambiguousRefusals += 1;
      return UNKNOWN;
    }
    const proven = proof?.get(sheet, row, col);
    if (proven) work.provenReads += 1;
    else if (input.stored) work.importedCacheDrops += 1;
    return Object.freeze({ ...input, stored: proven ?? null });
  };
  const unknownAt = (at: { row: number; col: number }) => {
    work.ownerRefusals += 1;
    return { row: at.row, col: at.col, input: UNKNOWN };
  };

  function allowed(place: FormulaCell): boolean {
    const { sheet, row, col } = place;
    if (place.available && (rules.owned(sheet, row, col) || rules.ambiguous(sheet, row, col))) {
      work.blockedFormulas += 1;
      return false;
    }
    return true;
  }
  function canInspect(sheet: SheetId, row: number, col: number) {
    if (rules.owned(sheet, row, col)) {
      work.ownerRefusals++;
      return false;
    }
    if (rules.ambiguous(sheet, row, col)) {
      work.ambiguousRefusals++;
      return false;
    }
    return true;
  }
  const source: CellSource = {
    sheet: (key) => base.sheet(key),
    order: base.order,
    inspectFormula(sheet, row, col) {
      return canInspect(sheet, row, col) ? base.inspectFormula?.(sheet, row, col) : undefined;
    },
    phonetic(sheet, row, col, counter) {
      return canInspect(sheet, row, col) ? base.phonetic?.(sheet, row, col, counter) : undefined;
    },
    // Each read goes through the snapshot source, so its pending work is the same.
    pendingCodeUnits: (sheet, row, col) => base.pendingCodeUnits?.(sheet, row, col) ?? 0,
    name: (key, scope) => base.name(key, scope),
    table: (key, step) => base.table?.(key, step),
    *formulas() {
      for (const place of base.formulas()) if (allowed(place)) yield place;
    },
    *formulaSteps() {
      for (const place of base.formulaSteps?.() ?? base.formulas())
        yield place && allowed(place) ? place : undefined;
    },
    cell: (sheet, row, col) => resolve(sheet, row, col, base.cell(sheet, row, col)),
    *cells(sheet: SheetId, area: CellArea) {
      let pending = firstOwned(sheet, area);
      for (const position of base.cells(sheet, area)) {
        const { row, col } = position;
        if (pending && (pending.row < row || (pending.row === row && pending.col < col))) {
          yield unknownAt(pending);
          pending = undefined;
        }
        if (pending && pending.row === row && pending.col === col) pending = undefined;
        // Keep the read deferred, so the range reader reserves its step first.
        yield {
          row,
          col,
          get input() {
            return resolve(sheet, row, col, position.input);
          },
        };
      }
      if (pending) yield unknownAt(pending);
    },
  };
  return { ok: true, source, allowed, work: () => Object.freeze({ ...work }) };
}
