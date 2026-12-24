/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Bind each x:f (CT_CellFormula, ECMA-376 Part 1, 18.3.1.40) at the
// position of its x:c (CT_Cell, 18.3.1.4). A shared child uses translated
// references. Changing its master's formula text can change the child, but
// the master's calculated value is not a prerequisite of that translation.
import type { FormulaTree } from '../formula/parser';
import { referenceBinder, type FormulaInput, type GraphFormula } from '../formula-engine/graph';
import type { SheetSpan } from '../formula-engine/graph-areas';
import type { CellRef, CellSource, FormulaCell, SheetId } from '../formula-engine/source';
import { provenCellSource } from '../workbook-source/proven-source';
import { sharedMasterOf, snapshotCellSource } from '../workbook-source/sheet-reader';
import type { WorkbookSnapshot } from '../workbook-source/snapshot';
import { GraphStopped, type GraphBudget } from './budget';
import type { DisplayReader } from './displayed-facts';
import { displayedSource, displayedValues, type Displayed } from './displayed-precision';
import { calculationFlag } from './run-properties';
import type { FormulaTemplates } from './templates';

export interface FormulaInputs {
  readonly source: CellSource;
  readonly allowed?: (place: FormulaCell) => boolean;
  readonly master?: (ref: CellRef) => CellRef | undefined;
  /** The displayed value of a result, only for a workbook with `fullPrecision` off. */
  readonly displayed?: Displayed;
}

/** The inputs of one revision. The steps read the facts of its displayed values. */
export function* revisionInputs(
  snapshot: WorkbookSnapshot,
  reader: DisplayReader
): Generator<undefined, FormulaInputs> {
  const displayed =
    fullPrecision(snapshot) === false ? yield* displayedValues(snapshot, reader) : undefined;
  return connectedInputs(snapshot, displayed);
}

/** The default of x:calcPr/@fullPrecision is true (CT_CalcPr, ECMA-376 Part 1, 18.2.2). */
const fullPrecision = (snapshot: WorkbookSnapshot) =>
  calculationFlag(snapshot, 'calcPr', 'fullPrecision', true);

/**
 * Never substitute an imported value for a calculated input. Never read a stored value when the
 * workbook asks for the displayed one, or when its precision setting has no single value.
 */
export function connectedInputs(snapshot: WorkbookSnapshot, displayed?: Displayed): FormulaInputs {
  const result = provenCellSource(snapshot, null);
  const raw = snapshotCellSource(snapshot);
  if (!result.ok || !raw) throw new GraphStopped('invalid-source');
  if (fullPrecision(snapshot) !== !displayed) throw new GraphStopped('precision-unverified');
  return {
    source: displayed ? displayedSource(result.source, displayed) : result.source,
    ...(displayed ? { displayed } : {}),
    allowed: result.allowed,
    master: ({ sheet, row, col }) => {
      const base = sharedMasterOf(raw, sheet, row, col);
      return base ? { sheet, ...base } : undefined;
    },
  };
}

export interface NameUse {
  readonly key: string;
  readonly scope: SheetId | null;
}

/** An input that a published trace adds to the edges of a formula. */
export interface TracedInput extends FormulaInput {
  /** A refused call did not finish this range. An edit there matters, but it gives no order. */
  readonly possible?: true;
}

export interface Binding extends GraphFormula {
  readonly inputs: readonly TracedInput[];
  readonly names: readonly NameUse[];
  readonly master: CellRef | undefined;
  readonly spans: readonly SheetSpan[];
  readonly anywhere: boolean;
  readonly volatile: boolean;
  /** Whether the formula calls TODAY, so its result belongs to one date. */
  readonly today: boolean;
  /** Whether the formula calls NOW, so its result belongs to one instant. */
  readonly now: boolean;
  readonly selective: boolean;
  readonly structure: boolean;
  readonly format: boolean;
  readonly visibility: boolean;
  readonly edges: number;
  readonly units: number;
}

// Time-dependent values (18.17.7.234 and 18.17.7.326) and dynamic
// references (18.17.7.167 and 18.17.7.245) must never be treated as
// constants. Record potential readers even for calls outside the current
// execution subset. Registration here grants no evaluation capability.
// These calls can return a reference or skip an argument. An edit
// can change the selected reads (ECMA-376 Part 1, 18.17.7.147,
// 18.17.7.148, 18.17.7.166, 18.17.7.167 and 18.17.7.245).
const SELECTIVE = new Set([
  'IF',
  'IFERROR',
  'IFNA',
  'IFS',
  'SWITCH',
  'CHOOSE',
  'INDEX',
  'INDIRECT',
  'OFFSET',
  // A lookup can select one value from a range that contains the
  // formula itself (18.17.7.143, 18.17.7.204 and 18.17.7.343).
  'VLOOKUP',
  'HLOOKUP',
  'LOOKUP',
  'MATCH',
  'XMATCH',
  'XLOOKUP',
  // Reference metadata needs no cell value (ECMA-376 Part 1, 18.17.7.10,
  // 18.17.7.42, 18.17.7.43, 18.17.7.185, 18.17.7.281 and 18.17.7.282).
  'AREAS',
  'COLUMN',
  'COLUMNS',
  'ISREF',
  'ROW',
  'ROWS',
  // The criteria range determines the target extent. Track the actual
  // rectangle, including absent cells (18.17.7.20 and 18.17.7.307).
  'AVERAGEIF',
  'SUMIF',
]);
const VOLATILE = new Set([
  'NOW',
  'TODAY',
  'RAND',
  'RANDARRAY',
  'RANDBETWEEN',
  'INDIRECT',
  'OFFSET',
  'CELL',
  'INFO',
]);
const STRUCTURAL = new Set([
  'ROW',
  'ROWS',
  'COLUMN',
  'COLUMNS',
  'ADDRESS',
  'SHEET',
  'SHEETS',
  'FORMULATEXT',
  'ISFORMULA',
  'INDIRECT',
  'OFFSET',
  'CELL',
]);

// The graph retains these lists for the lifetime of the revision. Most scalar
// formulas use a single input, no defined names and no ranges across worksheets.
// Keep short lists compact without sharing any mutable formula state.
const NO_USES: readonly never[] = Object.freeze([]);

// The text of x:f (CT_CellFormula, ECMA-376 Part 1, 18.3.1.40) can repeat
// across worksheets. Share only the immutable syntax of identical text.
// Each cell still resolves its own references and names (18.17.2.3, 18.17.2.5).
// Drop this index at the end of the batch, including a cancelled build.
const MAX_SHARED_TEXTS = 16_384;
const MAX_SHARED_LENGTH = 128;

export function bindings(inputs: FormulaInputs, templates: FormulaTemplates, budget: GraphBudget) {
  const { source } = inputs;
  const syntax = new Map<string, FormulaTree>();
  let names: NameUse[] = [];
  const binder = referenceBinder(
    {
      sheet: (key) => source.sheet(key),
      // Keep every lookup, including misses. A local x:definedName
      // (CT_DefinedName, 18.2.5 and 18.17.2.5) inserted later shadows a
      // workbook name only on its own sheet. A qualified name has one scope.
      name(key, scope) {
        budget.charge('graph-references', 1);
        names.push({ key, scope });
        return source.name(key, scope);
      },
    },
    budget
  );
  return (place: FormulaCell): Binding => {
    budget.check();
    budget.charge('formula-cells', 1);
    const start = budget.references;
    const before = budget.codeUnits;
    const { sheet, row, col, available } = place;
    const ref = { sheet, row, col };
    if (available)
      budget.charge('build-code-units', source.pendingCodeUnits?.(sheet, row, col) ?? 0);
    const cell = available ? source.cell(sheet, row, col) : undefined;
    let tree: FormulaTree | null = null;
    const type = cell?.kind === 'formula' ? cell.type : null;
    if (cell?.kind === 'formula') {
      budget.charge('build-code-units', cell.text.length);
      tree = templates.read(cell.text, row, col);
      if (tree && cell.text.length <= MAX_SHARED_LENGTH) {
        const prior = syntax.get(cell.text);
        if (prior) tree = prior;
        else if (syntax.size < MAX_SHARED_TEXTS) syntax.set(cell.text, tree);
      }
    }
    // The link in x:f survives even if shifting its text would leave the grid
    // (CT_CellFormula, ECMA-376 Part 1, 18.3.1.40). Never infer a value from the link.
    const master = available ? inputs.master?.(ref) : undefined;
    if (master) budget.charge('graph-references', 1);
    names = [];
    let selective = false;
    let volatile = false,
      today = false,
      now = false,
      structure = false,
      format = false,
      visibility = false;
    if (tree)
      for (const node of tree.nodes) {
        budget.step();
        if (node.kind === 'structured') structure = true;
        if (node.kind !== 'call') continue;
        if (SELECTIVE.has(node.name)) selective = true;
        if (VOLATILE.has(node.name)) volatile = true;
        if (node.name === 'TODAY') today = true;
        if (node.name === 'NOW') now = true;
        if (STRUCTURAL.has(node.name)) structure = true;
        if (node.name === 'CELL') format = true;
        if (node.name === 'SUBTOTAL' || node.name === 'AGGREGATE') visibility = true;
      }
    const bound = tree
      ? binder.inputsOf(tree, sheet)
      : { inputs: [], dynamicRanges: undefined, spans: [], anywhere: false };
    for (const input of bound.inputs) budget.charge('graph-references', input.areas.length);
    budget.charge('graph-references', bound.spans.length + Number(bound.anywhere));
    return {
      ref,
      available,
      type,
      tree,
      // Compact the lists without dropping other reference data for this x:f
      // (CT_CellFormula, ECMA-376 Part 1, 18.3.1.40).
      ...bound,
      inputs: bound.inputs.length === 1 ? [bound.inputs[0]!] : bound.inputs,
      spans: bound.spans.length ? bound.spans : NO_USES,
      names: names.length ? names : NO_USES,
      master,
      volatile,
      today,
      now,
      selective,
      structure,
      format,
      visibility,
      edges: budget.references - start,
      units: budget.codeUnits - before,
    };
  };
}
