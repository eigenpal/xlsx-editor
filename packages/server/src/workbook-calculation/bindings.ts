/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Bind each x:f (CT_CellFormula, ECMA-376 Part 1, 18.3.1.40) at the
// position of its x:c (CT_Cell, 18.3.1.4). A shared child uses translated
// references. Changing its master's formula text can change the child, but
// the master's calculated value is not a prerequisite of that translation.
import { localNames } from '../formula/local-names';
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
  readonly lexical?: true;
  readonly structure: boolean;
  readonly format: boolean;
  readonly visibility: boolean;
  readonly total?: 'subtotal' | 'aggregate';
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
  'LET',
  'LAMBDA',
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
  // FILTER skips the fallback on a match. A slice reads only the selected rows or columns.
  'FILTER',
  '_XLWS.FILTER',
  'CHOOSECOLS',
  'CHOOSEROWS',
  'TAKE',
  'DROP',
  // Reference metadata needs no cell value (ECMA-376 Part 1, 18.17.7.10,
  // 18.17.7.42, 18.17.7.43, 18.17.7.185, 18.17.7.281 and 18.17.7.282).
  'AREAS',
  'COLUMN',
  'COLUMNS',
  'ISREF',
  'ISFORMULA',
  'FORMULATEXT',
  'SHEET',
  'SHEETS',
  // Only the upper left position contributes (18.17.7.34 and 18.17.7.251).
  'CELL',
  'PHONETIC',
  'ROW',
  'ROWS',
  // The criteria range determines the target extent. Track the actual
  // rectangle, including absent cells (18.17.7.20 and 18.17.7.307).
  'AVERAGEIF',
  'SUMIF',
  // Only the labels, the field and the condition columns of a database are read
  // (18.17.7.77). A formula in another column can read the result of the call.
  'DAVERAGE',
  'DCOUNT',
  'DCOUNTA',
  'DGET',
  'DMAX',
  'DMIN',
  'DPRODUCT',
  'DSTDEV',
  'DSTDEVP',
  'DSUM',
  'DVAR',
  'DVARP',
]);
const VOLATILE = new Set([
  'NOW',
  'TODAY',
  'RAND',
  'RANDARRAY',
  'RANDBETWEEN',
  'INDIRECT',
  'OFFSET',
  'INFO',
]);
// With a fixed category and an explicit reference, these queries depend
// only on the reference and workbook structure (18.17.7.34). They need
// no new selection, style or environment input on an unchanged revision.
const CELL_FACTS = new Set(['col', 'row', 'contents', 'type', 'address']);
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

export function bindings(inputs: FormulaInputs, templates: FormulaTemplates, budget: GraphBudget) {
  const { source } = inputs;
  let names: NameUse[] = [];
  const binder = referenceBinder(
    {
      sheet: (key) => source.sheet(key),
      table: (key) => source.table?.(key, budget.step),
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
    }
    // The link in x:f survives even if shifting its text would leave the grid
    // (CT_CellFormula, ECMA-376 Part 1, 18.3.1.40). Never infer a value from the link.
    const master = available ? inputs.master?.(ref) : undefined;
    if (master) budget.charge('graph-references', 1);
    names = [];
    let selective = false;
    let lexical = false;
    let total: Binding['total'];
    let volatile = false,
      today = false,
      now = false,
      structure = false,
      format = false;
    if (tree)
      for (const node of tree.nodes) {
        budget.step();
        if (node.kind === 'structured') structure = true;
        if (node.kind !== 'call') continue;
        if (
          node.name === 'LET' ||
          node.name === 'LAMBDA' ||
          node.name === 'GROUPBY' ||
          node.name === 'PIVOTBY'
        )
          lexical = true;
        if (SELECTIVE.has(node.name)) selective = true;
        if (VOLATILE.has(node.name)) volatile = true;
        if (node.name === 'TODAY') today = true;
        if (node.name === 'NOW') now = true;
        if (STRUCTURAL.has(node.name)) structure = true;
        if (node.name === 'CELL') {
          const arg = node.args[0];
          const category = arg == null ? undefined : tree.nodes[arg];
          if (
            node.args.length !== 2 ||
            node.args[1] == null ||
            category?.kind !== 'string' ||
            category.text.length > 8 ||
            !CELL_FACTS.has(category.text.toLowerCase())
          ) {
            volatile = true;
            format = true;
          }
        }
        if (node.name === 'SUBTOTAL') total = 'subtotal';
        if (node.name === 'AGGREGATE') total ??= 'aggregate';
      }
    const bound = tree
      ? binder.inputsOf(tree, ref, lexical ? localNames(tree, budget.step) : undefined)
      : {
          inputs: [],
          dynamicRanges: undefined,
          spans: [],
          anywhere: false,
          structured: undefined,
        };
    for (const input of bound.inputs) budget.charge('graph-references', input.areas.length);
    budget.charge('graph-references', bound.spans.length + Number(bound.anywhere));
    return {
      ref,
      available,
      type,
      tree,
      ...bound,
      names,
      master,
      volatile,
      today,
      now,
      selective,
      ...(lexical ? { lexical: true as const } : {}),
      structure,
      format,
      visibility: total !== undefined,
      ...(total ? { total } : {}),
      edges: budget.references - start,
      units: budget.codeUnits - before,
    };
  };
}
