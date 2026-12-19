/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The names of the formula engine (design D4 of the change `workbook-formulas`, task 4.2).
//
// - Names compare without case (ECMA-376 Part 1, 18.17.2.5), by `sheetNameKey`. A name with no
//   prefix resolves in the scope of the formula sheet (`definedName/@localSheetId`,
//   `CT_DefinedName`, 18.2.5) first, then in the workbook scope. An undefined name is `#NAME?`
//   (18.17.3).
// - A sheet-qualified name, such as `'S1'!Rate`, resolves only in the scope of that sheet, or
//   gives `complex-name`. The prefix of a name can also be a workbook name (18.17.2.5), so a
//   prefix that names no sheet of the workbook gives `complex-name` too, never a guessed error.
//   A prefix with an external workbook, a prefix of two sheets, and an unavailable sheet give
//   the reasons of the sheet prefixes of task 4.1.
// - A table name shares the namespace of defined names (`table/@displayName`, `CT_Table`,
//   18.5.1.2): `structured-reference`. Two names of one key in one scope give `duplicate-name`.
//   The engine never picks one (design D1).
// - A simple name holds one sheet-qualified cell, range, whole-column, or whole-row reference
//   (18.17.2.3) with `$` on each row and column, such as `Sheet1!$A$1:$B$9`. Its value is the
//   reference of its target, with no read. The text of a defined name is an `ST_Formula`
//   (18.18.35); any other text, such as a formula, a constant, or another name, gives
//   `complex-name`, so a name never evaluates a name.
//
// Work (design D6): each scope lookup, each code unit of a folded key and each code unit of a
// definition cost one step before use. `NameWork` records the lookups and
// the simple targets, for the work check `formula.sparse` ("scoped names").
import { sheetNameKey, tokenizeFormula, type ReferenceToken } from '@xlsx-editor.dev/core/store';
import { errorValue, unsupported, type Unsupported } from '../formula/formula-values';
import type { RunCounter } from './engine-limits';
import type { StackValue } from './evaluate';
import { areaOf, referenceArea, type NameNode, type RangeReader } from './range-reads';
import type { CellSource, NameInput, SheetId } from './source';

/** The work of the names of one evaluation: the scopes looked up, and the simple targets read. */
export interface NameWork {
  lookups: number;
  targets: number;
}

export interface NameResolverOptions {
  readonly source: CellSource;
  /** The formula sheet: the first scope of a name with no prefix. */
  readonly sheet: SheetId;
  readonly counter: RunCounter;
}

/** The resolver of names for one evaluation, as `RangeReadOptions.name` takes it. */
export interface NameResolver {
  readonly work: NameWork;
  resolve(node: NameNode, reader: RangeReader): StackValue;
}

/** `outside-subset` with a subject of design D7. */
const outside = (subject: Parameters<typeof unsupported>[1]): Unsupported =>
  unsupported('outside-subset', subject);

/** Whether a reference has `$` on each row and each column that it names. */
function absolute(token: ReferenceToken): boolean {
  const ends = token.to ? [token.from, token.to] : [token.from];
  return ends.every(
    (end) =>
      (token.shape === 'rows' || end.col?.absolute === true) &&
      (token.shape === 'columns' || end.row?.absolute === true)
  );
}

/**
 * The target of a simple name: the one reference token of its text, with one sheet, no workbook,
 * and `$` on each row and column. Else undefined.
 */
export function simpleNameTarget(text: string): ReferenceToken | undefined {
  const read = tokenizeFormula(text);
  if (!read.ok || read.tokens.length !== 1) return undefined;
  const token = read.tokens[0]!;
  if (token.kind !== 'reference') return undefined;
  const prefix = token.sheet;
  if (!prefix || prefix.book !== undefined || prefix.sheets.length !== 1) return undefined;
  return absolute(token) ? token : undefined;
}

/** The names of one evaluation (design D4). */
export function nameResolver(options: NameResolverOptions): NameResolver {
  const { source, counter } = options;
  const work: NameWork = { lookups: 0, targets: 0 };

  const lookup = (key: string, scope: SheetId | null): NameInput | undefined => {
    counter.step();
    work.lookups += 1;
    return source.name(key, scope);
  };

  const resolve = (node: NameNode, reader: RangeReader): StackValue => {
    counter.step(node.name.length);
    const key = sheetNameKey(node.name);
    let input: NameInput | undefined;
    if (node.sheet) {
      const scope = reader.sheetOf(node.sheet);
      // A prefix that names no sheet can name a workbook (18.17.2.5): no guessed `#REF!`.
      if (typeof scope !== 'string')
        return scope.kind === 'error' ? outside('complex-name') : scope;
      input = lookup(key, scope);
      if (input === undefined) return outside('complex-name');
    } else {
      input = lookup(key, options.sheet) ?? lookup(key, null);
      if (input === undefined) return errorValue('#NAME?');
    }
    if (input.kind === 'ambiguous') return outside('duplicate-name');
    if (input.kind === 'table') return outside('structured-reference');
    counter.step(input.text.length);
    const target = simpleNameTarget(input.text);
    if (!target) return outside('complex-name');
    const sheet = reader.sheetOf(target.sheet);
    if (typeof sheet !== 'string') return sheet;
    work.targets += 1;
    return { kind: 'reference', sheet, areas: [referenceArea(areaOf(target), target.sheet?.raw)] };
  };

  return { work, resolve };
}
