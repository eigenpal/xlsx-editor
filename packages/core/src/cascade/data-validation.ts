// Data validation (ECMA-376 Part 1, 18.3.1.33 `x:dataValidations`, 18.3.1.32 `x:dataValidation`):
// the rules of a worksheet that the engine can check without a calculation, and the check of one
// entered value. Schema types (transitional `sml.xsd`): `x:dataValidation` is `CT_DataValidation`
// with `@type` (`ST_DataValidationType`, 18.18.21, default `none`), `@errorStyle`
// (`ST_DataValidationErrorStyle`, 18.18.18, default `stop`), `@operator`
// (`ST_DataValidationOperator`, 18.18.20, default `between`), `@allowBlank` and
// `@showErrorMessage` (`xsd:boolean`, default false), `@error` (`ST_Xstring`, 22.9.2.19),
// `@sqref` (`ST_Sqref`, 18.18.76), and `x:formula1` (18.3.1.44) and `x:formula2` (18.3.1.45), both
// `ST_Formula` (18.18.35). `x:formula1` holds "a formula or a constant or a list series (comma
// separated values)", and `x:formula2` is the second bound of `between` and `notBetween` only.
//
// THE CHECKED SUBSET. A rule is read when it shows a stop alert (`@errorStyle="stop"` and
// `@showErrorMessage`), and it is a `list` of one quoted text, or a `whole` or `decimal`
// comparison with number constants. Every other rule stays in the file and is not checked: a
// reference, a name or a formula, another type, a warning or information alert, a rule in
// `mc:AlternateContent` or `x:extLst`, a rule that cannot be read, and a rule past the limits
// below. No formula ever runs.
//
// CHOICES OF THIS EDITOR. 18.3.1.33 speaks of data that is "not permitted" and of an entry that was
// "disallowed", and 18.18.18 names only the icon of each alert style. The refusal of the entry by
// a `stop` alert is the choice of this editor (change `workbook-table-editing`, "Validation").
// Where a cell has several checked rules, the entry must meet each one (the same requirement).
//
// WHERE THE STANDARD IS SILENT, THE VALUE PASSES. It does not say:
// - whether the case of a list text counts, or the spaces around it: neither does;
// - whether an end of `between` or `notBetween` is between the ends: an end passes both;
// - whether text that reads as a number, as in a cell with the Text format, is a number: it is
//   checked as that number, in a list too. The caller reads the text as its cell does;
// - whether an empty text is a blank entry: it passes where a blank entry passes;
// - what two ends in the wrong order mean: such a rule is not checked.
// A formula and an ISO 8601 date (`t="d"`) are not checked.
//
// LIMITS. A small file can hold many long lists. The rules of a sheet hold at most
// `MAX_VALIDATIONS` elements, `MAX_VALIDATION_RANGES` ranges and `MAX_LIST_CHARS` characters of
// list text, where a text that several rules use counts once. The items of a list are read once
// for each reader and kept with the list.

import type { Element } from '../store/package/tree.ts';
import { attr, child, children } from '../store/package/query.ts';
import { decodeXstring } from '../store/workbook/xstring.ts';
import { readBoolean } from '../store/workbook/table-definition.ts';
import type { CellInput } from '../store/store/ops.ts';
import { literalOperand, sqrefRanges, type RuleRange } from './conditional.ts';

/** At most this many `x:dataValidation` elements are read from one sheet. */
export const MAX_VALIDATIONS = 65_536;
/** At most this many ranges are read from the rules of one sheet. */
export const MAX_VALIDATION_RANGES = 65_536;
/** At most this many characters of different list texts are read from one sheet. */
export const MAX_LIST_CHARS = 262_144;

/**
 * The comparison of a `whole` or `decimal` data validation rule (`ST_DataValidationOperator`,
 * ECMA-376 Part 1, 18.18.20).
 *
 * @public
 */
export type ValidationOperator =
  | 'between'
  | 'notBetween'
  | 'equal'
  | 'notEqual'
  | 'lessThan'
  | 'lessThanOrEqual'
  | 'greaterThan'
  | 'greaterThanOrEqual';

const OPERATORS: ReadonlySet<string> = new Set<ValidationOperator>([
  'between', 'notBetween', 'equal', 'notEqual', 'lessThan', 'lessThanOrEqual', 'greaterThan',
  'greaterThanOrEqual',
]); // prettier-ignore

/** What a checked rule accepts. `b` is the second operand of `between` and `notBetween`. */
export type ValidationTest =
  | { readonly kind: 'list'; readonly items: readonly string[] }
  | {
      readonly kind: 'whole' | 'decimal';
      readonly operator: ValidationOperator;
      readonly a: number;
      readonly b: number;
    };

/** One checked rule of a worksheet. */
export interface ValidationRule {
  readonly ranges: readonly RuleRange[];
  /** `@allowBlank`: an empty entry passes. */
  readonly allowBlank: boolean;
  /** The decoded `@error`, the text of the file for a refused entry. Untrusted. */
  readonly error: string | undefined;
  readonly test: ValidationTest;
}

const NONE: readonly ValidationRule[] = Object.freeze([]);
const cache = new WeakMap<Element, readonly ValidationRule[]>();

/** What the rules of one sheet still may read, and the lists that they share, by their text. */
interface Budget {
  ranges: number;
  listChars: number;
  readonly lists: Map<string, ValidationTest | undefined>;
}

/** The text of the one element `name` of a rule, or undefined when it holds no plain text. */
function formulaText(el: Element, name: string): string | undefined {
  const all = children(el, name);
  if (all.length !== 1 || all[0]!.children.some((n) => n.type !== 'text')) return undefined;
  return all[0]!.children.map((n) => (n.type === 'text' ? n.value : '')).join('');
}

/** The number constant of the one element `name` of a rule, or undefined for any other formula. */
function numberOf(el: Element, name: string): number | undefined {
  const raw = formulaText(el, name);
  const operand = raw === undefined ? undefined : literalOperand(decodeXstring(raw));
  return operand?.kind === 'number' ? operand.value : undefined;
}

/** The list of a rule. Rules with one text share one list, so its items are read once. */
function readList(el: Element, budget: Budget): ValidationTest | undefined {
  const raw = formulaText(el, 'x:formula1');
  if (raw === undefined) return undefined;
  if (budget.lists.has(raw)) return budget.lists.get(raw);
  if (raw.length > budget.listChars) return undefined;
  const operand = literalOperand(decodeXstring(raw));
  const items = operand?.kind === 'string' ? operand.text.split(',') : [];
  const test = items.some((i) => i.trim() !== '') ? ({ kind: 'list', items } as const) : undefined;
  if (test) budget.listChars -= raw.length;
  budget.lists.set(raw, test);
  return test;
}

function readTest(el: Element, budget: Budget): ValidationTest | undefined {
  const type = attr(el, 'type');
  if (type === 'list') return readList(el, budget);
  if (type !== 'whole' && type !== 'decimal') return undefined;
  const operator = attr(el, 'operator') ?? 'between';
  const a = numberOf(el, 'x:formula1');
  if (a === undefined || !OPERATORS.has(operator)) return undefined;
  let b = a;
  if (operator === 'between' || operator === 'notBetween') {
    const second = numberOf(el, 'x:formula2');
    if (second === undefined || second < a) return undefined;
    b = second;
  }
  return { kind: type, operator: operator as ValidationOperator, a, b };
}

function readRule(el: Element, budget: Budget): ValidationRule | undefined {
  if ((attr(el, 'errorStyle') ?? 'stop') !== 'stop') return undefined;
  if (readBoolean(attr(el, 'showErrorMessage')) !== true) return undefined;
  const allowBlank = readBoolean(attr(el, 'allowBlank'));
  if (allowBlank === null) return undefined;
  const ranges = sqrefRanges(attr(el, 'sqref'));
  if (!ranges || ranges.length > budget.ranges) return undefined;
  const test = readTest(el, budget);
  if (!test) return undefined;
  budget.ranges -= ranges.length;
  const error = attr(el, 'error');
  return {
    ranges,
    allowBlank: allowBlank ?? false,
    error: error === undefined ? undefined : decodeXstring(error),
    test,
  };
}

/**
 * The checked rules of a worksheet root, in document order. The result is kept with the
 * `x:dataValidations` element. An edit of the cells shares that element, so it reads no rule
 * again, and an edit that replaces the element reads the new rules.
 */
export function sheetValidations(worksheet: Element): readonly ValidationRule[] {
  const list = child(worksheet, 'x:dataValidations');
  if (!list) return NONE;
  let rules = cache.get(list);
  if (!rules) {
    const read: ValidationRule[] = [];
    const budget: Budget = {
      ranges: MAX_VALIDATION_RANGES,
      listChars: MAX_LIST_CHARS,
      lists: new Map(),
    };
    let seen = 0;
    for (const el of children(list, 'x:dataValidation')) {
      if ((seen += 1) > MAX_VALIDATIONS) break;
      const rule = readRule(el, budget);
      if (rule) read.push(rule);
    }
    cache.set(list, (rules = read));
  }
  return rules;
}

/** Whether `n` meets the comparison of a `whole` or `decimal` rule. */
function meets(n: number, operator: ValidationOperator, a: number, b: number): boolean {
  switch (operator) {
    case 'between':
      return n >= a && n <= b;
    case 'notBetween':
      return n <= a || n >= b;
    case 'equal':
      return n === a;
    case 'notEqual':
      return n !== a;
    case 'lessThan':
      return n < a;
    case 'lessThanOrEqual':
      return n <= a;
    case 'greaterThan':
      return n > a;
    case 'greaterThanOrEqual':
      return n >= a;
  }
}

/**
 * Reads a text as typed input, in each form that the text can have. A list keeps what a reader
 * gave for its items, so a caller passes one reader while its answers stay the same.
 */
export type ItemReader = (text: string) => readonly CellInput[];

/** An entered value as the rules compare it, made once for all the rules of its cell. */
export interface EnteredValue {
  readonly input: CellInput;
  /** The text without its case and the spaces around it, for a text. */
  readonly text: string | undefined;
  /** The numbers and booleans that the value is, or that its text reads as. */
  readonly typed: readonly (number | boolean)[];
}

const typedOf = (inputs: readonly CellInput[]): (number | boolean)[] =>
  inputs.flatMap((i) => (i.type === 'number' || i.type === 'boolean' ? [i.value] : []));

const fold = (text: string): string => text.trim().toLowerCase();

/** `input` as the rules compare it. `readText` reads a text as the entry of its cell does. */
export function enteredValue(input: CellInput, readText: ItemReader): EnteredValue {
  return input.type === 'string'
    ? { input, text: fold(input.value), typed: typedOf(readText(input.value)) }
    : { input, text: undefined, typed: typedOf([input]) };
}

/** The items of a list as a reader read them: their texts, and their numbers and booleans. */
interface ListKeys {
  readonly texts: ReadonlySet<string>;
  readonly typed: ReadonlySet<number | boolean>;
}

/** By list and reader: the cells of one paste can read one list in different date orders. */
const listKeys = new WeakMap<ValidationTest, WeakMap<ItemReader, ListKeys>>();

function keysOf(list: ValidationTest & { kind: 'list' }, readItem: ItemReader): ListKeys {
  let byReader = listKeys.get(list);
  if (!byReader) listKeys.set(list, (byReader = new WeakMap()));
  const known = byReader.get(readItem);
  if (known) return known;
  const texts = new Set<string>();
  const typed = new Set<number | boolean>();
  for (const item of list.items) {
    texts.add(fold(item));
    for (const value of typedOf(readItem(item.trim()))) typed.add(value);
  }
  const keys = { texts, typed };
  byReader.set(readItem, keys);
  return keys;
}

/**
 * Whether a rule excludes an entered value. `@allowBlank` decides an empty value alone.
 * `readItem` reads a list item as typed input, so the number of a typed `10%` matches the item
 * `10%`.
 */
export function ruleExcludes(
  rule: ValidationRule,
  value: EnteredValue,
  readItem: ItemReader
): boolean {
  const { test, allowBlank } = rule;
  const { input } = value;
  if (input.type === 'empty' || (input.type === 'string' && input.value === '' && allowBlank))
    return !allowBlank;
  if (input.type === 'formula' || input.type === 'date') return false;
  if (test.kind === 'list') {
    const keys = keysOf(test, readItem);
    return (
      !(value.text !== undefined && keys.texts.has(value.text)) &&
      !value.typed.some((v) => keys.typed.has(v))
    );
  }
  return !value.typed.some(
    (n) =>
      typeof n === 'number' &&
      (test.kind === 'decimal' || Number.isInteger(n)) &&
      meets(n, test.operator, test.a, test.b)
  );
}
