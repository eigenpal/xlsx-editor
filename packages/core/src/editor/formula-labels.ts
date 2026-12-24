// The words of a signature in the formula help. `formula-suggest.ts` gives the parameter names of
// ECMA-376 Part 1, 18.17.7, such as `selection-criteria`. This module shows each one as a short
// phrase of the user's language, such as "condition", from `formulaBar.argument` in the catalog.
// A phrase says what to write in the argument. It never says that this engine calculates the call.
//
// Notation: `[ ]` stays around an argument that can be left out, and `…` stays for a list that goes
// on (18.17.7). A long list shows its first group and the group of the caret, not each argument
// between them, so the signature stays on about one line.
//
// Each phrase follows the "Arguments" table of its function. The input is the output of
// `formula-suggest.ts`, so no key holds text that the user typed or that a file stores.
//
// Work: one short pass over the arguments of a choice or a hint. A caller with neither does none.

import type { LocaleStrings } from '@xlsx-editor.dev/i18n';
import type { EditorTranslate } from './cell-input.ts';
import type { FormulaNameChoice } from './formula-names.ts';
import type { FormulaHint, FormulaSuggestion, MissingArgument } from './formula-suggest.ts';

type Label = keyof LocaleStrings['formulaBar']['argument'];

/** The phrase of each parameter name, where the function does not have its own in `OWN_LABELS`. */
const LABELS: ReadonlyMap<string, Label> = new Map([
  ['argument', 'numberOrRange'],
  ['cell-range', 'range'],
  ['selection-criteria', 'condition'],
  ['sum-range', 'sumRange'],
  ['average-range', 'averageRange'],
  ['array', 'range'],
  ['reference', 'cellOrRange'],
  ['function-number', 'functionNumber'],
  ['x', 'number'],
  ['number', 'number'],
  ['number-digits', 'digits'],
  ['num-decimal', 'decimalPlaces'],
  ['suppress-commas-flag', 'noCommas'],
  ['significance', 'multiple'],
  ['multiple', 'multiple'],
  ['dividend', 'number'],
  ['divisor', 'divisor'],
  ['from-unit', 'fromUnit'],
  ['to-unit', 'toUnit'],
  ['k', 'position'],
  ['number-list', 'range'],
  ['order', 'order'],
  ['result-category', 'quartile'],
  ['base', 'base'],
  ['lower-bound', 'lowestNumber'],
  ['upper-bound', 'highestNumber'],
  // Tests and lookup.
  ['logical-value', 'test'],
  ['value-if-true', 'ifTrue'],
  ['value-if-false', 'ifFalse'],
  ['value-if-error', 'ifError'],
  ['value', 'value'],
  ['lookup-value', 'valueToFind'],
  ['lookup-array', 'rangeToSearch'],
  ['match-type', 'matchType'],
  ['table-array', 'table'],
  ['col-index-num', 'columnNumber'],
  ['row-index-num', 'rowNumber'],
  // TRUE or no argument finds an approximate match (18.17.7.343).
  ['range-lookup-flag', 'approximateMatch'],
  ['row-number', 'rowNumber'],
  ['column-number', 'columnNumber'],
  ['area-number', 'areaNumber'],
  ['index', 'position'],
  ['rows', 'rowsToMove'],
  ['cols', 'columnsToMove'],
  ['height', 'height'],
  ['width', 'width'],
  ['ref-text', 'referenceAsText'],
  ['A1-ref-style-flag', 'a1Style'],
  // Dates and times.
  ['year', 'year'],
  ['month', 'month'],
  ['day', 'day'],
  ['hour', 'hour'],
  ['minute', 'minute'],
  ['second', 'second'],
  ['date-value', 'date'],
  ['serial-value', 'date'],
  ['time-value', 'time'],
  ['date-time-string', 'dateAsText'],
  ['start-date', 'startDate'],
  ['end-date', 'endDate'],
  ['month-offset', 'numberOfMonths'],
  ['day-offset', 'numberOfWorkingDays'],
  ['holidays', 'holidays'],
  ['unit', 'unit'],
  ['weekday-start-flag', 'weekStartCode'],
  ['basis', 'dayCountBasis'],
  // TRUE selects the European method (18.17.7.79).
  ['method-flag', 'europeanMethod'],
  // Text.
  ['string', 'text'],
  ['format', 'format'],
  ['number-chars', 'numberOfCharacters'],
  ['start-pos', 'startPosition'],
  ['old-string', 'oldText'],
  ['new-string', 'newText'],
  ['occurrence', 'occurrence'],
  ['replication-count', 'numberOfTimes'],
  // Loans, cash flows and depreciation.
  ['rate', 'ratePerPeriod'],
  ['nper', 'numberOfPeriods'],
  ['per', 'period'],
  ['period', 'period'],
  ['pmt', 'paymentPerPeriod'],
  ['pv', 'presentValue'],
  ['fv', 'futureValue'],
  ['type', 'paymentTiming'],
  ['guess', 'estimatedRate'],
  ['values', 'cashFlows'],
  ['dates', 'dates'],
  ['finance-rate', 'financeRate'],
  ['reinvest-rate', 'reinvestmentRate'],
  ['cost', 'cost'],
  ['salvage', 'salvageValue'],
  ['life', 'usefulLife'],
  ['factor', 'declineFactor'],
  ['nominal-rate', 'nominalRate'],
  ['effect-rate', 'effectiveRate'],
  ['npery', 'periodsPerYear'],
]);

/** The phrase of `FUNCTION parameter`, where the same name means another thing in that function. */
const OWN_LABELS: ReadonlyMap<string, Label> = new Map([
  ['AND argument', 'test'],
  ['OR argument', 'test'],
  ['COUNT argument', 'valueOrRange'],
  ['COUNTA argument', 'valueOrRange'],
  ['CONCATENATE argument', 'text'],
  ['SUMPRODUCT argument', 'range'],
  ['SUBTOTAL argument', 'range'],
  ['NPV argument', 'cashFlows'],
  ['CHOOSE argument', 'value'],
  ['INDEX reference', 'range'],
  ['MOD y', 'divisor'],
  ['POWER y', 'power'],
  ['EXP x', 'power'],
  ['CHAR x', 'characterCode'],
  ['PERCENTILE k', 'percentile'],
  ['TIMEVALUE date-time-string', 'timeAsText'],
  ['REPLACE string-1', 'text'],
  ['REPLACE string-2', 'newText'],
  ['FIND string-1', 'textToFind'],
  ['FIND string-2', 'textToSearch'],
  ['SEARCH string-1', 'textToFind'],
  ['SEARCH string-2', 'textToSearch'],
  ['EXACT string-1', 'firstText'],
  ['EXACT string-2', 'secondText'],
  // Each flow is discounted by its days over 365 (18.17.7.350).
  ['XNPV rate', 'annualRate'],
  // The first period counts `month` twelfths of a year (18.17.7.80).
  ['DB month', 'monthsInFirstYear'],
]);

/** The phrases with a number, for a list whose arguments go in pairs or are chosen by position. */
const NUMBERED: ReadonlyMap<Label, Label> = new Map([
  ['range', 'rangeNumber'],
  ['condition', 'conditionNumber'],
  ['value', 'valueNumber'],
]);

const MORE = '…';

/** Hebrew, Arabic and the other scripts that read from right to left in the first plane. */
const RIGHT_TO_LEFT = /[\u0590-\u08ff\ufb1d-\ufdff\ufe70-\ufefc]/;

/** The parameter name of `raw`, with no option marks, and in a list with no number. */
function parameterOf(raw: string, repeats: boolean): string {
  const written = raw.startsWith('[') ? raw.slice(1, -1) : raw;
  return repeats ? written.replace(/-\d+$/, '') : written;
}

const labelKey = (name: string, parameter: string): Label | undefined =>
  OWN_LABELS.get(`${name} ${parameter}`) ?? LABELS.get(parameter);

/**
 * The key in `formulaBar.argument` of the argument `active` of a hint from `formula-suggest.ts`, or
 * undefined past the last argument and for a parameter with no phrase. @internal
 */
export function argumentLabel(
  name: string,
  args: readonly string[],
  active: number
): string | undefined {
  const raw = args[active];
  if (raw === undefined || raw === MORE) return undefined;
  const written = parameterOf(raw, false);
  // `REPLACE` has `string-1` and `string-2`, which are two parameters and not a list.
  return labelKey(name, written) ?? labelKey(name, parameterOf(raw, true));
}

/** The argument `raw` of `name` in the user's words. `group` is its number in a numbered list. */
function labelOf(name: string, raw: string, repeats: boolean, group: number, t: EditorTranslate) {
  const optional = raw.startsWith('[');
  const parameter = parameterOf(raw, repeats);
  const label = labelKey(name, parameter);
  // A parameter that has no phrase yet keeps its name in the standard.
  if (!label) return raw;
  const numbered = group > 0 ? NUMBERED.get(label) : undefined;
  const phrase = numbered
    ? t(`formulaBar.argument.${numbered}`, { n: group })
    : t(`formulaBar.argument.${label}`);
  // A signature reads from left to right. An isolate keeps the arguments in their order when a
  // phrase reads from right to left.
  const text = RIGHT_TO_LEFT.test(phrase) ? `\u2068${phrase}\u2069` : phrase;
  // The grammar of IF (18.17.7.147) has the first comma outside the option: the place of this
  // argument is always there, and only its value can be empty.
  return optional && !(name === 'IF' && parameter === 'value-if-true') ? `[${text}]` : text;
}

/** The arguments to show, in the user's words, and the place of the active one among them. */
function labeled(name: string, args: readonly string[], active: number, t: EditorTranslate) {
  const repeats = args[args.length - 1] === MORE;
  const count = repeats ? args.length - 1 : args.length;
  // A list starts with its first group, `name-1`, and the second one is an option, `[name-2]`.
  const first = repeats ? args.findIndex((arg) => arg.endsWith('-1')) : count;
  const size = repeats ? args.findIndex((arg) => arg.startsWith('[')) - first : 0;
  const paired = size > 1 || name === 'CHOOSE';
  const label = (i: number): string => {
    const group = i < first ? 0 : Math.floor((i - first) / size) + 1;
    return labelOf(name, args[i]!, i >= first, paired ? group : 0, t);
  };
  const shown: string[] = [];
  let at: number | null = null;
  const show = (from: number, to: number): void => {
    for (let i = from; i < to; i += 1) {
      if (i === active) at = shown.length;
      shown.push(label(i));
    }
  };
  if (!repeats) {
    show(0, count);
  } else {
    const second = first + size;
    // The second group shows how the list goes on. The group of the caret takes its place.
    const open = Math.max(second, active - ((active - first) % size));
    const from = open < count ? open : second;
    show(0, second);
    if (from > second) shown.push(MORE);
    show(from, from + size);
    shown.push(MORE);
  }
  // Past the last argument, no argument is active.
  return { args: shown, active: at ?? shown.length };
}

/**
 * The signature of a suggestion in the user's words, such as `SUMIF(range, condition, [sum range])`.
 * @internal
 */
export function formulaSignatureLabel(
  choice: Pick<FormulaSuggestion, 'name' | 'signature'>,
  t: EditorTranslate
): string {
  const { name, signature } = choice;
  const list = signature.slice(name.length + 1, -1);
  const { args } = labeled(name, list === '' ? [] : list.split(', '), 0, t);
  return `${name}(${args.join(', ')})`;
}

/**
 * A hint with its arguments in the user's words. `active` is the place of the same argument in the
 * new `args`, or past them when the call has too many arguments. @internal
 */
export function formulaHintLabels(hint: FormulaHint, t: EditorTranslate): FormulaHint {
  return { name: hint.name, ...labeled(hint.name, hint.args, hint.active, t) };
}

/**
 * A missing argument and its call in the user's words, the same as in the hint: `digits` and
 * `ROUND(number, digits)` for `=ROUND(F20)` (ECMA-376 Part 1, 18.17.7.278). @internal
 */
export function missingArgumentLabels(
  { function: name, argument, signature }: MissingArgument,
  t: EditorTranslate
): { readonly function: string; readonly argument: string; readonly signature: string } {
  const list = signature.slice(name.length + 1, -1).split(', ');
  const { args, active } = labeled(name, list, list.indexOf(argument), t);
  return {
    function: name,
    argument: args[active] ?? argument,
    signature: `${name}(${args.join(', ')})`,
  };
}

/**
 * A row of the list: a function with its signature, or a name with where it applies. `advice` says
 * that the typed name is another one, and how to take the row. @internal
 */
export function formulaChoiceLabel(
  choice: FormulaSuggestion | FormulaNameChoice,
  t: EditorTranslate
): { readonly name: string; readonly signature: string; readonly advice?: string } {
  if (!('kind' in choice)) {
    const row = { name: choice.name, signature: formulaSignatureLabel(choice, t) };
    return choice.correction ? { ...row, advice: t('formulaBar.correction') } : row;
  }
  const label =
    choice.kind === 'sheet'
      ? 'formulaBar.sheetChoice'
      : choice.scope === 'sheet'
        ? 'formulaBar.localChoice'
        : 'formulaBar.workbookChoice';
  return { name: choice.name, signature: t(label) };
}
