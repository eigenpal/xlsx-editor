// The data validation of entered values (`x:dataValidation`, `CT_DataValidation`, ECMA-376 Part 1,
// 18.3.1.32), DOM-free: the first value of an edit that a checked rule of its worksheet excludes
// (`cascade/data-validation.ts`), as a refusal of the whole edit.
// `CellEditing` asks it before every transaction, so a typed value, the formula bar,
// `enterValue`, and each lane of a paste take one check, in a connected session too.
//
// Only `setCellValue` enters a value. A clear removes values, also with one `setCellValue` for each
// cell between many hidden lines (`emptiesCell`), and an undo or a redo puts back a stored state,
// so no rule refuses them. The paste of a cut clears its source and enters its cells in one edit:
// only the cells that it enters are checked, an empty one too. A value that the cell already stores
// enters nothing either: a paste of a record over an old invalid value applies. The store and the
// automation host do not check: they also apply the edits of other writers.

import { numericDateOrder } from '../cascade/number-format/date-order.ts';
import {
  cellFormat,
  cellValue,
  EN_US,
  sameNumberLocale,
  type NumberLocale,
  type ResolvedCellFormat,
} from '../cascade/index.ts';
import {
  enteredValue,
  ruleExcludes,
  sheetValidations,
  type EnteredValue,
  type ItemReader,
  type ValidationOperator,
  type ValidationRule,
  type ValidationTest,
} from '../cascade/data-validation.ts';
import {
  cellKey,
  formatCellRef,
  sheetIndex,
  xmlPartOf,
  type CellInput,
  type WorkbookIndex,
  type WorkbookOp,
  type XlsxPackage,
} from '../store/index.ts';
import type { Element } from '../store/package/tree.ts';
import { parseCellRef } from '../store/cell-ref.ts';
import { sheetByName } from '../store/workbook/workbook-index.ts';
import { clearsValue } from '../store/store/clear-range.ts';
import type { GridPoint } from '../contracts/index.ts';
import type { EditRoute, EditTarget } from './editing-host.ts';
import {
  displayName,
  displayText,
  readCellEntry,
  refusalOf,
  type EditRefusal,
} from './cell-input.ts';
import { resolvedFormatAt } from './editor-model.ts';
import { numberEditText } from './typed-forms.ts';
import { emptiesCell } from './shown-cells.ts';

/**
 * The most checks of one value against one rule range that an edit makes. One entered value
 * makes at most one check for each range of the sheet (`MAX_VALIDATION_RANGES`), so only a
 * paste can pass it.
 */
export const MAX_VALIDATION_CHECKS = 4_000_000;
/**
 * The checks that one read of a list item counts as. An edit over cells with several date orders
 * reads the lists of the sheet once for each order, and each order after the first counts.
 */
const CHECKS_PER_ITEM_READ = 16;

/** A catalog key, one for each reason of a refused value or a refused paste. @public */
export type ValidationReasonKey =
  | `editing.validationRefused.${'tooMany' | 'message' | 'blank' | 'list'}`
  | `editing.validationRefused.${'listDates' | 'messageDates'}`
  | `editing.validationRefused.${'whole' | 'decimal'}.${ValidationOperator}`
  | `editing.validationPasteRefused.${'message' | 'blank' | 'list'}`
  | `editing.validationPasteRefused.${'listDates' | 'messageDates'}`
  | `editing.validationPasteRefused.${'listSource' | 'messageSource'}`
  | `editing.validationPasteRefused.${'listCopied' | 'messageCopied'}`
  | `editing.validationPasteRefused.${'whole' | 'decimal'}.${ValidationOperator}`;

/** The family of a message: a paste has no open cell edit that Escape can cancel. */
type ValidationFamily = `editing.${'validationRefused' | 'validationPasteRefused'}`;

/**
 * Why a data validation rule refused an edit. `refusalText` shows it.
 *
 * @public
 */
export interface ValidationReason {
  /** The catalog key of the message for the edit. */
  readonly key: ValidationReasonKey;
  /**
   * The parameters of the message. `subject` is the cell. `message` is the error text of the rule
   * (`x:dataValidation/@error`), and `items` are the values of its list, without control
   * characters and cut to 255 characters. In `listDates` and `messageDates`, a list date has the
   * year-first form that the cell accepts for it, such as `06/12/2026 (2026-06-12)`. When such a
   * list is cut, the dates that can be two days come first. In `listSource` and `messageSource`, `source` is the
   * source cell of the paste, and `sourceItems` has the list dates that it reads in another way than
   * the cell, each with the form for the source cell. The same dates come first in `items`. In
   * `listCopied` and `messageCopied`, the copy reads list dates in another way, but the editor
   * cannot name a source cell that does so now. `a` and `b` are the numbers of the rule.
   * The text is from the file: show it as text, never as HTML.
   */
  readonly params?: Readonly<Record<string, string>>;
}

interface Entry {
  readonly at: GridPoint;
  readonly value: CellInput;
}

/** What an edit enters on one sheet, by cell. */
interface SheetEntries {
  readonly cells: Map<number, Entry>;
  /** The cell format index (`x:c/@s`) that a copied cell brings. */
  readonly formats: Map<number, number>;
}

/**
 * The entered values of `ops`, and the cell formats that they bring, by sheet name. The last write
 * of a cell wins, as in the store. A clear enters nothing, and it hides no entry of its cell.
 */
function entriesOf(ops: readonly WorkbookOp[]): Map<string, SheetEntries> {
  const sheets = new Map<string, SheetEntries>();
  for (const op of ops) {
    if ((op.op !== 'setCellValue' && op.op !== 'setCellFormatIndex') || emptiesCell(op)) continue;
    const at = parseCellRef(op.ref);
    if (!at) continue;
    let entries = sheets.get(op.sheet);
    if (!entries) sheets.set(op.sheet, (entries = { cells: new Map(), formats: new Map() }));
    const key = cellKey(at.row, at.col);
    if (op.op === 'setCellValue') entries.cells.set(key, { at, value: op.value });
    else entries.formats.set(key, op.index);
  }
  return sheets;
}

const before = (a: GridPoint, b: GridPoint): boolean =>
  a.row < b.row || (a.row === b.row && a.col < b.col);

type Found = { readonly at: GridPoint; readonly rule: ValidationRule; readonly value: CellInput };

/**
 * The first cell of `cells`, by row and then column, that a rule excludes, or `limit` when the
 * edit needs more than `MAX_VALIDATION_CHECKS` checks. The part of a range inside the bounds of
 * the edit is walked cell by cell when it is smaller than the edit, and else the entered cells
 * are. So the work never depends on the size that a rule names. Each value is read once, for all
 * the rules of its cell, with the readers of that cell (`readersAt`).
 */
function firstExcluded(
  rules: readonly ValidationRule[],
  cells: ReadonlyMap<number, Entry>,
  readersAt: (at: GridPoint) => CellReaders
): Found | 'limit' | undefined {
  let [top, left, bottom, right] = [Infinity, Infinity, -1, -1];
  for (const { at } of cells.values()) {
    top = Math.min(top, at.row);
    left = Math.min(left, at.col);
    bottom = Math.max(bottom, at.row);
    right = Math.max(right, at.col);
  }
  const values = new Map<Entry, { readonly value: EnteredValue; readonly readItem: ItemReader }>();
  const readers = new Set<ItemReader>();
  let items: number | undefined;
  let checks = 0;
  let found: Found | undefined;
  const check = (entry: Entry, rule: ValidationRule): void => {
    if (found && !before(entry.at, found.at)) return;
    let read = values.get(entry);
    if (!read) {
      const { readItem, readText } = readersAt(entry.at);
      if (!readers.has(readItem) && readers.add(readItem).size > 1)
        checks += CHECKS_PER_ITEM_READ * (items ??= itemCount(rules));
      if (checks > MAX_VALIDATION_CHECKS) return;
      values.set(entry, (read = { value: enteredValue(entry.value, readText), readItem }));
    }
    if (ruleExcludes(rule, read.value, read.readItem))
      found = { at: entry.at, rule, value: entry.value };
  };
  for (const rule of rules)
    for (const range of rule.ranges) {
      const t = Math.max(top, range.firstRow);
      const l = Math.max(left, range.firstCol);
      const b = Math.min(bottom, range.lastRow);
      const r = Math.min(right, range.lastCol);
      if (t > b || l > r) continue;
      const area = (b - t + 1) * (r - l + 1);
      checks += Math.min(area, cells.size);
      if (checks > MAX_VALIDATION_CHECKS) return 'limit';
      if (area <= cells.size) {
        for (let row = t; row <= b; row += 1)
          for (let col = l; col <= r; col += 1) {
            const entry = cells.get(cellKey(row, col));
            if (entry) check(entry, rule);
          }
      } else
        for (const entry of cells.values())
          if (entry.at.row >= t && entry.at.row <= b && entry.at.col >= l && entry.at.col <= r)
            check(entry, rule);
      if (checks > MAX_VALIDATION_CHECKS) return 'limit';
    }
  return found;
}

/** The items of the different lists of `rules`: rules with one text share one list. */
function itemCount(rules: readonly ValidationRule[]): number {
  let n = 0;
  for (const test of new Set(rules.map((r) => r.test)))
    if (test.kind === 'list') n += test.items.length;
  return n;
}

/** How the texts of one cell read as typed input. */
interface CellReaders {
  /** An item of a list, in US English and in the locale, or the one day that it can be. */
  readonly readItem: ItemReader;
  /**
   * A text in the locale only, as the entry of the cell reads it. With a decimal comma, the cell
   * stores `0.75` as text, so the text is no number for a rule either.
   */
  readonly readText: ItemReader;
  /** The days that a date with the day or the month first has in the two orders. */
  readonly readOrders: ItemReader;
}

/** Codes that order a typed date day first and month first, with each separator (`readDate`). */
const DATE_ORDERS = ['dd.mm.yyyy', 'mm.dd.yyyy'] as const;
/** A date with the day or the month first. With a decimal point, `2.5` is a number. */
const SHORT_DATE = /^\d{1,2}(?:[-/]\d{1,2}|\.\d{1,2}\.\d)/;
/** Such a date with a four-digit year, whose other two numbers are the day and the month. */
const FULL_DATE = /^\d{1,2}([-/.])\d{1,2}\1\d{4}(?: |$)/;

/** The last readers of list items: the lists of a sheet keep their items while they stay. */
let lastReaders:
  | {
      readonly locale: NumberLocale;
      readonly date1904: boolean;
      readonly year: number;
      /** By date order (`orderKey`), so an edit over many formats reads a list a few times only. */
      readonly byOrder: Map<string, CellReaders>;
    }
  | undefined;

/** The date order that a cell format states, as a key: codes with one key read each date alike. */
function orderKey(formatCode: string | undefined): string {
  const order = formatCode === undefined ? undefined : numericDateOrder(formatCode);
  return order ? `${order.order}|${order.dot}|${order.shortYear}` : '';
}

/**
 * The readers of texts as typed input for a locale and a date system, by the number format code of
 * the cell. A file keeps the text of a list in one form for all locales, so an item reads in US
 * English too. A date reads in the day and month order of the cell's own code
 * (`x:numFmt/@formatCode`, `CT_NumFmt`, ECMA-376 Part 1, 18.8.30) when that code states one for a
 * date of this form, as `typedInput` reads the entry: the order then stands in place of the US order
 * and of the locale order. The code `yyyy-mm-dd` states none for `01/09/2026` (`readDate`). The
 * standard gives a list item no date order (`x:formula1`, 18.3.1.44). An item that is no date in
 * those orders, and that is one day only, is that day: `15/09/2026` has no month 15. The year is the
 * one that a typed date with no year takes.
 */
function itemReaders(
  locale: NumberLocale,
  date1904: boolean
): (formatCode: string | undefined) => CellReaders {
  const year = new Date().getFullYear();
  if (
    lastReaders?.year !== year ||
    lastReaders.date1904 !== date1904 ||
    !sameNumberLocale(lastReaders.locale, locale)
  )
    lastReaders = { locale, date1904, year, byOrder: new Map() };
  const { byOrder } = lastReaders;
  const locales = sameNumberLocale(locale, EN_US) ? [EN_US] : [EN_US, locale];
  return (formatCode) => {
    const key = orderKey(formatCode);
    let read = byOrder.get(key);
    if (!read) {
      const readAs = (text: string, l: NumberLocale, code: string | undefined) =>
        readCellEntry(text, l, { date1904, year, formatCode: code }).value;
      const readOrders: ItemReader = (text) => DATE_ORDERS.map((o) => readAs(text, EN_US, o));
      const readItem: ItemReader = (text) => {
        const values = locales.map((l) => readAs(text, l, formatCode));
        if (!FULL_DATE.test(text) || values.some((v) => v.type === 'number')) return values;
        const days = readOrders(text).flatMap((v) => (v.type === 'number' ? [v] : []));
        return days.length > 0 && days.every((d) => d.value === days[0]!.value) ? days : values;
      };
      const readText: ItemReader = (text) => [readAs(text, locale, formatCode)];
      byOrder.set(key, (read = { readItem, readText, readOrders }));
    }
    return read;
  };
}

/**
 * Whether a write of `value` leaves the value of a cell as it is. A formula cell changes, also
 * when its result equals the value. An error cell and the text of its error show the same.
 */
function keepsValue(
  pkg: XlsxPackage,
  index: WorkbookIndex,
  cell: Element | undefined,
  value: CellInput
): boolean {
  if (value.type === 'empty') return !cell || !clearsValue(cell);
  if (!cell || value.type === 'formula') return false;
  const stored = cellValue(pkg, index, cell, false);
  if (stored.formula) return false;
  const old = stored.value;
  switch (old.kind) {
    case 'number':
    case 'boolean':
      return old.kind === value.type && old.value === value.value;
    case 'string':
      return value.type === 'string' && old.text === value.value;
    case 'error':
      return value.type === 'string' && old.code === value.value;
    default:
      return false;
  }
}

/** A number of a rule in the decimal separator of the locale. */
const numberText = (n: number, locale: NumberLocale): string =>
  String(n).replace('.', locale.decimal);

/** Join lines and tabs from the rule before the message limit applies. */
const validationText = (text: string): string =>
  displayText(text.replace(/[\t\r\n]+/g, ' '), 255).trim();

/** The most characters of a list that a message shows. */
const MAX_LIST_TEXT = 255;

/** The need of a list date for its year-first form (`itemText`). */
const [NO_FORM, SAVES_TEXT, TWO_DAYS] = [0, 1, 2];
/** The rank of an item that the two cells of a paste read in different ways. */
const OTHER_WAY = 4;

/** One item of a list as a message can show it. */
interface Choice {
  /** Its text for each cell of the message, a date with its year-first form where one is needed. */
  readonly texts: readonly string[];
  /** The items with a higher rank come first: `OTHER_WAY`, plus the highest `need` of the cells. */
  readonly rank: number;
}

/**
 * A list item as a cell with these readers takes it (none for a cell with the Text format): a date
 * with its year-first form, such as `06/12/2026 (2026-06-12)`. `need` says whether a message needs
 * the form: the date can be two days, or the cell saves its list text as text. Else a user who meant
 * 6 December, which such a cell refuses, can enter `06/12/2026` and save 12 June. The form is in
 * ISO 8601, as the standard writes a date (ECMA-376 Part 1, 18.17.4), and a cell reads it alike in
 * each order. It is the day that the cell saves for the list text, or the one day that the rule
 * accepts for it (`readItem`).
 */
function itemText(
  item: string,
  readers: CellReaders | undefined,
  locale: NumberLocale,
  date1904: boolean
): { readonly text: string; readonly need: number } {
  const name = validationText(item);
  if (!readers || !SHORT_DATE.test(item)) return { text: name, need: NO_FORM };
  const days = (read: ItemReader) =>
    new Set(read(item).flatMap((v) => (v.type === 'number' ? [v.value] : [])));
  const [saved] = days(readers.readText);
  const accepted = saved === undefined ? days(readers.readItem) : new Set([saved]);
  if (accepted.size !== 1) return { text: name, need: NO_FORM };
  const [day] = accepted;
  const text = `${name} (${numberEditText(day!, 'yyyy-mm-dd', locale, date1904)})`;
  if (saved === undefined) return { text, need: SAVES_TEXT };
  const twoDays = [...days(readers.readOrders)].some((d) => d !== saved);
  return { text, need: twoDays ? TWO_DAYS : NO_FORM };
}

/**
 * The texts of `choices` for each of the first `cells` cells, each of at most `limit` characters.
 * The cells show the same choices, so a user can compare them. The cut keeps each date with its form.
 */
function shownChoices(
  choices: readonly Choice[],
  cells: number,
  limit: number
): { readonly texts: readonly string[]; readonly cut: boolean } {
  let texts: readonly string[] = Array.from({ length: cells }, () => '');
  for (const choice of choices) {
    const next = texts.map((t, i) => (t === '' ? '' : `${t}, `) + choice.texts[i]!);
    if (next.some((t) => [...t].length > limit - 3)) {
      const cut = (t: string, i: number) =>
        t === '' ? displayText(choice.texts[i]!, limit) : `${t}, …`;
      return { texts: texts.map(cut), cut: true };
    }
    texts = next;
  }
  return { texts, cut: false };
}

/**
 * The parameters of a list whose dates need their forms (`itemText`), or undefined. `own` is the
 * format of the refused cell, and `source` the one of the cell that a user can correct and copy
 * again. When the two cells read items in different ways, `sourceItems` has those items as the source
 * cell takes them, `items` starts with the same ones, and the two share the space of one list. The
 * whole list decides this before any cut, so a difference in its last item shows too. A single list
 * keeps its order while it fits, and else the dates that can be two days come first. An item that the
 * list repeats shows once.
 */
function listForms(
  items: readonly string[],
  own: ResolvedCellFormat,
  source: ResolvedCellFormat | undefined,
  by: {
    readonly readersFor: (format: ResolvedCellFormat) => CellReaders | undefined;
    readonly locale: NumberLocale;
    readonly date1904: boolean;
  }
): { readonly items: string; readonly sourceItems?: string } | undefined {
  const readers = [own, ...(source ? [source] : [])].map(by.readersFor);
  // Two formats with one reading need one list.
  if (readers.length > 1 && readers[0] === readers[1]) readers.pop();
  const most = TWO_DAYS + (readers.length > 1 ? OTHER_WAY : 0);
  const seen = new Set<string>();
  const choices: Choice[] = [];
  let first = 0;
  for (const raw of items) {
    const item = raw.trim();
    const key = item.toLowerCase();
    if (seen.has(key) || validationText(item) === '') continue;
    seen.add(key);
    const read = readers.map((r) => itemText(item, r, by.locale, by.date1904));
    const other = read.some((r) => r.text !== read[0]!.text);
    const rank = (other ? OTHER_WAY : 0) + Math.max(...read.map((r) => r.need));
    choices.push({ texts: read.map((r) => r.text), rank });
    // The items that come first fill the message: no later item can show or change it.
    if (rank === most && (first += [...read[0]!.text].length) > MAX_LIST_TEXT) break;
  }
  if (choices.every((c) => c.rank % OTHER_WAY === NO_FORM)) return undefined;
  const ranked = () => [...choices].sort((a, b) => b.rank - a.rank);
  const other = ranked().filter((c) => c.rank >= OTHER_WAY);
  if (other.length > 0) {
    const half = Math.floor(MAX_LIST_TEXT / 2);
    const both = shownChoices(other, 2, half);
    const [items, sourceItems] = both.texts as [string, string];
    // After a cut, `items` has no date whose other reading the message leaves out.
    if (both.cut) return { items, sourceItems };
    return { items: shownChoices(ranked(), 1, half).texts[0]!, sourceItems };
  }
  const all = shownChoices(choices, 1, MAX_LIST_TEXT);
  return { items: (all.cut ? shownChoices(ranked(), 1, MAX_LIST_TEXT) : all).texts[0]! };
}

/** The message key and the parameters of a rule with no text of its own. */
function ruleReason(
  test: ValidationTest,
  locale: NumberLocale,
  family: ValidationFamily
): Required<ValidationReason> {
  if (test.kind === 'list') {
    const items = [...new Set(test.items.map((i) => i.trim()))].filter((i) => i !== '');
    return {
      key: `${family}.list`,
      params: { items: validationText(items.join(', ')) },
    };
  }
  const a = numberText(test.a, locale);
  return {
    key: `${family}.${test.kind}.${test.operator}`,
    params:
      test.operator === 'between' || test.operator === 'notBetween'
        ? { a, b: numberText(test.b, locale) }
        : { a },
  };
}

/** A source cell of a paste, by the present name of its sheet. */
export interface SourceCell {
  readonly sheet: string;
  readonly partName: string;
  readonly at: GridPoint;
}

/** What a paste knows about its cells. */
export interface PastedCells {
  /**
   * The cell now that a pasted cell came from, or undefined for text from elsewhere and for a
   * source that can have moved since the copy.
   */
  readonly sourceOf: (at: GridPoint) => SourceCell | undefined;
}

/** Plain text from outside the workbook has no source cell to name in a refusal. */
export const PLAIN_CELLS: PastedCells = { sourceOf: () => undefined };

/**
 * Why the values of `ops` are refused, or null: `data-validation`, with the message of the rule
 * in `validation`, or the store's own refusal when the store refuses the ops too. So a locked cell
 * or a formula range keeps its reason, and a dry run happens only for a refused edit. A connected
 * session that cannot send the ops gives its reason first (`route`). The ops of a paste (`pasted`)
 * get the messages of a paste.
 */
export function validationRefusal(
  target: Pick<EditTarget, 'pkg' | 'index' | 'store'>,
  ops: readonly WorkbookOp[],
  locale: NumberLocale,
  route?: EditRoute | null,
  pasted?: PastedCells
): EditRefusal | null {
  const refusal = excludedEntry(target, ops, locale, pasted);
  if (!refusal) return null;
  const unsent = route?.unsent?.(target.store, ops);
  if (unsent && !unsent.ok) return unsent.refusal;
  const dry = target.store.dryRun(ops);
  return dry.ok ? refusal : refusalOf(dry.rejection);
}

function excludedEntry(
  { pkg, index }: Pick<EditTarget, 'pkg' | 'index'>,
  ops: readonly WorkbookOp[],
  locale: NumberLocale,
  pasted: PastedCells | undefined
): EditRefusal | null {
  const readersOf = itemReaders(locale, index.date1904);
  for (const [name, { cells, formats }] of entriesOf(ops)) {
    const part = xmlPartOf(pkg, sheetByName(index, name)?.partName);
    const rules = part ? sheetValidations(part.root) : [];
    if (!part || rules.length === 0) continue;
    const stored = sheetIndex(part).cells;
    for (const [key, { value }] of cells)
      if (keepsValue(pkg, index, stored.get(key)?.el, value)) cells.delete(key);
    // A copied cell brings its cell format (`x:c/@s`, an index into `x:cellXfs`, `CT_CellXfs`,
    // ECMA-376 Part 1, 18.8.10), so its list reads as the cell then shows a date, and as it reads the
    // next typed date. An entry of text has the format before the edit, by which `typedInput` read
    // it: the number format of its own form (`applyFormat`) comes after the reading. Hidden cells of
    // a paste have no op, so each cell keeps its own format.
    const ownFormat = (at: GridPoint) => resolvedFormatAt(pkg, index, part.partName, at);
    const broughtFormat = (at: GridPoint) => {
      const xf = formats.get(cellKey(at.row, at.col));
      return xf === undefined ? undefined : cellFormat(pkg, index, String(xf)).format;
    };
    const found = firstExcluded(rules, cells, (at) =>
      readersOf((broughtFormat(at) ?? ownFormat(at)).formatCode)
    );
    if (!found) continue;
    if (found === 'limit')
      return { code: 'data-validation', validation: { key: 'editing.validationRefused.tooMany' } };
    const subject = `${name}!${formatCellRef(found.at)}`;
    const message = validationText(found.rule.error ?? '');
    const { test } = found.rule;
    const family = pasted ? 'editing.validationPasteRefused' : 'editing.validationRefused';
    // The refused edit changes no format, so an entry in the cell reads by the format that the cell
    // has. A corrected source cell brings the format that it has now, also when the copy is older.
    const own = ownFormat(found.at);
    const from = pasted?.sourceOf(found.at);
    const readersFor = ({ numFmtId, formatCode }: ResolvedCellFormat) =>
      // A cell with the Text format saves no day.
      (formatCode ?? (numFmtId === 49 ? '@' : undefined)) === '@'
        ? undefined
        : readersOf(formatCode);
    const formsFor = (source: ResolvedCellFormat | undefined) =>
      test.kind === 'list' && found.value.type !== 'empty'
        ? listForms(test.items, own, source, { readersFor, locale, date1904: index.date1904 })
        : undefined;
    const source = from && resolvedFormatAt(pkg, index, from.partName, from.at);
    const brought = pasted && broughtFormat(found.at);
    let forms = formsFor(source);
    let copied = false;
    // The source cell is gone or has another format since the copy, and the copy keeps the old one.
    if (
      brought &&
      forms?.sourceItems === undefined &&
      (!source || readersFor(source) !== readersFor(brought))
    ) {
      const copy = formsFor(brought);
      copied = copy?.sourceItems !== undefined;
      // The message names no source cell here, so it has the list for the refused cell only.
      if (copied) forms = { items: copy!.items };
    }
    const reason = (): Required<ValidationReason> => {
      const text = message ? { message } : undefined;
      if (from && forms?.sourceItems !== undefined)
        return {
          key: `editing.validationPasteRefused.${text ? 'messageSource' : 'listSource'}`,
          params: {
            ...text,
            items: forms.items,
            source: displayName(`${from.sheet}!${formatCellRef(from.at)}`),
            sourceItems: forms.sourceItems,
          },
        };
      if (forms && copied)
        return {
          key: `editing.validationPasteRefused.${text ? 'messageCopied' : 'listCopied'}`,
          params: { ...text, items: forms.items },
        };
      if (forms)
        return {
          key: `${family}.${text ? 'messageDates' : 'listDates'}`,
          params: { ...text, items: forms.items },
        };
      if (text) return { key: `${family}.message`, params: text };
      if (found.value.type === 'empty') return { key: `${family}.blank`, params: {} };
      return ruleReason(test, locale, family);
    };
    const { key, params } = reason();
    return {
      code: 'data-validation',
      subject,
      validation: { key, params: { ...params, subject: displayName(subject) } },
    };
  }
  return null;
}
