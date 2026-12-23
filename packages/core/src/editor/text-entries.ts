// The notice of typed or pasted text that looks like a number or a date and is stored as text.
// It changes no value and refuses nothing. The editor does not guess what `1,2` or `30/12/2026`
// means in another locale, so the text stays as the user entered it and the notice names the cell.
//
// ECMA-376 Part 1: such a cell has a string type in `x:c/@t` (`CT_Cell`, 18.3.1.4, `ST_CellType`,
// 18.18.11), so `SUM` ignores it in a reference (18.17.7.306). The standard does not say how an
// application reads typed text. The number format of the cell (`x:numFmt/@formatCode`,
// `CT_NumFmt`, 18.8.30) tells what the field holds.
//
// Which entries count: the text is stored as a string, the field holds numbers, dates, or times
// (`fieldsOf`), and the text has the shape of such a value (`shapeOf`). A label, text with a
// leading apostrophe, and a cell with the Text format (`@`, id 49 of 18.8.30) give no notice. The
// example of the notice fits the format that the cell has now: a date in a cell that shows hours
// would store another value than the user means.
//
// When: a note belongs to steps of the undo history, not only to a cell. It starts at the step that
// stores the text and ends before the step that changes it (`Span`). An undo or a redo moves the
// position over the steps, so it shows the notes of the step that it gives back, also the note of
// a text that a later entry replaced. An apostrophe before the text that the cell holds adds no
// step. It removes the note from each step of its span, because each one holds the text that the
// user keeps. The Text format only hides the note while the cell has it. The notes of steps that
// the history dropped go with them.
//
// The entries of an edit wait with its ops (`noteEntries`), and nothing reads their cells. The
// store applies them (`transactEntries`), and the snapshot that the change publishes finds their
// notes (`follow`), from the workbook as it was just before that edit. So a refused edit notes
// nothing and reads nothing. A connected edit is noted with its receipt, when the entries that the
// user sent before it are in the workbook: a field can depend on them.
//
// Work: an entry that is no string, or has no digit, reads no cell. Else each entry reads its cell
// format, and each column at most one cell above the edit. An edit stops at `MAX_NOTED` notes. A
// new edit reads the text and the format of each noted cell once, for at most `MAX_NOTED` cells. An
// undo and a redo read only the formats: a span tells the text of its steps. A cell keeps no more
// spans than the history has steps.

import type { GridPoint } from '../contracts/index.ts';
import { formatCodeOf, type NumberLocale } from '../cascade/index.ts';
import { dateCodeShows } from '../cascade/number-format/format.ts';
import {
  formatCellRef,
  type TransactOptions,
  type TransactResult,
  type WorkbookDocumentStore,
  type WorkbookOp,
} from '../store/index.ts';
import { historyDepth } from '../store/store/history-depth.ts';
import { readCellEntry, type EditorTranslate, type TypedEntry } from './cell-input.ts';
import { cellContent } from './cell-content.ts';
import type { CellEditing } from './cell-editing.ts';
import type { EditingHost, EditTarget } from './editing-host.ts';
import { groupDigits } from './decimal-reasons.ts';
import { REANNOUNCE } from './editing-checks.ts';
import { resolvedFormatAt } from './editor-model.ts';
import { MAX_ENTRY_LENGTH, readGrouped } from './typed-forms.ts';

/** The most cells that one editor keeps notes of. */
export const MAX_NOTED = 1000;

/**
 * What a field holds, and the value that the notice asks for. `minutes` is a time format that
 * shows no hours, such as `mm:ss`.
 */
export type EntryKind = 'number' | 'percent' | 'date' | 'time' | 'minutes';

/** The notice of the shown sheet. @internal */
export interface TextEntryNotice {
  /** The cell of the last such entry, or the first such cell of the last paste. */
  readonly ref: string;
  readonly kind: 'number' | 'percent' | 'date' | 'time' | 'minutes';
  /** The number of other cells of the sheet with such text. */
  readonly others: number;
  /** More entries came than the editor keeps, so `others` is a lower limit. */
  readonly atLeast: boolean;
  /** Changes with each new entry, so an equal text is announced again. */
  readonly again: boolean;
}

/** One cell that an edit wrote: the text of the user and what the editor stored. */
export interface WrittenEntry {
  readonly at: GridPoint;
  readonly text: string;
  readonly entry: TypedEntry;
}

/** The entries of one edit on a sheet, with the number locale that read them. */
interface WrittenEntries {
  readonly partName: string;
  /** The first row of the block, also when an entry there changes nothing. */
  readonly top: number;
  readonly entries: readonly WrittenEntry[];
  readonly locale: NumberLocale;
}

// ------------------------------------------------------------------ shapes

/** The separators that a number can have in some locale. */
const SEPARATORS: readonly NumberLocale[] = [
  { decimal: '.', group: ',' },
  { decimal: ',', group: '.' },
  { decimal: ',', group: ' ' },
  { decimal: '.', group: ' ' },
  { decimal: '.', group: "'" },
  { decimal: ',', group: "'" },
];

/** A currency symbol, or a currency name that stands beside an amount. */
const CURRENCY =
  '(?:\\p{Sc}|EUR|USD|GBP|CHF|PLN|CZK|SEK|NOK|DKK|HUF|RON|JPY|zł|kr\\.?|Kč|Ft|lei|Fr\\.?)';
const CURRENCY_BEFORE = new RegExp(`^([-+]?) ?${CURRENCY} ?`, 'u');
const CURRENCY_AFTER = new RegExp(` ?${CURRENCY}$`, 'u');
/** A number with groups of two digits before its last group, such as `1,23,456.50`. */
const PAIRED_GROUPS = /^\d{1,2}(?:,\d{2})+,\d{3}(?:\.\d+)?$/;

/** Text with plain spaces, apostrophes, and minus signs, and no space at its ends. */
const plainText = (text: string): string =>
  text
    .trim()
    .replace(/[\u00a0\u2009\u202f]/g, ' ')
    .replace(/\u2019/g, "'")
    .replace(/\u2212/g, '-');

/** Whether text is one number in the separators of some locale. */
function looksLikeNumber(text: string): boolean {
  let s = text;
  if (s.startsWith('(') && s.endsWith(')')) s = s.slice(1, -1);
  s = s.replace(CURRENCY_BEFORE, '$1').replace(CURRENCY_AFTER, '').replace(/ ?%$/, '');
  if (/^[-+]/.test(s)) s = s.slice(1);
  // An export can put the minus sign after the number.
  else if (s.endsWith('-')) s = s.slice(0, -1);
  return PAIRED_GROUPS.test(s) || SEPARATORS.some((l) => readGrouped(s, l) !== undefined);
}

/** A time after a date: `18:00`, `T18:00:00.000Z`, `6:00 PM`. */
const CLOCK = /[ T]\d{1,2}:\d{2}(?::\d{2}(?:[.,]\d{1,9})?)? ?(?:[AaPp][Mm]|Z|[-+]\d{2}:?\d{2})?$/;
const NUMERIC_DATE = /^(\d{1,4}) ?([-/.]) ?(\d{1,4})(?: ?\2 ?(\d{1,4}))?\.?$/;
const MONTHS = [
  'january', 'february', 'march', 'april', 'may', 'june',
  'july', 'august', 'september', 'october', 'november', 'december',
]; // prettier-ignore
const DAYS = ['monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday', 'sunday'];

const names = (list: readonly string[], word: string): boolean =>
  word.length >= 3 && list.some((name) => name.startsWith(word));

/**
 * Whether text is a date. A day and a month with a four-digit year count in each field. A form
 * that can also be a label (`13/25`, `30/13/26`, `Nov 2026`) counts only in a field of dates
 * (`inDates`). The text need not be a valid date: `2026-02-31` counts.
 */
function looksLikeDate(text: string, inDates: boolean): boolean {
  const s = text.replace(CLOCK, '');
  const m = NUMERIC_DATE.exec(s);
  if (m) {
    const sizes = [m[1]!, m[3]!, m[4]].flatMap((p) => (p === undefined ? [] : [p.length]));
    if (sizes.includes(3)) return false;
    const year = sizes.indexOf(4);
    // One year at most, and never between the day and the month.
    if (sizes.lastIndexOf(4) !== year || (sizes.length === 3 && year === 1)) return false;
    return inDates || (sizes.length === 3 && year >= 0);
  }
  if (!inDates || !/^[\p{L}\d ,./-]+$/u.test(s)) return false;
  const parts = (s.toLowerCase().match(/\d+|\p{L}+/gu) ?? []).filter(
    (p, i, all) => !(/^(?:st|nd|rd|th)$/.test(p) && /^\d/.test(all[i - 1] ?? ''))
  );
  const numbers = parts.filter((p) => /^\d/.test(p));
  const words = parts.filter((p) => !/^\d/.test(p));
  if (numbers.some((n) => n.length > 2 && n.length !== 4)) return false;
  if (numbers.length < 1 || numbers.length > 2 || words.length < 1 || words.length > 3)
    return false;
  // An English month name, with at most the name of a day beside it.
  const rest = words.filter((w) => !(names(MONTHS, w) || w === 'sept'));
  if (rest.length === words.length - 1 && rest.every((w) => names(DAYS, w))) return true;
  // A month name in another language: a day and a year of four digits with words between them.
  const [a, b] = [parts[0]!, parts[parts.length - 1]!];
  return numbers.length === 2 && /^\d/.test(a) && /^\d/.test(b) && a.length > 2 !== b.length > 2;
}

/** A time in a form that can stay text: `18.30`, `18h30`, `0600h`, `18.30 Uhr`, `6 p.m.`. */
const TIME = /^\d{1,4}(?: ?[:.,h] ?\d{1,2}){0,2} ?(?:[ap]\.? ?m\.?|h|hrs?\.?|hours?|uhr)?$/i;
/** Hours and minutes with their units: `1h 30m`, `8 hrs 15 min`, `1 hour 30 minutes`. */
const HOURS_MINUTES = /^\d{1,4} ?(?:h|hrs?\.?|hours?) ?\d{1,2} ?(?:m|mins?\.?|minutes?)$/i;

/**
 * The value that `text` stands for in a field that holds `field`, or null for a label. In a field
 * of numbers, the shape of a date comes first: `30.11.2026` is a date there. In a field of dates or
 * of times, only such a value is right: `18.30` in a cell that shows hours is a time, although it
 * also has the shape of a number and of a day and a month.
 */
export function shapeOf(text: string, field: EntryKind): EntryKind | null {
  if (text.length > MAX_ENTRY_LENGTH) return null;
  const s = plainText(text);
  const timed = field === 'time' || field === 'minutes';
  if (timed && (TIME.test(s) || HOURS_MINUTES.test(s))) return field;
  if (looksLikeDate(s, field === 'date')) return timed ? field : 'date';
  return looksLikeNumber(s) ? field : null;
}

// ------------------------------------------------------------------ fields

/** The Text format (built-in id 49, ECMA-376 Part 1, 18.8.30), where an entry stays text. */
const TEXT_FORMAT = '@';

/** The longest number format code that is read for the kind of a field. */
const MAX_CODE_LENGTH = 255;

/** What a number format code shows; `general` for General, null for text and other codes. */
export function formatField(code: string): EntryKind | 'general' | null {
  if (code.length > MAX_CODE_LENGTH) return null;
  const shows = dateCodeShows(code);
  if (shows) return shows;
  // Quoted text, escaped characters, bracketed sections, and spacing show no digit of a value.
  const bare = code.replace(/"[^"]*"|\\.|\[[^\]]*\]|[_*]./g, '').toLowerCase();
  if (bare.includes('general')) return 'general';
  if (!/[0#?]/.test(bare)) return null;
  return bare.includes('%') ? 'percent' : 'number';
}

/** What an entry says about its cell, for the time that the cell keeps the text. */
interface Note {
  readonly text: string;
  readonly field: EntryKind;
  /** The locale that read the entry: in it, no number of a cell has the edit text `text`. */
  readonly locale: NumberLocale;
}

/** The steps of the history, the first and the last, at which the cell holds a noted text. */
interface Span {
  readonly from: number;
  /** `Infinity` while no later step changed the text. */
  to: number;
  readonly note: Note;
  /** The edit that wrote it: a paste gives one number to all its entries. */
  readonly edit: number;
}

interface NotedCell {
  readonly partName: string;
  readonly at: GridPoint;
  spans: Span[];
}

type Opened = Pick<EditTarget, 'pkg' | 'index'>;

/** What the store does now, until a snapshot reads the result. */
type Change =
  | {
      /** The workbook before the edit, or null when the editor shows no workbook to edit. */
      readonly from: Opened | null;
      readonly written: WrittenEntries | undefined;
    }
  | 'undo'
  | 'redo';

interface NotedState {
  readonly store: WorkbookDocumentStore;
  readonly cells: Map<string, NotedCell>;
  /** The step that the workbook is at. A new edit always adds one. */
  at: number;
  /** The revision of the store at that step. */
  revision: number;
  /** The step of the workbook with an empty undo stack: the oldest step that an undo reaches. */
  oldest: number;
  change: Change | null;
  edit: number;
  /** The steps of the notes that the editor dropped: at them, a count is a lower limit. */
  lost: { readonly from: number; readonly to: number } | null;
  /** The notice of a sheet at a revision, until the next change. */
  shown: {
    readonly revision: number;
    readonly partName: string;
    readonly notice: TextEntryNotice | null;
  } | null;
}

const states = new WeakMap<CellEditing, NotedState>();
/** The entries of an edit that the store did not apply yet, by the ops of the edit. */
const waiting = new WeakMap<readonly object[], WrittenEntries>();

const keyOf = (partName: string, at: GridPoint): string => `${at.row}:${at.col}:${partName}`;

/** The span of a cell that covers the step `at`. */
const spanAt = (cell: NotedCell | undefined, at: number): Span | undefined =>
  cell?.spans.find((s) => s.from <= at && at <= s.to);

const stateOf = (edits: CellEditing, store: WorkbookDocumentStore): NotedState | undefined => {
  const state = states.get(edits);
  return state?.store === store ? state : undefined;
};

/** Whether an entry can have a note: text to keep starts with an apostrophe, and has none. */
const canNote = ({ text, entry }: WrittenEntry): boolean =>
  entry.value.type === 'string' &&
  !text.startsWith("'") &&
  text.length <= MAX_ENTRY_LENGTH &&
  /\d/.test(text);

/**
 * What a field holds before the edit: the number format of the cell says it. A General cell takes
 * the field of the cell above it, or above the pasted block (`top`), when that cell holds a number
 * or a noted entry, so a record below a list counts too. Null for the Text format and for a
 * General cell with no such cell above. The cell above a column is read once.
 */
function fieldsOf(
  { pkg, index }: Opened,
  { partName, top, locale }: WrittenEntries,
  state: NotedState
): (at: GridPoint) => EntryKind | null {
  const code = (at: GridPoint) => formatCodeOf(resolvedFormatAt(pkg, index, partName, at), locale);
  const aboveColumn = (col: number): EntryKind | null => {
    if (top === 0) return null;
    const above = { row: top - 1, col };
    const format = code(above);
    const shows = formatField(format);
    const field = shows === 'general' ? null : shows;
    const noted = spanAt(state.cells.get(keyOf(partName, above)), state.at);
    if (noted) return format === TEXT_FORMAT ? null : (field ?? noted.note.field);
    const content = cellContent(pkg, index, partName, above, locale);
    const { formatCode } = resolvedFormatAt(pkg, index, partName, above);
    const read = readCellEntry(content, locale, { date1904: index.date1904, formatCode });
    return read.value.type === 'number' ? (field ?? 'number') : null;
  };
  const columns = new Map<number, EntryKind | null>();
  return (at) => {
    const own = formatField(code(at));
    if (own !== 'general') return own;
    let field = columns.get(at.col);
    if (field === undefined) columns.set(at.col, (field = aboveColumn(at.col)));
    return field;
  };
}

/**
 * Whether a cell stores `text`, by its edit text in the locale that read the entry. Text that a
 * later number format reads as a value has a leading apostrophe there, and the value has none.
 */
function holds(
  { pkg, index }: Opened,
  partName: string,
  at: GridPoint,
  { text, locale }: Omit<Note, 'field'>
): boolean {
  const content = cellContent(pkg, index, partName, at, locale);
  return content === text || content === `'${text}`;
}

/** The cells of an edit that get a note, in its order: one more than the editor keeps at most. */
function notesOf(
  state: NotedState,
  from: Opened,
  written: WrittenEntries
): { readonly at: GridPoint; readonly note: Note }[] {
  const { partName, locale } = written;
  const fieldAt = fieldsOf(from, written, state);
  const found: { at: GridPoint; note: Note }[] = [];
  for (const entry of written.entries) {
    if (found.length > MAX_NOTED) break;
    if (!canNote(entry)) continue;
    const field = fieldAt(entry.at);
    if (!field || !shapeOf(entry.text, field)) continue;
    const { at, text } = entry;
    // A connected edit can also send text that the cell holds already. It changes nothing there.
    if (holds(from, partName, at, { text, locale })) continue;
    found.push({ at, note: { text, field, locale } });
  }
  return found;
}

/**
 * Keep the entries of an edit of a sheet with its `ops`, until the store applies them. `top` is
 * the first row of the block.
 */
export function noteEntries(
  ops: readonly WorkbookOp[],
  partName: string | undefined,
  top: number,
  entries: readonly WrittenEntry[],
  locale: NumberLocale
): void {
  if (partName) waiting.set(ops, { partName, top, entries, locale });
}

/** Keep the entries of `ops` with `sent`, the ops that a connected session applies later. */
export function carryEntries(ops: readonly WorkbookOp[], sent: readonly object[]): void {
  const written = waiting.get(ops);
  if (written) waiting.set(sent, written);
}

/** Apply the ops of an edit to `store`, and follow its entries. */
export function transactEntries(
  edits: CellEditing,
  store: WorkbookDocumentStore,
  ops: readonly WorkbookOp[],
  options: TransactOptions,
  host?: Pick<EditingHost, 'publish'>
): TransactResult {
  const written = waiting.get(ops);
  let state = stateOf(edits, store);
  if (!state && written?.entries.some(canNote)) {
    const at = historyDepth(store).undo;
    state = {
      store,
      cells: new Map(),
      at,
      revision: store.revision,
      oldest: 0,
      change: null,
      edit: 0,
      lost: null,
      shown: null,
    };
    states.set(edits, state);
  }
  if (!state) return store.transact(ops, options);
  const { target } = edits;
  const change: Change = { from: target?.store === store ? target : null, written };
  state.change = change;
  const r = store.transact(ops, options);
  // No snapshot read the change: the store refused the edit, or it changes no cell.
  if (state.change === change) {
    state.change = null;
    if (r.ok && keepText(state, written)) host?.publish();
  }
  return r;
}

/** Follow an edit whose receipt says that it changed no cell of the workbook. */
export function noteUnchanged(
  edits: CellEditing,
  store: WorkbookDocumentStore,
  sent: readonly object[]
): void {
  const state = stateOf(edits, store);
  if (state) keepText(state, waiting.get(sent));
}

/** Undo or redo a step of `store`, and move to the notes of that step. */
export function stepEntries(
  edits: CellEditing,
  store: WorkbookDocumentStore,
  step: 'undo' | 'redo'
): TransactResult {
  const state = stateOf(edits, store);
  if (state) state.change = step;
  const r = step === 'undo' ? store.undo() : store.redo();
  // No snapshot read the step: the store refused it, or it changed no part.
  if (state?.change === step) {
    state.change = null;
    moved(state, !r.ok ? 0 : step === 'undo' ? -1 : 1);
  }
  return r;
}

/**
 * Move the workbook by `steps`. The store can drop its oldest steps with each edit and each step,
 * and all of them with a step that it cannot apply, so the oldest one follows from the position.
 */
function moved(state: NotedState, steps: -1 | 0 | 1): void {
  state.at += steps;
  state.revision = state.store.revision;
  state.oldest = state.at - historyDepth(state.store).undo;
  state.shown = null;
}

/**
 * Entries that leave the content of their cells: an apostrophe before the text that the cell
 * holds removes its note. No step of the history holds that decision, so the note goes from each
 * step that holds the text, and no undo or redo of another edit gives it back. True when a note
 * went.
 */
function keepText(state: NotedState, written: WrittenEntries | undefined): boolean {
  let changed = false;
  if (!written || state.cells.size === 0) return changed;
  for (const { at, text } of written.entries) {
    if (!text.startsWith("'")) continue;
    const key = keyOf(written.partName, at);
    const cell = state.cells.get(key);
    const span = spanAt(cell, state.at);
    if (!cell || !span) continue;
    cell.spans = cell.spans.filter((s) => s !== span);
    if (cell.spans.length === 0) state.cells.delete(key);
    changed = true;
  }
  if (changed) state.shown = null;
  return changed;
}

/** Drop the note of the steps `from` to `to`: one range covers all dropped notes. */
function lose(state: NotedState, from: number, to: number): void {
  const { lost } = state;
  state.lost = lost ? { from: Math.min(lost.from, from), to: Math.max(lost.to, to) } : { from, to };
}

/** Follow a new revision of the workbook, once, from the snapshot that it publishes. */
function follow(state: NotedState, opened: Opened): void {
  const { change } = state;
  if (!change) return;
  state.change = null;
  if (change === 'undo' || change === 'redo') return moved(state, change === 'undo' ? -1 : 1);
  const { from, written } = change;
  const before = state.at;
  // The fields are those of the workbook and of the step before the edit.
  const found = from && written ? notesOf(state, from, written) : [];
  moved(state, 1);
  const { at } = state;
  const wrote = new Map<string, string>();
  if (written && state.cells.size > 0)
    for (const w of written.entries) wrote.set(keyOf(written.partName, w.at), w.text);
  for (const [key, cell] of state.cells) {
    // The edit drops the redo steps, and no undo reaches a step that the history dropped.
    cell.spans = cell.spans.filter((s) => s.from <= before && s.to >= state.oldest);
    const span = spanAt(cell, before);
    if (span) {
      const { text } = span.note;
      // The same text with an apostrophe ends the note, and any other text changes the cell.
      const same = (wrote.get(key) ?? text) === text;
      const stays = same && holds(opened, cell.partName, cell.at, span.note);
      span.to = stays ? Infinity : before;
    }
    if (cell.spans.every((s) => s.to < state.oldest)) state.cells.delete(key);
  }
  // The dropped notes of a redo step go with it.
  if (state.lost && state.lost.from > before) state.lost = null;
  if (!written || found.length === 0) return;
  state.edit += 1;
  if (found.length > MAX_NOTED) lose(state, at, Infinity);
  for (const { at: point, note } of found.slice(0, MAX_NOTED)) {
    const key = keyOf(written.partName, point);
    const cell = state.cells.get(key) ?? { partName: written.partName, at: point, spans: [] };
    // The cells of the last edit are the last ones in the map.
    state.cells.delete(key);
    cell.spans.push({ from: at, to: Infinity, note, edit: state.edit });
    state.cells.set(key, cell);
  }
  // The cells that only an undo shows go first, then the ones that wait the longest.
  for (const live of [false, true])
    for (const [key, cell] of state.cells) {
      if (state.cells.size <= MAX_NOTED) return;
      if ((spanAt(cell, at) !== undefined) !== live) continue;
      state.cells.delete(key);
      for (const s of cell.spans) lose(state, s.from, s.to);
    }
}

/** The notice of the shown sheet, or null when no noted cell of it holds its text. */
export function textEntryNotice(
  edits: CellEditing,
  opened: (Pick<EditTarget, 'pkg' | 'index'> & { readonly store: WorkbookDocumentStore }) | null,
  partName: string | undefined,
  locale: NumberLocale
): TextEntryNotice | null {
  const state = states.get(edits);
  if (!state) return null;
  if (state.store !== opened?.store) {
    // Another workbook, or none: keep nothing of the store before it.
    states.delete(edits);
    return null;
  }
  follow(state, opened);
  if (!partName) return null;
  const { revision } = state.store;
  if (state.shown?.revision === revision && state.shown.partName === partName)
    return state.shown.notice;
  let first: { readonly at: GridPoint; readonly span: Span; readonly code: string } | undefined;
  let count = 0;
  // A span is a proof of the text at its steps. Only a change that did not go through this file
  // makes the cells differ from it.
  const proved = state.revision === revision;
  for (const cell of state.cells.values()) {
    if (cell.partName !== partName) continue;
    const span = spanAt(cell, state.at);
    if (!span || !(proved || holds(opened, partName, cell.at, span.note))) continue;
    const { pkg, index } = opened;
    const code = formatCodeOf(resolvedFormatAt(pkg, index, partName, cell.at), locale);
    // In a Text cell each entry stays text, so the advice of the notice cannot work there.
    if (code === TEXT_FORMAT) continue;
    count += 1;
    if (!first || span.edit > first.span.edit) first = { at: cell.at, span, code };
  }
  const notice = first
    ? {
        ref: formatCellRef(first.at),
        kind: kindOf(first.span.note, first.code),
        others: count - 1,
        atLeast: state.lost !== null && state.lost.from <= state.at && state.at <= state.lost.to,
        again: state.edit % 2 === 0,
      }
    : null;
  state.shown = { revision, partName, notice };
  return notice;
}

/** The value that the notice asks for, by the format that the cell has now. */
function kindOf({ text, field }: Note, code: string): EntryKind {
  const own = formatField(code);
  const now = own === null || own === 'general' ? field : own;
  return shapeOf(text, now) ?? now;
}

/** The words of each kind, and its example when each locale reads it: ISO 8601, or a clock. */
const WORDS = {
  number: { text: 'status.textEntry.number', brief: 'status.textEntry.numberShort' },
  // A percent cell stores a plain number as it is, so `12` shows as 1200%.
  percent: { text: 'status.textEntry.number', brief: 'status.textEntry.numberShort' },
  date: { text: 'status.textEntry.date', brief: 'status.textEntry.dateShort', like: '2026-12-31' },
  time: { text: 'status.textEntry.time', brief: 'status.textEntry.timeShort', like: '18:30' },
  // `18:30` is 18 hours, so a cell that shows only minutes and seconds needs the hours too.
  minutes: { text: 'status.textEntry.time', brief: 'status.textEntry.timeShort', like: '0:18:30' },
} as const satisfies Record<EntryKind, { text: string; brief: string; like?: string }>;

/** The full and the brief text of the notice. Both tell the problem and the count of the others. */
export function textEntryNoticeText(
  { ref, kind, others, atLeast, again }: TextEntryNotice,
  t: EditorTranslate,
  locale: NumberLocale
): { readonly text: string; readonly brief: string } {
  const words: { text: string; brief: string; like?: string } = WORDS[kind];
  const example =
    words.like ??
    (kind === 'percent'
      ? `12${locale.decimal}5%`
      : `${groupDigits(1234, locale)}${locale.decimal}56`);
  const more =
    others > 0
      ? ` ${t(atLeast ? 'status.textEntry.moreAtLeast' : 'status.textEntry.more', { count: others })}`
      : '';
  return {
    text: `${t(words.text, { ref, example })}${more}${again ? REANNOUNCE : ''}`,
    brief: `${t(words.brief, { ref })}${more}`,
  };
}
