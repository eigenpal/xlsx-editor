/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The check of a host answer before a sync uses it. The protocol is transport-shaped
// (`core/src/automation/protocol.ts`): a worker port or a network boundary can sit between the
// runtime and the host. A result goes to the proxy of the operation at the same position, so a
// result at the wrong position fills the wrong proxy, and a later write through that proxy goes
// to the wrong worksheet. The sync refuses an answer that does not fit its operations, and uses
// none of it.
//
// SHAPE. One result for each operation, each `ok` and of the kind that its operation gives. A
// range read names the cells of its operation and a worksheet, and gives a dense grid of exactly
// those cells: each a cell value (a finite number, a string, or a boolean) or a format code (a
// string). The revision is a whole number, no lower than the revision that the context last
// read. `changed` is a boolean: true only for a batch with a write, and then the revision moved
// on. A refusal names one error with a code and a message, marks every other operation
// `skipped`, changed nothing, and has a revision no lower than the one that the context read.
//
// WORKSHEET IDENTITY. Each worksheet answer and each worksheet list gives true pairs of an id and
// a name, wherever it stands in the answer. The check first takes the pairs of the whole answer,
// then tests each claim of each result against them and against the pairs of earlier answers of
// the context, so the order of the results does not decide it:
//
// - A name selector matches as the host matches it: the exact name, else the one name without
//   letter case (`sheetNameKey`, the fold of the store). The host counts entries, and two
//   distinct names are two entries, also when they name one worksheet part. A match without
//   letter case does not fit when a pair names a worksheet with the exact name or another name
//   with the same fold, or when the list shows other than one such entry. A null answer does not
//   fit when the list shows the one entry that the host finds by that name. A pair shows that a
//   worksheet exists but cannot show that a name is ambiguous, so when one known name could be
//   the answer and the context has no list, the runtime asks for the list once, as proof. Two
//   names of the folded name, and none of the exact name, prove the null with no list. One
//   selector gets one answer, also in a later sync: with a list, the list decides each lookup;
//   before a list, a name, exactly as asked, that found no worksheet finds none later. The first
//   list decides those names and they are forgotten; at `MAX_PENDING_NULLS` of them the runtime
//   asks for the list.
// - An id selector comes only from a checked answer, so the context knows that id. The name of
//   its answer is a known name of that id. Two `x:sheet` entries can name one worksheet part, so
//   a read by id can name an entry that the context has not seen. Such a name does not fit when
//   a pair gives it to another id. When no pair names it at all, the runtime asks the host for
//   the worksheet list once, as proof, before it uses the answer.
// - The active worksheet is one worksheet for the context, and each list of the context is the
//   same list.
// - ECMA-376 Part 1, 18.2.19 (`x:sheet`, `CT_Sheet`) requires a unique sheet name. A workbook
//   that breaks the rule can give one name to two ids. The check takes that only from a list
//   that shows the name twice, and it cannot tell such worksheets apart by name.
//
// A server runtime has no other writer that renames, moves, adds, or removes a worksheet, or
// changes the active one, so these facts hold for the life of a context.
//
// WHAT THIS CANNOT SEE. An answer that fits but is not the answer to this batch, such as an
// earlier answer to the same operations at the same revision, is not detectable here. Nor is a
// refusal that says it changed nothing when the host did apply a write. The `batch.order` work
// check finds the first kind by the values that it gives.
//
// WORK. One pass over the results, and for a range read one pass over its cells: at most the
// cells that the batch reads. Each spelling of a name is folded once for each answer, and each
// read address is split once for each answer, as the host makes each address text and looks up
// each spelling once for each batch. The names of an answer are indexed by fold once, the list
// is indexed once for each context with its entry counts by name and by fold, and a search for
// names of one fold ends at two. A later list that equals the first one is that list. At the end
// of a run the context forgets its facts, so a proxy that outlives the run holds none.

import type {
  AutomationBatchResponse,
  AutomationOperation,
  AutomationWorksheetSelector,
} from '@xlsx-editor.dev/core/automation';
import { sheetNameKey } from '@xlsx-editor.dev/core/store';

/** An id and a name of one worksheet. */
type Pair = readonly [id: string, name: string];

/** What the checked answers of a context said about its worksheets. */
export interface KnownWorksheets {
  /** The names of each worksheet id. */
  readonly names: Map<string, Set<string>>;
  /** The ids of each worksheet name. */
  readonly ids: Map<string, Set<string>>;
  /** The names of each folded name. */
  readonly keys: Map<string, Set<string>>;
  /** The active worksheet, once an answer named it. */
  active?: { readonly id?: string; readonly name: string };
  /** The worksheet list, once an answer gave it. */
  list?: readonly Pair[];
  /** The index of `list`, made once. */
  listIndex?: ListIndex;
  /** The lookup names, exactly as asked, that an answer found no worksheet for. */
  readonly nulls: Set<string>;
}

/**
 * The names of each id in a list, how many entries the list has of each name, and how many of
 * each folded name: each made in one pass over the list.
 */
interface ListIndex {
  readonly pairs: Map<string, Set<string>>;
  readonly counts: Map<string, number>;
  readonly folded: Map<string, number>;
}

function indexOf(list: readonly Pair[], fold: (name: string) => string): ListIndex {
  const pairs = new Map<string, Set<string>>();
  const counts = new Map<string, number>();
  const folded = new Map<string, number>();
  for (const [id, name] of list) {
    add(pairs, id, name);
    counts.set(name, (counts.get(name) ?? 0) + 1);
    const key = fold(name);
    folded.set(key, (folded.get(key) ?? 0) + 1);
  }
  return { pairs, counts, folded };
}

/**
 * The most lookup names that found no worksheet a context keeps before a worksheet list decides
 * them. At the cap, the runtime asks for the list, which decides each one, and forgets them.
 */
export const MAX_PENDING_NULLS = 256;

export function knownWorksheets(): KnownWorksheets {
  return { names: new Map(), ids: new Map(), keys: new Map(), nulls: new Set() };
}

/** Forget what a context knew: its run ended, and a proxy that outlives it keeps no facts. */
export function forgetWorksheets(known: KnownWorksheets): void {
  known.names.clear();
  known.ids.clear();
  known.keys.clear();
  known.nulls.clear();
  delete known.active;
  delete known.list;
  delete known.listIndex;
}

/** The verdict on an answer: it fits, it does not, or a worksheet list must prove a name. */
export type AnswerVerdict = 'fits' | 'mismatch' | 'needs-list';

/** A cell reference with optional `$` marks, as the host reads one. */
const CELL = /^\$?([A-Za-z]{1,3})\$?([0-9]{1,8})$/;

/** A quoted sheet name with `''` for a quote, then `!`. Each step is linear. */
const QUOTED = /^'((?:[^']|'')*)'!/;

/** The rows, columns, and corners of `A1` or `A1:B2`, or undefined for another form. */
function shapeOf(address: string): { rows: number; cols: number; key: string } | undefined {
  const parts = address.split(':');
  if (parts.length > 2) return undefined;
  const cells = parts.map((part) => CELL.exec(part));
  if (cells.some((cell) => !cell)) return undefined;
  const points = cells.map((cell) => ({
    row: Number(cell![2]),
    col: [...cell![1]!.toUpperCase()].reduce((n, letter) => n * 26 + letter.charCodeAt(0) - 64, 0),
  }));
  const a = points[0]!;
  const b = points[1] ?? a;
  const top = Math.min(a.row, b.row);
  const left = Math.min(a.col, b.col);
  const bottom = Math.max(a.row, b.row);
  const right = Math.max(a.col, b.col);
  return {
    rows: bottom - top + 1,
    cols: right - left + 1,
    key: `${top},${left},${bottom},${right}`,
  };
}

/**
 * The worksheet name and the cell key of a read address: `Data!A1:B2` or `'My Sheet'!A1`, with
 * `''` for a quote in a quoted name. Undefined with no worksheet name.
 */
function splitAddress(address: string): { sheet: string; cells: string } | undefined {
  if (address.startsWith("'")) {
    const quoted = QUOTED.exec(address);
    if (!quoted) return undefined;
    const shape = shapeOf(address.slice(quoted[0].length));
    return shape && { sheet: quoted[1]!.replaceAll("''", "'"), cells: shape.key };
  }
  const bang = address.indexOf('!');
  const shape = bang > 0 ? shapeOf(address.slice(bang + 1)) : undefined;
  return shape && { sheet: address.slice(0, bang), cells: shape.key };
}

/** Whether `value` is a dense grid of `rows` rows of `cols` items that each pass `item`. */
function fits(value: unknown, rows: number, cols: number, item: (cell: unknown) => boolean) {
  if (!Array.isArray(value) || value.length !== rows) return false;
  for (let r = 0; r < rows; r += 1) {
    const row: unknown = value[r];
    if (!Array.isArray(row) || row.length !== cols) return false;
    for (let c = 0; c < cols; c += 1) if (!(c in row) || !item(row[c])) return false;
  }
  return true;
}

const isCellValue = (cell: unknown): boolean =>
  typeof cell === 'string' ||
  typeof cell === 'boolean' ||
  (typeof cell === 'number' && Number.isFinite(cell));

const isFormatCode = (cell: unknown): boolean => typeof cell === 'string';

function worksheetOf(value: unknown): Pair | undefined {
  if (typeof value !== 'object' || value === null) return undefined;
  const { id, name } = value as { id?: unknown; name?: unknown };
  return typeof id === 'string' && typeof name === 'string' ? [id, name] : undefined;
}

/** The pairs of a worksheet list, or undefined when it is not one. */
export function worksheetListOf(value: unknown): Pair[] | undefined {
  if (!Array.isArray(value)) return undefined;
  const pairs: Pair[] = [];
  for (let at = 0; at < value.length; at += 1) {
    const pair = worksheetOf(value[at]);
    if (!pair) return undefined;
    pairs.push(pair);
  }
  return pairs;
}

function add<K, V>(map: Map<K, Set<V>>, key: K, value: V): void {
  const set = map.get(key);
  if (set) set.add(value);
  else map.set(key, new Set([value]));
}

/** One claim of a result: the worksheet that answered a selector, or `null` for none. */
interface Claim {
  readonly selector: AutomationWorksheetSelector;
  readonly name: string | null;
  readonly id?: string;
}

/** The pairs of one answer over those that the context knows, with the work of one answer. */
class Facts {
  readonly #known: KnownWorksheets;
  readonly names = new Map<string, Set<string>>();
  readonly ids = new Map<string, Set<string>>();
  readonly #folds = new Map<string, string>();
  readonly #splits = new Map<string, ReturnType<typeof splitAddress>>();
  list: readonly Pair[] | undefined;
  #index: ListIndex | undefined;
  /** The names of the answer by folded name, made once after the answer gave its pairs. */
  #keys: Map<string, Set<string>> | undefined;
  /** The lookup names that this answer found no worksheet for. */
  readonly nulls = new Set<string>();

  constructor(known: KnownWorksheets) {
    this.#known = known;
    this.list = known.list;
  }

  /** `sheetNameKey` of `name`, once for each spelling in an answer. */
  fold(name: string): string {
    let key = this.#folds.get(name);
    if (key === undefined) this.#folds.set(name, (key = sheetNameKey(name)));
    return key;
  }

  split(address: string): ReturnType<typeof splitAddress> {
    if (!this.#splits.has(address)) this.#splits.set(address, splitAddress(address));
    return this.#splits.get(address);
  }

  add([id, name]: Pair): void {
    add(this.names, id, name);
    add(this.ids, name, id);
    this.#keys = undefined;
  }

  /** The names of the answer that fold to `key`: one pass over the answer for all lookups. */
  #answerNames(key: string): Iterable<string> {
    if (!this.#keys) {
      this.#keys = new Map();
      for (const name of this.ids.keys()) add(this.#keys, this.fold(name), name);
    }
    return this.#keys.get(key) ?? [];
  }

  /** Whether a lookup of `name`, exactly as asked, found no worksheet in an earlier answer. */
  knownNull(name: string): boolean {
    return this.#known.nulls.has(name);
  }

  /** The lookup names of earlier answers that found no worksheet, when the list is new. */
  nullsToRecheck(): Iterable<string> {
    return this.list && this.list !== this.#known.list ? this.#known.nulls : [];
  }

  /** Whether the lookup names that no list decided yet reach `MAX_PENDING_NULLS`. */
  pendingFull(): boolean {
    return !this.list && this.#known.nulls.size + this.nulls.size >= MAX_PENDING_NULLS;
  }

  /** Take a list; false when it differs from a list that the context or the answer has. */
  takeList(pairs: readonly Pair[]): boolean {
    const list = this.list;
    if (list) {
      // The same list again: keep the first one, its index, and its decisions.
      if (list.length !== pairs.length) return false;
      for (let at = 0; at < list.length; at += 1)
        if (list[at]![0] !== pairs[at]![0] || list[at]![1] !== pairs[at]![1]) return false;
      return true;
    }
    this.list = pairs;
    for (const pair of pairs) this.add(pair);
    return true;
  }

  knowsId(id: string): boolean {
    return this.names.has(id) || this.#known.names.has(id);
  }

  has(id: string, name: string): boolean {
    return (
      (this.names.get(id)?.has(name) ?? false) || (this.#known.names.get(id)?.has(name) ?? false)
    );
  }

  idsOf(name: string): Set<string> {
    const ids = new Set(this.#known.ids.get(name));
    for (const id of this.ids.get(name) ?? []) ids.add(id);
    return ids;
  }

  /**
   * Up to two distinct names, known or in the answer, that fold to the fold of `name`. Two names
   * are two entries, also of one worksheet part, so two end the search.
   */
  namesByKey(name: string): string[] {
    const key = this.fold(name);
    const found: string[] = [];
    for (const source of [this.#known.keys.get(key) ?? [], this.#answerNames(key)])
      for (const each of source) {
        if (!found.includes(each)) found.push(each);
        if (found.length === 2) return found;
      }
    return found;
  }

  /** The index of the list: the one of the context when the list is the same. */
  #listIndex(list: readonly Pair[]): ListIndex {
    if (list === this.#known.list && this.#known.listIndex) return this.#known.listIndex;
    return (this.#index ??= indexOf(list, (name) => this.fold(name)));
  }

  /** How many entries of the list have a name that folds to the fold of `name`. */
  entriesByKey(name: string): number {
    return this.list ? (this.#listIndex(this.list).folded.get(this.fold(name)) ?? 0) : 0;
  }

  /** How many times the list shows `name`, or 0 with no list. */
  listed(name: string): number {
    return this.list ? (this.#listIndex(this.list).counts.get(name) ?? 0) : 0;
  }

  /**
   * Whether each pair of the answer is in the list, when there is one. The pairs that the
   * context knew were checked against its list already, so only a new list checks them again.
   */
  inList(): boolean {
    const list = this.list;
    if (!list) return true;
    const { pairs } = this.#listIndex(list);
    const sources = list === this.#known.list ? [this.names] : [this.names, this.#known.names];
    for (const source of sources)
      for (const [id, names] of source)
        for (const name of names) if (!pairs.get(id)?.has(name)) return false;
    return true;
  }

  commit(active: { id?: string; name: string } | undefined): void {
    const known = this.#known;
    for (const [id, names] of this.names)
      for (const name of names) {
        add(known.names, id, name);
        add(known.ids, name, id);
        add(known.keys, this.fold(name), name);
      }
    if (this.list && this.list !== known.list) {
      known.list = this.list;
      known.listIndex = this.#listIndex(this.list);
    }
    if (active) known.active = active;
    // A list decides each lookup by itself, so the names that found no worksheet are kept only
    // until a list comes.
    if (known.list) known.nulls.clear();
    else for (const name of this.nulls) known.nulls.add(name);
  }

  get active(): { readonly id?: string; readonly name: string } | undefined {
    return this.#known.active;
  }
}

/** The claim of `value` for `operation`, false when its shape does not fit, null for none. */
function claimOf(
  operation: AutomationOperation,
  value: unknown,
  facts: Facts
): Claim | null | false {
  switch (operation.op) {
    case 'listWorksheets': {
      const pairs = worksheetListOf(value);
      return pairs !== undefined && facts.takeList(pairs) && null;
    }
    case 'getWorksheet': {
      if (value === null)
        return operation.orNull === true && 'name' in operation.sheet
          ? { selector: operation.sheet, name: null }
          : false;
      const pair = worksheetOf(value);
      if (!pair) return false;
      facts.add(pair);
      return { selector: operation.sheet, name: pair[1], id: pair[0] };
    }
    case 'writeValues':
      return value === null && null;
    case 'readRange': {
      if (typeof value !== 'object' || value === null) return false;
      const read = value as { address?: unknown; values?: unknown; numberFormat?: unknown };
      if (typeof read.address !== 'string') return false;
      const parts = facts.split(read.address);
      const asked = shapeOf(operation.address);
      if (!parts || !asked || parts.cells !== asked.key) return false;
      if (operation.values === true && !fits(read.values, asked.rows, asked.cols, isCellValue))
        return false;
      if (
        operation.numberFormat === true &&
        !fits(read.numberFormat, asked.rows, asked.cols, isFormatCode)
      )
        return false;
      return { selector: operation.sheet, name: parts.sheet };
    }
    default:
      return false;
  }
}

/** Whether the host finds a worksheet for the lookup name `asked`, by the list of `facts`. */
function foundByHost(facts: Facts, asked: string): boolean {
  const exact = facts.listed(asked);
  return exact === 1 || (exact === 0 && facts.entriesByKey(asked) === 1);
}

/** The verdict on the claims of one answer, against all the pairs that `facts` holds. */
function judge(claims: readonly Claim[], facts: Facts): AnswerVerdict {
  // A name with two ids breaks the unique-name rule: only a list that shows it twice gives it.
  for (const [name] of facts.ids)
    if (facts.idsOf(name).size > 1 && facts.listed(name) < 2) return 'mismatch';
  if (!facts.inList()) return 'mismatch';
  // A new list decides each null lookup of earlier answers.
  for (const asked of facts.nullsToRecheck()) if (foundByHost(facts, asked)) return 'mismatch';
  let active = facts.active;
  let needsList = false;
  const byName = new Map<string, Claim>();
  const byId = new Map<string, string>();
  for (const claim of claims) {
    const { selector, name, id } = claim;
    if ('id' in selector) {
      if (name === null || !facts.knowsId(selector.id)) return 'mismatch';
      if (id !== undefined && id !== selector.id) return 'mismatch';
      const earlier = byId.get(selector.id);
      if (earlier !== undefined && earlier !== name && !facts.has(selector.id, name))
        return 'mismatch';
      byId.set(selector.id, name);
      if (facts.has(selector.id, name)) continue;
      if (facts.idsOf(name).size > 0 || facts.list) return 'mismatch';
      needsList = true;
    } else if ('name' in selector) {
      const asked = selector.name;
      const earlier = byName.get(asked);
      if (earlier && (earlier.name !== name || (earlier.id ?? id) !== (id ?? earlier.id)))
        return 'mismatch';
      if (!earlier || (earlier.id === undefined && id !== undefined)) byName.set(asked, claim);
      if (name === null) {
        // The host finds the one entry of the exact name, else the one entry of the name
        // without letter case. A pair shows that a worksheet exists, not that it is the only
        // one: only the list counts the entries, so a known name asks for the list first. Two
        // worksheets of the folded name, and none of the exact name, already prove the null.
        if (facts.list) {
          if (foundByHost(facts, asked)) return 'mismatch';
          continue;
        }
        facts.nulls.add(asked);
        // Two names of the folded name are two entries, and none has the exact name.
        if (facts.idsOf(asked).size === 0) {
          const folded = facts.namesByKey(asked).length;
          if (folded === 0 || folded > 1) continue;
        }
        needsList = true;
        continue;
      }
      // With a list, the host finds a worksheet for this name; else no earlier answer found
      // none: the worksheets do not change.
      if (facts.list ? !foundByHost(facts, asked) : facts.knownNull(asked)) return 'mismatch';
      if (name === asked) continue;
      // A match without letter case: no worksheet has the exact name, and exactly one entry has
      // the folded name, the one of the answer: no other name, and one id for that name.
      if (facts.fold(name) !== facts.fold(asked) || facts.idsOf(asked).size > 0) return 'mismatch';
      if (facts.namesByKey(asked).some((each) => each !== name)) return 'mismatch';
      if (facts.idsOf(name).size > 1) return 'mismatch';
    } else {
      // The active worksheet: one for the context.
      if (name === null) return 'mismatch';
      if (active && active.name !== name) return 'mismatch';
      if (active?.id !== undefined && id !== undefined && active.id !== id) return 'mismatch';
      const activeId = id ?? active?.id;
      active = activeId === undefined ? { name } : { id: activeId, name };
    }
  }
  if (needsList || facts.pendingFull()) return 'needs-list';
  facts.commit(active);
  return 'fits';
}

/**
 * The verdict on an answer that says `ok`, by the rules above. `known` is the revision that the
 * context last read, and `worksheets` what its checked answers said; a fitting answer adds what
 * it says to `worksheets`. `proof` is a worksheet list that the runtime asked for after a
 * `needs-list` verdict on the same answer.
 */
export function judgeAnswer(
  operations: readonly AutomationOperation[],
  response: AutomationBatchResponse,
  known: number | undefined,
  worksheets: KnownWorksheets,
  proof?: readonly Pair[]
): AnswerVerdict {
  const results: unknown = response.results;
  if (!Array.isArray(results) || results.length !== operations.length) return 'mismatch';
  const revision: unknown = response.revision;
  if (!Number.isSafeInteger(revision) || (revision as number) < 0) return 'mismatch';
  if (known !== undefined && (revision as number) < known) return 'mismatch';
  // A batch with no write changes nothing; a change moves the revision on.
  const changed: unknown = response.changed;
  if (typeof changed !== 'boolean') return 'mismatch';
  if (changed && !operations.some((operation) => operation.op === 'writeValues')) return 'mismatch';
  if (changed && known !== undefined && (revision as number) <= known) return 'mismatch';
  const facts = new Facts(worksheets);
  if (proof && !facts.takeList(proof)) return 'mismatch';
  const claims: Claim[] = [];
  for (let at = 0; at < operations.length; at += 1) {
    const result: unknown = results[at];
    if (typeof result !== 'object' || result === null) return 'mismatch';
    if ((result as { status?: unknown }).status !== 'ok' || !('value' in result)) return 'mismatch';
    const claim = claimOf(operations[at]!, (result as { value: unknown }).value, facts);
    if (claim === false) return 'mismatch';
    if (claim) claims.push(claim);
  }
  const verdict = judge(claims, facts);
  return verdict === 'needs-list' && proof ? 'mismatch' : verdict;
}

/**
 * The position and error of the refused operation of an answer that says it is not `ok`, or
 * undefined when the answer is not one refusal that changed nothing: one error with a code and a
 * message, every other result `skipped`, `changed` false, and a whole revision no lower than
 * `known`, the revision that the context last read.
 */
export function refusalOf(
  operations: readonly AutomationOperation[],
  response: AutomationBatchResponse,
  known: number | undefined
): { at: number; error: { code: string; message: string; detail?: string } } | undefined {
  const results: unknown = response.results;
  if (response.ok !== false || response.changed !== false) return undefined;
  if (!Number.isSafeInteger(response.revision) || response.revision < 0) return undefined;
  if (known !== undefined && response.revision < known) return undefined;
  if (!Array.isArray(results) || results.length !== operations.length) return undefined;
  let found: { at: number; error: { code: string; message: string; detail?: string } } | undefined;
  for (let at = 0; at < results.length; at += 1) {
    const result: unknown = results[at];
    if (typeof result !== 'object' || result === null) return undefined;
    const status = (result as { status?: unknown }).status;
    if (status === 'skipped') continue;
    if (status !== 'error' || found) return undefined;
    const error: unknown = (result as { error?: unknown }).error;
    if (typeof error !== 'object' || error === null) return undefined;
    const { code, message, detail, cell } = error as {
      code?: unknown;
      message?: unknown;
      detail?: unknown;
      cell?: unknown;
    };
    if (typeof code !== 'string' || typeof message !== 'string') return undefined;
    if (detail !== undefined && typeof detail !== 'string') return undefined;
    if (cell !== undefined && typeof cell !== 'string') return undefined;
    found = { at, error: error as { code: string; message: string; detail?: string } };
  }
  return found;
}
