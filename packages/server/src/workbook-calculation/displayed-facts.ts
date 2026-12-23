/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The facts of the styles and the sheets that decide a displayed number (displayed-precision.ts).
//
// Each read is a generator with one step for each node, so the caller charges the job, yields and
// stops. The facts of a list belong to its element. An edit never changes an element: it makes a
// new one on the changed path. So a list with the same identity has the same facts, and an edit of
// a value reads only the few children of its sheet again. A stopped read keeps no partial fact.
//
// The width of a column. `x:col/@width` (CT_Col, ECMA-376 Part 1, 18.3.1.13) counts maximum digit
// widths of the default font and includes 5 pixels of padding. A digit is at least one pixel wide,
// so the padding is at most 5 digits: a column of width w holds w - 5 digits in each pixel
// density. `x:sheetFormatPr/@baseColWidth` (CT_SheetFormatPr, 18.3.1.81) has no padding in it. A
// formatted number that does not fit shows no digits (the five number signs of the `0.00` format
// in fixtures/text-layout.pdf), so a cell without proven space has no displayed value here.
import {
  attr,
  child,
  intAttr,
  MAX_COLS,
  NS,
  rangeBounds,
  themeRoot,
  xmlPartOf,
  type Element,
} from '@xlsx-editor.dev/core/store';
import { boxIndex, MAX_SHEET_BOXES, type BoxIndex } from '../workbook-source/box-index';
import { xsdBoolean, type SnapshotState } from '../workbook-source/snapshot';
import type { CellArea } from '../formula-engine/source';
import { GraphStopped } from './budget';

/** The cells of a sheet that show their numbers, as far as the sheet decides it. */
export interface ShownCells {
  /** Whether the sheet shows a cell and a line of `sizePt` in its row, `el` (CT_Row, 18.3.1.73). */
  shows(row: number, col: number, el: Element | undefined, sizePt: number): boolean;
  /** The digits of the default font that fit the column. */
  digits(col: number): number;
  /** `x:sheetView/@showZeros` (CT_SheetView, 18.3.1.87). */
  readonly zeros: boolean;
}

export interface DisplayFacts {
  /** The number format of each cell comes from its x:xf alone. */
  readonly settled: boolean;
  /** By sheet ordinal. Undefined when the sheet has no single or no verified view. */
  readonly sheets: readonly (ShownCells | undefined)[];
}

type Step<T> = Generator<undefined, T>;
interface Found {
  readonly el: Element;
  readonly direct: boolean;
}
interface SheetPart {
  readonly settled: boolean;
  readonly shown: ShownCells | undefined;
}

// Core indexes the lists of a styles part in one step (`styleLists`). These limits bound that
// step. A larger part stops the run before it, by the length of the list alone.
export const MAX_STYLE_RECORDS = 65_536;
export const MAX_NUMBER_FORMATS = 16_384;

// Core also reads the content of an entry in one step (`cellFormat`), and again for each x:xf that
// names it. These limits bound that step. The size of an entry counts the attributes and the
// child nodes that core reads, and each 256 characters of an attribute value. The members of the
// schema need less: x:font (CT_Font, 18.8.22) has 15 kinds of children, x:border (CT_Border,
// 18.8.4) has 9, and core reads 16 stops of x:gradientFill (CT_GradientFill, 18.8.24).
export const MAX_ENTRY_SIZE = 128;
/** The same for a:clrScheme (20.1.6.2) and a:fontScheme (20.1.4.1.18), with a font per script. */
export const MAX_THEME_SIZE = 1024;

/** The padding of a column width in digits: 5 pixels of at least one pixel for each digit. */
const PADDING = 5;
/** Lists that give a cell its number format and the workbook its default font. */
const STYLE_LISTS = new Set([
  'numFmts',
  'fonts',
  'cellStyleXfs',
  'cellXfs',
  'cellStyles',
  'dxfs',
  'fills',
  'borders',
  'colors',
]);
/**
 * The levels of children that core reads below an entry of each list. It never reads x:extLst of
 * an x:xf (CT_Xf, 18.8.45), so its content does not count.
 */
const READ_LEVELS: ReadonlyMap<string, number> = new Map([
  ['numFmts', 0],
  ['cellStyles', 0],
  ['indexedColors', 0],
  ['fonts', 1],
  ['cellStyleXfs', 1],
  ['cellXfs', 1],
  ['borders', 2],
  ['fills', 3],
]);
const SHEET_LISTS = new Set([
  'sheetViews',
  'sheetFormatPr',
  'cols',
  'mergeCells',
  'conditionalFormatting',
  'extLst',
]);
/** The members of a differential format (CT_Dxf, 18.8.14) that change the digits or their space. */
const OVERRIDES = new Set(['numFmt', 'sz', 'name', 'scheme', 'alignment']);

const within = (n: number | undefined, low: number, high: number): n is number =>
  n !== undefined && n >= low && n <= high;

/** An `xsd:double` of a plain decimal form, or undefined. */
function decimal(raw: string | undefined): number | undefined {
  if (raw === undefined || raw.length > 32 || !/^\d+(?:\.\d+)?$/.test(raw)) return undefined;
  return Number(raw);
}

/** A data bar or an icon set (CT_DataBar, 18.3.1.28 and CT_IconSet, 18.3.1.49) with no number. */
const hidesNumber = (el: Element) =>
  (el.local === 'dataBar' || el.local === 'iconSet') &&
  xsdBoolean(attr(el, 'showValue') ?? '1') !== true;

/** Whether no element below this one, in any namespace, changes or hides a number of a cell. */
function* withoutOverrides(root: Element): Step<boolean> {
  const stack: Element[] = [root];
  while (stack.length > 0)
    for (const n of stack.pop()!.children) {
      yield undefined;
      if (n.type !== 'element') continue;
      if (OVERRIDES.has(n.local) || hidesNumber(n)) return false;
      stack.push(n);
    }
  return true;
}

/** Whether a list of the styles part has only direct entries with one meaning. */
function* cleanStyles(list: Element): Step<boolean> {
  for (const n of list.children) {
    yield undefined;
    if (n.type === 'element' && n.ns !== NS.x) return false;
  }
  if (list.local === 'numFmts') return yield* uniqueIds(list);
  return list.local !== 'dxfs' || (yield* withoutOverrides(list));
}

/** The one direct list of a name with only direct entries, null for none, undefined if unclear. */
function* onlyList(found: readonly Found[], name: string): Step<Element | null | undefined> {
  let list: Element | null = null;
  for (const { el, direct } of found) {
    yield undefined;
    if (el.local !== name) continue;
    if (list || !direct) return undefined;
    list = el;
  }
  for (const n of list?.children ?? []) {
    yield undefined;
    if (n.type === 'element' && n.ns !== NS.x) return undefined;
  }
  return list;
}

function* columnsOf(
  cols: Element | null,
  format: Element | null
): Step<((col: number) => number) | undefined> {
  // The width of a column with no width of its own. The base width defaults to 8 characters.
  const rawDefault = attr(format ?? undefined, 'defaultColWidth');
  const rawBase = attr(format ?? undefined, 'baseColWidth');
  const base = rawBase === undefined ? 8 : intAttr(format ?? undefined, 'baseColWidth');
  const wide = rawDefault === undefined ? base : decimal(rawDefault);
  if (!within(wide, 0, 255)) return undefined;
  const usual = rawDefault === undefined ? wide : wide - PADDING;
  const first: number[] = [];
  const last: number[] = [];
  const digits: number[] = [];
  for (const el of cols?.children ?? []) {
    yield undefined;
    if (el.type !== 'element') continue;
    const min = intAttr(el, 'min');
    const max = intAttr(el, 'max');
    const raw = attr(el, 'width');
    const width = decimal(raw);
    const hidden = xsdBoolean(attr(el, 'hidden') ?? '0');
    // Two entries of one column, or entries out of order, give no single width.
    if (
      el.local !== 'col' ||
      !within(min, (last.at(-1) ?? 0) + 1, MAX_COLS) ||
      !within(max, min, MAX_COLS) ||
      (raw !== undefined && !within(width, 0, 255)) ||
      hidden === null
    )
      return undefined;
    first.push(min);
    last.push(max);
    digits.push(hidden ? 0 : width === undefined ? usual : width - PADDING);
  }
  return (col) => {
    let lo = 0;
    let hi = last.length;
    while (lo < hi) {
      const mid = (lo + hi) >>> 1;
      if (last[mid]! < col + 1) lo = mid + 1;
      else hi = mid;
    }
    return lo < last.length && first[lo]! <= col + 1 ? digits[lo]! : usual;
  };
}

/** The merged ranges, or undefined when there are too many or one is unclear. */
function* mergesOf(list: Element | null): Step<BoxIndex<CellArea> | undefined> {
  const boxes: CellArea[] = [];
  for (const el of list?.children ?? []) {
    yield undefined;
    if (el.type !== 'element') continue;
    const box = rangeBounds(attr(el, 'ref') ?? '');
    if (el.local !== 'mergeCell' || !box || boxes.length === MAX_SHEET_BOXES) return undefined;
    boxes.push({ top: box[0], left: box[1], bottom: box[2], right: box[3] });
  }
  return boxIndex(boxes, { visits: 0 });
}

function* shownCells(found: readonly Found[]): Step<ShownCells | undefined> {
  const views = yield* onlyList(found, 'sheetViews');
  const format = yield* onlyList(found, 'sheetFormatPr');
  const cols = yield* onlyList(found, 'cols');
  const merges = yield* onlyList(found, 'mergeCells');
  if (views === undefined || format === undefined || cols === undefined || merges === undefined)
    return undefined;
  let zeros = true;
  for (const el of views?.children ?? []) {
    yield undefined;
    if (el.type !== 'element' || el.local !== 'sheetView') continue;
    if (xsdBoolean(attr(el, 'showFormulas') ?? '0') !== false) return undefined;
    if (xsdBoolean(attr(el, 'showZeros') ?? '1') !== true) zeros = false;
  }
  // Rows without x:row/@ht can have a set height, or can be hidden (18.3.1.81).
  const rows = format ?? undefined;
  const custom = xsdBoolean(attr(rows, 'customHeight') ?? '0');
  const height = custom ? decimal(attr(rows, 'defaultRowHeight')) : Infinity;
  if (custom === null || height === undefined) return undefined;
  if (xsdBoolean(attr(rows, 'zeroHeight') ?? '0') !== false) return undefined;
  const digits = yield* columnsOf(cols, format);
  const merged = yield* mergesOf(merges);
  if (!digits || !merged) return undefined;
  // The height of a row, or 0 when it is hidden or unclear. Each row element is read once: many
  // cells can share one row with many attributes.
  const heights = new WeakMap<Element, number>();
  const heightOf = (el: Element) => {
    const raw = attr(el, 'ht');
    const visible = xsdBoolean(attr(el, 'hidden') ?? '0') === false;
    const own = !visible ? 0 : raw === undefined ? height : (decimal(raw) ?? 0);
    heights.set(el, own);
    return own;
  };
  return {
    digits,
    zeros,
    shows(row, col, el, sizePt) {
      if ((el ? (heights.get(el) ?? heightOf(el)) : height) < sizePt) return false;
      // The content of a merged range is in its top left cell (CT_MergeCells, 18.3.1.55).
      const box = merged.at(row, col);
      return !box || (box.top === row && box.left === col);
    },
  };
}

/** Whether each number format of `x:numFmts` (CT_NumFmts, 18.8.31) has an id of its own. */
function* uniqueIds(list: Element): Step<boolean> {
  const ids = new Set<number>();
  for (const el of list.children) {
    yield undefined;
    if (el.type !== 'element') continue;
    const id = intAttr(el, 'numFmtId');
    if (id === undefined || ids.has(id)) return false;
    ids.add(id);
  }
  return true;
}

/** Stop before core indexes a list that is too long. The length alone decides it. */
function bound(list: Element) {
  const limit = list.local === 'numFmts' ? MAX_NUMBER_FORMATS : MAX_STYLE_RECORDS;
  if (list.children.length > limit) throw new GraphStopped('visits');
}

/** Stop before core reads an element that is too large, down to `levels` of its children. */
function* boundSize(root: Element, levels: number, limit: number): Step<void> {
  let size = 0;
  const add = (n: number) => {
    size += n;
    if (size > limit) throw new GraphStopped('visits');
  };
  let level: readonly Element[] = [root];
  for (let left = levels; level.length > 0; left -= 1) {
    const below: Element[] = [];
    for (const el of level) {
      yield undefined;
      // Each length is checked before its loop, so a step is never longer than the limit.
      add(el.attrs.length);
      for (const { value } of el.attrs) add(value.length >>> 8);
      if (left === 0) continue;
      add(el.children.length);
      for (const n of el.children) if (n.type === 'element') below.push(n);
    }
    level = below;
  }
}

/** The parts of a theme (CT_OfficeStyleSheet, 20.1.6.9) that core reads for a font or a color. */
function* boundTheme(theme: Element): Step<void> {
  yield* boundSize(theme, 1, MAX_THEME_SIZE);
  const elements = child(theme, 'a:themeElements');
  if (!elements) return;
  yield* boundSize(elements, 1, MAX_THEME_SIZE);
  for (const name of ['a:clrScheme', 'a:fontScheme']) {
    const scheme = child(elements, name);
    if (scheme) yield* boundSize(scheme, 2, MAX_THEME_SIZE);
  }
}

/** The facts that one owner keeps between the revisions of its workbook. */
export class DisplayReader {
  // Each key is an immutable element. A dropped revision and its facts leave together.
  readonly #foreign = new WeakMap<Element, readonly Found[]>();
  readonly #styles = new WeakMap<Element, boolean>();
  readonly #sheets = new WeakMap<Element, SheetPart>();
  readonly #lists = new WeakMap<Element, boolean>();
  /** The lists and the themes that core can read in short steps. */
  readonly #bounded = new WeakSet<Element>();
  /** The lists of the last read of each sheet, compared by identity, and their view. */
  readonly #last: { lists: readonly Element[]; shown: ShownCells | undefined }[] = [];

  /**
   * The elements of the named kinds that a reader can see below a root: the direct ones, and the
   * ones in markup compatibility content (ECMA-376 Part 3, 7.5 and 9.3).
   */
  *#find(root: Element, names: ReadonlySet<string>): Step<Found[]> {
    const found: Found[] = [];
    for (const n of root.children) {
      yield undefined;
      if (n.type !== 'element') continue;
      if (n.ns === NS.x) {
        if (names.has(n.local)) found.push({ el: n, direct: true });
        continue;
      }
      let inside = this.#foreign.get(n);
      if (!inside) {
        inside = yield* foreign(n);
        this.#foreign.set(n, inside);
      }
      for (const entry of inside) {
        yield undefined;
        if (names.has(entry.el.local)) found.push(entry);
      }
    }
    return found;
  }

  /** A fact of the content of one list, read once for each element. */
  *#once(list: Element, read: (list: Element) => Step<boolean>): Step<boolean> {
    const known = this.#lists.get(list);
    if (known !== undefined) return known;
    const fact = yield* read(list);
    this.#lists.set(list, fact);
    return fact;
  }

  /** Bound each entry of a list that core reads, once for each list. */
  *#boundEntries(list: Element): Step<void> {
    const levels = READ_LEVELS.get(list.local);
    if (levels === undefined || this.#bounded.has(list)) return;
    for (const n of list.children) {
      yield undefined;
      if (n.type === 'element' && n.ns === NS.x) yield* boundSize(n, levels, MAX_ENTRY_SIZE);
    }
    this.#bounded.add(list);
  }

  *#stylesOf(root: Element): Step<boolean> {
    const known = this.#styles.get(root);
    if (known !== undefined) return known;
    const found = yield* this.#find(root, STYLE_LISTS);
    // Core reads the direct lists, also when the facts below do not settle the formats.
    const direct: Element[] = [];
    for (const entry of found) {
      const { el } = entry;
      yield undefined;
      bound(el);
      if (entry.direct) direct.push(el);
      if (el.local !== 'colors') continue;
      for (const n of el.children) {
        yield undefined;
        if (n.type !== 'element') continue;
        bound(n);
        if (entry.direct) direct.push(n);
      }
    }
    for (const list of direct) yield* this.#boundEntries(list);
    const seen = new Set<string>();
    let settled = true;
    for (const { el, direct } of found) {
      yield undefined;
      // These do not change a number, its format or its font.
      if (el.local === 'fills' || el.local === 'borders' || el.local === 'colors') continue;
      settled &&= direct && !seen.has(el.local) && (yield* this.#once(el, cleanStyles));
      seen.add(el.local);
    }
    this.#styles.set(root, settled);
    return settled;
  }

  *#sheet(root: Element, ordinal: number): Step<SheetPart> {
    const known = this.#sheets.get(root);
    if (known) return known;
    const found = yield* this.#find(root, SHEET_LISTS);
    let settled = true;
    const lists: Element[] = [];
    for (const { el } of found) {
      yield undefined;
      // A rule in x:extLst (CT_ExtensionList, 18.2.10) carries its own differential format.
      if (el.local === 'extLst' || el.local === 'conditionalFormatting')
        settled = (yield* this.#once(el, withoutOverrides)) && settled;
      else lists.push(el);
    }
    const prior = this.#last[ordinal];
    let shown = prior?.shown;
    if (prior?.lists.length !== lists.length || lists.some((el, i) => el !== prior.lists[i])) {
      shown = yield* shownCells(found);
      this.#last[ordinal] = { lists, shown };
    }
    const part = { settled, shown };
    this.#sheets.set(root, part);
    return part;
  }

  *read(state: SnapshotState): Step<DisplayFacts> {
    const styles = xmlPartOf(state.pkg, state.book.stylesPart)?.root;
    let settled = !styles || (yield* this.#stylesOf(styles));
    const theme = themeRoot(state.pkg, state.book);
    if (theme && !this.#bounded.has(theme)) {
      yield* boundTheme(theme);
      this.#bounded.add(theme);
    }
    const sheets: (ShownCells | undefined)[] = [];
    for (const { index, partName, state: visibility } of state.book.sheets) {
      yield undefined;
      const root = xmlPartOf(state.pkg, partName)?.root;
      const part = root ? yield* this.#sheet(root, index) : undefined;
      if (part && !part.settled) settled = false;
      // A hidden sheet (CT_Sheet, 18.2.19) shows no cell.
      sheets.push(visibility === 'visible' ? part?.shown : undefined);
    }
    return { settled, sheets };
  }
}

function* foreign(root: Element): Step<Found[]> {
  const found: Found[] = [];
  const stack: Element[] = [root];
  while (stack.length > 0)
    for (const n of stack.pop()!.children) {
      yield undefined;
      if (n.type !== 'element') continue;
      if (n.ns !== NS.x) stack.push(n);
      else if (STYLE_LISTS.has(n.local) || SHEET_LISTS.has(n.local))
        found.push({ el: n, direct: false });
    }
  return found;
}
