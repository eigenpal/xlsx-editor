// The stored preview of a Chart part (ECMA-376 Part 1, 14.2.1; change `workbook-diagrams`, task
// 1.3; design "Load, edit and save", step 2, and "Preview freshness and access"). The reader
// takes the points that the file stores and nothing else: it never evaluates a formula, never
// reads the cells that a formula names, and never follows `c:externalData`. So a preview is
// always `stored`, never current: an edit or a later check decides whether it is still valid.
//
// - The part root is `c:chartSpace` (`CT_ChartSpace`, 21.2.2.29), with `c:chart` (`CT_Chart`,
//   21.2.2.27) and its `c:plotArea` (`CT_PlotArea`, 21.2.2.145). Each chart group of the plot
//   area, such as `c:barChart` (21.2.2.16) or `c:lineChart` (21.2.2.97), holds `c:ser` elements:
//   `CT_ScatterSer`, `CT_AreaSer`, `CT_RadarSer`, `CT_BarSer`, `CT_LineSer`, `CT_PieSer`,
//   `CT_SurfaceSer`, or `CT_BubbleSer` (21.2.2.167 to 21.2.2.174).
// - A series has a name (`c:tx`, `CT_SerTx`, 21.2.2.215) and data sources: `c:cat` (21.2.2.24)
//   and `c:xVal` (21.2.2.234), each `CT_AxDataSource`, and `c:val` (21.2.2.224), `c:yVal`
//   (21.2.2.237), and `c:bubbleSize` (21.2.2.22), each `CT_NumDataSource`.
// - A source is a reference with a cache, or a literal. `c:numRef` (`CT_NumRef`, 21.2.2.123),
//   `c:strRef` (`CT_StrRef`, 21.2.2.201), and `c:multiLvlStrRef` (21.2.2.115) hold a formula
//   (`c:f`, 21.2.2.65) and an optional cache: `c:numCache` (`CT_NumData`, 21.2.2.120),
//   `c:strCache` (`CT_StrData`, 21.2.2.199), or `c:multiLvlStrCache` (21.2.2.114). `c:numLit`
//   (21.2.2.122) and `c:strLit` (21.2.2.200) hold the points themselves.
// - A cache holds `c:ptCount` (`CT_UnsignedInt`, 21.2.2.152) and `c:pt` elements: `CT_NumVal`
//   (21.2.2.150) or `CT_StrVal` (21.2.2.151), each with `@idx` and a required `c:v`: a numeric
//   value (21.2.2.222) or a text value (21.2.2.223), both `ST_Xstring` (22.9.2.19), so the reader
//   decodes their `_xHHHH_` escapes. The formula `c:f` (21.2.2.65) is `xsd:string`: the reader
//   keeps its text as stored and decodes nothing. The reader keeps the points sparse, by `@idx`:
//   an index with no `c:pt` is a gap, which is not a zero and not an empty text. `c:ptCount` is
//   never expanded into a list, so a large count allocates nothing. A point whose `@idx` is not
//   an `xsd:unsignedInt`, is not below the count, or repeats an earlier index, or that has no
//   `c:v` or two, is dropped and counted in `problems`. A reference holds one `c:f`: with none
//   or two, and for a cache with two `c:ptCount` or one that is not valid, the binding is
//   `malformed`, and its points are stored values of unknown extent. Each `c:pt` that the reader
//   examines counts against the point limits, also one that it drops. The point count is read
//   from the children before the first point, and it applies only when the whole bounded scan
//   confirms it: with a second `c:ptCount`, one after a point or a level, or an element after
//   `c:extLst`, the source is `malformed`, has no `count`, and drops no point for a count. The
//   series of a chart group are read in one loop that stops at the first series past
//   `maxSeries`.
// - A data source (`CT_AxDataSource`, `CT_NumDataSource` of `c:val` 21.2.2.224), a series name
//   (`CT_SerTx`), and a title reference (`CT_Tx`) are each a choice of exactly one child, and a
//   series holds each source at most once. A reference (`c:numRef` 21.2.2.123, `c:strRef`) holds
//   at most one cache (`c:numCache` 21.2.2.120). With no choice, two, another child, a second
//   source or cache, or a `c:ptCount` after a point, the source is `malformed`: no first or last
//   choice wins. An `xsd:unsignedInt` and a number drop XML white space at their ends only.
// - `CT_ChartSpace` holds exactly one `c:chart`, and `CT_Chart` exactly one `c:plotArea`: a part
//   with none, or with more than one, is refused as malformed, never read as an empty chart.
// - A reference without its cache is an unresolved binding: the preview has no points for it,
//   and it never computes them.
// - `c:plotVisOnly` (`CT_Boolean`, 21.2.2.146) and `c:dispBlanksAs` (`CT_DispBlanksAs`,
//   21.2.2.42) are read as stored, with the schema defaults of their `@val` (`true` and `zero`).
//   An element that the file leaves out stays undefined: the reader does not choose a value.
//
// Every count is bounded by the limits of the cache: series, points of one source, points of
// the chart, and the length of each text.

import type { Element } from '../package/tree.ts';
import { attr, child } from '../package/query.ts';
import { NS } from '../package/namespaces.ts';
import type { XmlPart } from '../package/tree.ts';
import {
  isRefusal,
  refused,
  type DrawingPreviewCache,
  type DrawingPreviewLimits,
  type PreviewRefusal,
} from './preview-cache.ts';
import { single, type RelatedPart } from './frame-target.ts';
import { decodeXstring } from '../workbook/xstring.ts';
import { textBodyText } from './text-body.ts';

// Defined as `true` in the package build, so the count below is dead code there
// (`preview-cache.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

/**
 * One stored point: a number, or a text. A numeric cache keeps a value that is not a number as
 * text.
 */
export interface StoredPoint {
  readonly idx: number;
  /**
   * A number, read from the whole stored text, or a text. A text longer than `maxText` is cut,
   * and the point has `cut`: a cut text never reads as a number or as the whole value.
   */
  readonly value: number | string;
  readonly cut?: true;
}

/** The stored points of one data source, sparse by index. */
export interface StoredValues {
  /**
   * `cache` for a reference with its cache, `literal` for a literal, and `missing` for a
   * reference without a cache or a source that the reader does not know.
   */
  readonly source: 'cache' | 'literal' | 'missing';
  /**
   * The formula of a reference, as stored and never evaluated. A formula longer than `maxText`
   * is left out, never cut, and `cut` is set.
   */
  readonly formula?: string;
  /** `c:ptCount`, as stored. Never expanded. */
  readonly count?: number;
  /** The points, sorted by `idx`. A missing index is a gap. */
  readonly points: readonly StoredPoint[];
  /** The levels of a multi-level category cache. The first level is `points`. */
  readonly levels?: number;
  /** Points dropped: an index that is not valid, past the count, or repeated, or no `c:v`. */
  readonly problems: number;
  /** More points are stored than the limits let the preview read. */
  readonly truncated: boolean;
  /** A text of a point, or the formula, was longer than `maxText` (see `StoredPoint.cut`). */
  readonly cut: boolean;
  /**
   * The reference has no `c:f` or more than one, or the cache has a duplicate or invalid
   * `c:ptCount`. The reader omits an ambiguous formula. A bad count leaves the extent of
   * the stored points unknown and does not change a valid formula.
   */
  readonly malformed: boolean;
}

export interface SeriesPreview {
  /** The local name of the chart group, such as `barChart`. */
  readonly group: string;
  /** `c:idx` and `c:order` (`EG_SerShared`), when they are valid. */
  readonly idx?: number;
  readonly order?: number;
  readonly name?: StoredValues;
  readonly categories?: StoredValues;
  readonly values?: StoredValues;
  readonly x?: StoredValues;
  readonly y?: StoredValues;
  readonly sizes?: StoredValues;
}

export interface ChartPreview {
  readonly kind: 'chart';
  /** Stored points are never current on open: a later check decides whether they still are. */
  readonly freshness: 'stored';
  readonly partName: string;
  /** The local names of the chart groups of the plot area, in document order. */
  readonly groups: readonly string[];
  readonly series: readonly SeriesPreview[];
  readonly title?: string;
  /** `c:plotVisOnly`, when the file stores it. */
  readonly plotVisibleOnly?: boolean;
  /** `c:dispBlanksAs`, when the file stores it. */
  readonly blanksAs?: 'gap' | 'span' | 'zero';
  /** `c:externalData` is present. The preview never reads it. */
  readonly externalData: boolean;
  /** `c:pivotSource` is present: the chart shows a pivot table report. */
  readonly pivotSource: boolean;
  /** Data sources with a formula and no cache. */
  readonly unresolved: number;
  /** Data sources whose binding is not valid (`StoredValues.malformed`). */
  readonly malformed: number;
  /** A limit stopped the read of series or points. */
  readonly truncated: boolean;
  /** A text of the chart (a point, a formula, or the title) was longer than `maxText`. */
  readonly cut: boolean;
}

/** The chart groups of `CT_PlotArea`. */
const CHART_GROUPS = new Set([
  'areaChart',
  'area3DChart',
  'lineChart',
  'line3DChart',
  'stockChart',
  'radarChart',
  'scatterChart',
  'pieChart',
  'pie3DChart',
  'doughnutChart',
  'barChart',
  'bar3DChart',
  'ofPieChart',
  'surfaceChart',
  'surface3DChart',
  'bubbleChart',
]);

const MAX_UNSIGNED_INT = 4_294_967_295;
/**
 * @internal The characters that {@link trimXmlSpace} read, for tests. Tests reset it and read
 * it. The count sits behind `typeof __XLSX_SHIPPING__ === 'undefined'`, so a shipped build never
 * counts.
 */
export const xmlSpaceWork = { reads: 0 };

/** Whether a UTF-16 code unit is XML white space: space, tab, CR, or LF. */
const isXmlSpace = (c: number) => c === 0x20 || c === 0x09 || c === 0x0d || c === 0x0a;

/**
 * `text` without XML white space (space, tab, CR, LF) at either end. Other space, such as
 * U+00A0, stays. It reads in from each end once and stops at the first other character, so the
 * work is the length of the two ends, never a product with the spaces inside the text.
 */
export function trimXmlSpace(text: string): string {
  let start = 0;
  let end = text.length;
  while (start < end && isXmlSpace(text.charCodeAt(start))) start += 1;
  while (end > start && isXmlSpace(text.charCodeAt(end - 1))) end -= 1;
  if (typeof __XLSX_SHIPPING__ === 'undefined') {
    // Each loop also reads its stopping character when any non-space text remains.
    xmlSpaceWork.reads += start + (text.length - end) + (start < end ? 2 : 0);
  }
  return start === 0 && end === text.length ? text : text.slice(start, end);
}
/** The most `c:lvl` of a multi-level category cache that the reader counts. */
const MAX_LEVELS = 64;
/**
 * An `xsd:unsignedInt`, or undefined. Its lexical space allows any number of leading zeros, so
 * the reader reads the text once: it skips the leading zeros, and counts the significant digits,
 * which are at most 10. It never cuts or copies the text.
 */
export function unsignedInt(raw: string | undefined): number | undefined {
  // `xsd:unsignedInt` collapses XML white space only: U+00A0 and other space stay, and fail.
  const t = raw === undefined ? undefined : trimXmlSpace(raw);
  if (!t) return undefined;
  let n = 0;
  let significant = 0;
  for (let i = 0; i < t.length; i += 1) {
    const c = t.charCodeAt(i);
    if (c < 48 || c > 57) return undefined;
    if (significant === 0 && c === 48) continue;
    significant += 1;
    if (significant > 10) return undefined;
    n = n * 10 + (c - 48);
  }
  return n <= MAX_UNSIGNED_INT ? n : undefined;
}

/**
 * The `c:ptCount` of a cache (`CT_NumData`, `CT_StrData`, `CT_MultiLvlStrData`), read from the
 * children before the first point or level, as the sequence of each type places it. `bad` is
 * true for a second `c:ptCount` or for a value that is not an `xsd:unsignedInt`.
 */
function pointCount(data: Element | undefined): { count?: number; bad: boolean } {
  let count: number | undefined;
  let seen = false;
  for (const c of data?.children ?? []) {
    if (c.type !== 'element' || c.ns !== NS.c) continue;
    if (c.local === 'pt' || c.local === 'lvl' || c.local === 'extLst') break;
    if (c.local !== 'ptCount') continue;
    if (seen) return { bad: true };
    seen = true;
    count = unsignedInt(attr(c, 'val'));
    if (count === undefined) return { bad: true };
  }
  return count === undefined ? { bad: false } : { count, bad: false };
}

/** The only `c:v` of a point, or undefined when it has none or more than one. */
function onlyValue(pt: Element): Element | undefined {
  let found: Element | undefined;
  for (const c of pt.children) {
    if (c.type !== 'element' || c.ns !== NS.c || c.local !== 'v') continue;
    if (found) return undefined;
    found = c;
  }
  return found;
}

/** The text of an element, from all its text children (the part size bounds it). */
function rawText(el: Element | undefined): string {
  let raw = '';
  for (const c of el?.children ?? []) if (c.type === 'text') raw += c.value;
  return raw;
}

/** A text cut at `max` code units, and whether it was cut. */
const cutText = (text: string, max: number): { text: string; cut: boolean } =>
  text.length > max ? { text: text.slice(0, max), cut: true } : { text, cut: false };

/** The text of an `ST_Xstring` element, with its escapes decoded (22.9.2.19), cut at `max`. */
const xstringText = (el: Element | undefined, max: number) =>
  cutText(decodeXstring(rawText(el)), max);

/** The lexical form of an `xsd:double` that is a finite number (no `INF` or `NaN`). */
const DOUBLE = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/;

/**
 * A stored point value: a number when the whole text is a finite `xsd:double` in a numeric
 * source, else the text, cut at `max` and marked.
 */
function pointValue(
  el: Element | undefined,
  numeric: boolean,
  max: number
): Omit<StoredPoint, 'idx'> {
  const text = decodeXstring(rawText(el));
  if (numeric) {
    const t = trimXmlSpace(text);
    if (DOUBLE.test(t)) {
      const n = Number(t);
      if (Number.isFinite(n)) return { value: n };
    }
  }
  const read = cutText(text, max);
  return read.cut ? { value: read.text, cut: true } : { value: read.text };
}

interface Budget {
  readonly limits: DrawingPreviewLimits;
  /** Points that the chart may still read. */
  points: number;
  truncated: boolean;
  cut: boolean;
  unresolved: number;
  malformed: number;
}

/** The points of a `CT_NumData` or `CT_StrData` (or one `c:lvl`), with their count. */
function readPoints(
  data: Element | undefined,
  numeric: boolean,
  budget: Budget
): {
  points: StoredPoint[];
  problems: number;
  truncated: boolean;
  cut: boolean;
  misplaced: boolean;
} {
  const points: StoredPoint[] = [];
  const seen = new Set<number>();
  let problems = 0;
  let truncated = false;
  let cut = false;
  let sorted = true;
  // Each `c:pt` examined counts, also one that is dropped, so a run of bad points is bounded too.
  const cap = Math.min(budget.limits.maxPoints, budget.points);
  let examined = 0;
  // A `c:ptCount` or a `c:formatCode` after a point breaks the sequence of `CT_NumData`
  // (21.2.2.120) and `CT_StrData`: the count that the reader took may not be the one meant.
  let misplaced = false;
  // `c:extLst` comes last: an element of the cache after it is out of place too.
  let ended = false;
  for (const el of data?.children ?? []) {
    if (el.type !== 'element' || el.ns !== NS.c) continue;
    if (ended) misplaced = true;
    if (el.local === 'extLst') ended = true;
    if (el.local !== 'pt') {
      if (examined > 0 && (el.local === 'ptCount' || el.local === 'formatCode')) misplaced = true;
      continue;
    }
    if (examined >= cap) {
      truncated = true;
      break;
    }
    examined += 1;
    const idx = unsignedInt(attr(el, 'idx'));
    if (idx === undefined || seen.has(idx)) {
      problems += 1;
      continue;
    }
    // `c:v` occurs once (`CT_NumVal`, `CT_StrVal`): a point with none holds no value, and a
    // point with two cannot say which one it means.
    const v = onlyValue(el);
    // The index is taken also by a point that is dropped, so a later point with it is a repeat.
    seen.add(idx);
    if (!v) {
      problems += 1;
      continue;
    }
    const value = pointValue(v, numeric, budget.limits.maxText);
    if (value.cut) cut = true;
    if (points.length > 0 && points[points.length - 1]!.idx > idx) sorted = false;
    points.push({ idx, ...value });
  }
  if (!sorted) points.sort((a, b) => a.idx - b.idx);
  budget.points -= examined;
  if (truncated) budget.truncated = true;
  if (cut) budget.cut = true;
  return { points, problems, truncated, cut, misplaced };
}

/**
 * The points of a cache once the scan of the cache confirmed `count`: a point at or past it is
 * dropped and counted in `problems`. With no confirmed count, every point stays.
 */
function withinCount<T extends { points: StoredPoint[]; problems: number }>(
  read: T,
  count: number | undefined
): T {
  if (count === undefined) return read;
  const points = read.points.filter((p) => p.idx < count);
  return { ...read, points, problems: read.problems + read.points.length - points.length };
}

function stored(
  source: StoredValues['source'],
  data: Element | undefined,
  numeric: boolean,
  budget: Budget,
  formula?: Formula
): StoredValues {
  const first = pointCount(data);
  const scanned = readPoints(data, numeric, budget);
  // The count applies only when the whole scan found no second or late one.
  const count = first.bad || scanned.misplaced ? undefined : first.count;
  const read = withinCount(scanned, count);
  const malformed = first.bad || read.misplaced || !!formula?.malformed;
  if (malformed) budget.malformed += 1;
  return {
    source,
    ...formulaOf(formula),
    ...(count === undefined ? {} : { count }),
    points: read.points,
    problems: read.problems,
    truncated: read.truncated,
    cut: read.cut || !!formula?.cut,
    malformed,
  };
}

interface Formula {
  readonly text: string;
  readonly cut: boolean;
  /** The reference has no `c:f`, or more than one. */
  readonly malformed: boolean;
}

/** The `formula` field of a source: left out when the formula was cut or is not the only one. */
const formulaOf = (f: Formula | undefined): { formula?: string } =>
  f === undefined || f.cut || f.malformed ? {} : { formula: f.text };

const MISSING: StoredValues = Object.freeze({
  source: 'missing',
  points: Object.freeze([]) as readonly StoredPoint[],
  problems: 0,
  truncated: false,
  cut: false,
  malformed: false,
});

/** The sources of `CT_AxDataSource` (`c:cat` 21.2.2.24, `c:xVal`). */
const AXIS_SOURCES: ReadonlySet<string> = new Set([
  'multiLvlStrRef',
  'numRef',
  'numLit',
  'strRef',
  'strLit',
]);
/** The sources of `CT_NumDataSource` (`c:val` 21.2.2.224, `c:yVal`, `c:bubbleSize`). */
const NUMBER_SOURCES: ReadonlySet<string> = new Set(['numRef', 'numLit']);
/** The choices of `CT_SerTx` (`c:tx` of a series, 21.2.2.215). */
const SERIES_NAME_SOURCES: ReadonlySet<string> = new Set(['strRef', 'v']);
/** The choice of `CT_Tx` that is not rich text (`c:tx` of a title, 21.2.2.214). */
const TITLE_SOURCES: ReadonlySet<string> = new Set(['strRef']);

/** A source that is not one valid choice: it is counted, and has no points. */
function malformedSource(budget: Budget): StoredValues {
  budget.malformed += 1;
  return { ...MISSING, malformed: true };
}

/**
 * The only child element of `el` with the name, `undefined` when it has none, or `'many'`. The
 * loop stops at the second one.
 */
function soleChild(el: Element, ns: string, local: string): Element | undefined | 'many' {
  let found: Element | undefined;
  for (const c of el.children) {
    if (c.type !== 'element' || c.ns !== ns || c.local !== local) continue;
    if (found) return 'many';
    found = c;
  }
  return found;
}

/**
 * A data source (`CT_AxDataSource`, `CT_NumDataSource`), a series name (`CT_SerTx`), or a
 * title reference (`CT_Tx`). Each type is a choice of exactly one child among `allowed`: with
 * no child, two, or another one, the source is `malformed` and has no points. The loop stops at
 * the second child, and never lets a first or a last choice win.
 */
function dataSource(
  el: Element | undefined,
  budget: Budget,
  allowed: ReadonlySet<string>
): StoredValues | undefined {
  if (!el) return undefined;
  const max = budget.limits.maxText;
  let only: Element | undefined;
  for (const n of el.children) {
    if (n.type !== 'element') continue;
    if (only) return malformedSource(budget);
    only = n;
  }
  if (!only || only.ns !== NS.c || !allowed.has(only.local)) return malformedSource(budget);
  const c: Element = only;
  const formula = (): Formula => {
    // A reference holds exactly one `c:f` (`CT_NumRef`, `CT_StrRef`, `CT_MultiLvlStrRef`).
    // `c:f` is `xsd:string` (21.2.2.65): its text is kept as stored, with no decode.
    const f = single(c, NS.c, 'f');
    if (!f) return { text: '', cut: false, malformed: true };
    const read = cutText(rawText(f), max);
    if (read.cut) budget.cut = true;
    return { ...read, malformed: false };
  };
  /** A reference with no cache: no points, and the formula as stored. */
  const unresolved = (): StoredValues => {
    budget.unresolved += 1;
    const f = formula();
    if (f.malformed) budget.malformed += 1;
    return { ...MISSING, ...formulaOf(f), cut: f.cut, malformed: f.malformed };
  };
  switch (c.local) {
    case 'numRef':
    case 'strRef': {
      // `CT_NumRef` (21.2.2.123), `CT_StrRef` (21.2.2.201): at most one cache.
      const cache = soleChild(c, NS.c, c.local === 'numRef' ? 'numCache' : 'strCache');
      if (cache === 'many') return malformedSource(budget);
      if (!cache) return unresolved();
      return stored('cache', cache, c.local === 'numRef', budget, formula());
    }
    case 'multiLvlStrRef': {
      const cache = soleChild(c, NS.c, 'multiLvlStrCache');
      if (cache === 'many') return malformedSource(budget);
      if (!cache) return unresolved();
      // The first `c:lvl` holds the categories next to the axis; the others group them.
      const head = pointCount(cache);
      // Levels are counted to `MAX_LEVELS`, and the one past it marks the source truncated.
      // `CT_MultiLvlStrData` is `c:ptCount?`, then `c:lvl*`: a `c:ptCount` after a level is
      // out of place, as in `CT_StrData`.
      let first: Element | undefined;
      let levels = 0;
      let more = false;
      let late = false;
      let ended = false;
      for (const l of cache.children) {
        if (l.type !== 'element' || l.ns !== NS.c) continue;
        // `c:extLst` comes last: an element after it is out of place.
        late ||= ended;
        if (l.local === 'extLst') ended = true;
        if (l.local === 'ptCount') late ||= first !== undefined;
        if (l.local !== 'lvl') continue;
        if (levels >= MAX_LEVELS) {
          more = true;
          break;
        }
        levels += 1;
        first ??= l;
      }
      if (more) budget.truncated = true;
      const scanned = readPoints(first, false, budget);
      const confirmed = !head.bad && !late && !scanned.misplaced;
      const count = confirmed ? head.count : undefined;
      const read = withinCount(scanned, count);
      const f = formula();
      const malformed = head.bad || late || read.misplaced || f.malformed;
      if (malformed) budget.malformed += 1;
      return {
        source: 'cache',
        ...formulaOf(f),
        ...(count === undefined ? {} : { count }),
        points: read.points,
        levels,
        problems: read.problems,
        truncated: read.truncated || more,
        malformed,
        cut: read.cut || f.cut,
      };
    }
    case 'numLit':
    case 'strLit':
      return stored('literal', c, c.local === 'numLit', budget);
    case 'v': {
      // `CT_SerTx`: the name itself, one point that counts against both point limits.
      if (Math.min(budget.limits.maxPoints, budget.points) <= 0) {
        budget.truncated = true;
        return { ...MISSING, source: 'literal', truncated: true };
      }
      budget.points -= 1;
      const name = xstringText(c, max);
      if (name.cut) budget.cut = true;
      return {
        ...MISSING,
        source: 'literal',
        points: [name.cut ? { idx: 0, value: name.text, cut: true } : { idx: 0, value: name.text }],
        cut: name.cut,
      };
    }
    default:
  }
  return malformedSource(budget);
}

/**
 * The text of a chart title (`c:title/c:tx`, `CT_Tx`, 21.2.2.214): its rich text (`c:rich`,
 * 21.2.2.156) as `text-body.ts` reads it, or the first point of its string reference, cut at
 * `maxText` code units. `CT_Chart` holds at most one `c:title`, `CT_Title` at most one `c:tx`,
 * and `CT_Tx` is a choice of exactly one `c:strRef` or `c:rich`. Two titles, two `c:tx`, two
 * choices, or another child give no title, and the chart counts as `malformed`.
 */
function titleText(chart: Element | undefined, budget: Budget): string | undefined {
  const title = chart ? soleChild(chart, NS.c, 'title') : undefined;
  const tx = title === 'many' ? title : title && soleChild(title, NS.c, 'tx');
  if (tx === 'many') {
    malformedSource(budget);
    return undefined;
  }
  if (!tx) return undefined;
  let only: Element | undefined;
  for (const n of tx.children) {
    if (n.type !== 'element') continue;
    // A second choice: `dataSource` refuses it, whatever the first one is.
    if (only) return void dataSource(tx, budget, TITLE_SOURCES);
    only = n;
  }
  if (only?.ns === NS.c && only.local === 'rich') {
    const read = textBodyText(only, budget.limits.maxText);
    if (read.cut) budget.cut = true;
    return read.text;
  }
  const name = dataSource(tx, budget, TITLE_SOURCES);
  const first = name?.points[0]?.value;
  return first === undefined ? undefined : String(first);
}

const SOURCES = [
  ['categories', 'cat', AXIS_SOURCES],
  ['values', 'val', NUMBER_SOURCES],
  ['x', 'xVal', AXIS_SOURCES],
  ['y', 'yVal', NUMBER_SOURCES],
  ['sizes', 'bubbleSize', NUMBER_SOURCES],
] as const;

/** A source of a series by its element, which occurs at most once: two are `malformed`. */
function seriesSource(
  ser: Element,
  local: string,
  budget: Budget,
  allowed: ReadonlySet<string>
): StoredValues | undefined {
  const el = soleChild(ser, NS.c, local);
  return el === 'many' ? malformedSource(budget) : dataSource(el, budget, allowed);
}

function readChart(xml: XmlPart, limits: DrawingPreviewLimits): ChartPreview | PreviewRefusal {
  const root = xml.root;
  if (root.ns !== NS.c || root.local !== 'chartSpace') return refused('wrong-root', xml.partName);
  // `c:chart` and its `c:plotArea` occur exactly once: with none there is nothing to preview,
  // and with two the reader cannot tell which one the file means.
  const chart = single(root, NS.c, 'chart');
  const plotArea = single(chart, NS.c, 'plotArea');
  if (!chart || !plotArea) return refused('malformed', xml.partName);
  const budget: Budget = {
    limits,
    points: limits.maxChartPoints,
    truncated: false,
    cut: false,
    unresolved: 0,
    malformed: 0,
  };
  const groups: string[] = [];
  const series: SeriesPreview[] = [];
  // Direct loops: the reader stops at the first series, or chart group, past `maxSeries`, and
  // reads no further group.
  let full = false;
  let present = false;
  for (const group of plotArea.children) {
    if (full) break;
    if (group.type !== 'element' || group.ns !== NS.c || !CHART_GROUPS.has(group.local)) continue;
    present = true;
    if (groups.length >= limits.maxSeries) {
      full = budget.truncated = true;
      break;
    }
    groups.push(group.local);
    for (const ser of group.children) {
      if (ser.type !== 'element' || ser.ns !== NS.c || ser.local !== 'ser') continue;
      if (series.length >= limits.maxSeries) {
        full = budget.truncated = true;
        break;
      }
      const idx = unsignedInt(attr(child(ser, 'c:idx'), 'val'));
      const order = unsignedInt(attr(child(ser, 'c:order'), 'val'));
      const name = seriesSource(ser, 'tx', budget, SERIES_NAME_SOURCES);
      const out: Record<string, unknown> = { group: group.local };
      if (idx !== undefined) out.idx = idx;
      if (order !== undefined) out.order = order;
      if (name) out.name = name;
      for (const [key, local, allowed] of SOURCES) {
        const v = seriesSource(ser, local, budget, allowed);
        if (v) out[key] = v;
      }
      series.push(out as unknown as SeriesPreview);
    }
  }
  // `CT_PlotArea` requires at least one chart group: with none, there is no chart to preview.
  // A group that a limit stopped is present: the preview is truncated, not malformed.
  if (!present) return refused('malformed', xml.partName);
  const title = titleText(chart, budget);
  const visOnly = child(chart, 'c:plotVisOnly');
  const blanks = child(chart, 'c:dispBlanksAs');
  const blanksVal = attr(blanks, 'val');
  return {
    kind: 'chart',
    freshness: 'stored',
    partName: xml.partName,
    groups,
    series,
    ...(title === undefined ? {} : { title }),
    ...(visOnly
      ? { plotVisibleOnly: !['0', 'false'].includes(attr(visOnly, 'val')?.trim() ?? '') }
      : {}),
    ...(blanks
      ? { blanksAs: blanksVal === 'gap' || blanksVal === 'span' ? blanksVal : 'zero' }
      : {}),
    externalData: !!child(root, 'c:externalData'),
    pivotSource: !!child(root, 'c:pivotSource'),
    unresolved: budget.unresolved,
    malformed: budget.malformed,
    truncated: budget.truncated,
    cut: budget.cut,
  };
}

/**
 * The stored preview of a Chart part, read once for each part and kept in `cache`, or the
 * refusal: the part is too large, not well-formed, or not a `c:chartSpace`.
 */
export function chartPreview(
  cache: DrawingPreviewCache,
  chart: RelatedPart
): ChartPreview | PreviewRefusal {
  let built = false;
  const out = cache.derived(chart.part, 'chart', (xml) => {
    built = true;
    return readChart(xml, cache.limits);
  });
  if (typeof __XLSX_SHIPPING__ === 'undefined' && built && !isRefusal(out))
    cache.count('unresolvedBindings', out.unresolved);
  return out;
}
