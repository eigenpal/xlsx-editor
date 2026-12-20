// The pivot table notice of the status strip (change `workbook-pivot-tables`, task 1.4). It
// reads the report preview of the store (`pivotTablePreview`) and gives one notice for the shown
// sheet: stored output, missing output, output that the editor cannot read, or output that can
// be out of date. It never refreshes a report, reads its records, evaluates a formula, or fetches
// data. No notice says that a report is current: core cannot confirm a current result (design,
// "Roles": a stored range alone does not establish that the pivot table is current).
//
// ECMA-376 Part 1:
// - A worksheet relates to each pivot table that it holds (12.3.11, Pivot Table Part). That
//   worksheet is the sheet of the notice.
// - `x:pivotTableDefinition/@name` and `@cacheId` (`CT_pivotTableDefinition`, 18.10.1.73): the
//   name that the notice gives, and the id that binds the report to the workbook's cache entry
//   (`x:pivotCache`, `CT_PivotCache`, 18.2.17).
// - `x:location/@ref` (`CT_Location`, 18.10.1.49): the output range of the stored cells.
// - `x:pivotCacheDefinition/@invalid` (`CT_PivotCacheDefinition`, 18.10.1.67): "the cache needs
//   to be refreshed". The preview gives it as the stale reason `cache-invalid`.
// - `x:worksheetSource` (`CT_WorksheetSource`, 18.10.1.95): a source that is one sheet range. Its
//   `@sheet` and the workbook's `CT_Sheet/@name` (18.2.19) are `ST_Xstring` (22.9.2.19).
//
// The preview also sets `source-edited` or `output-edited` when it cannot compare the cells.
// This can happen with an unbound cache, an unreliable index or an exhausted comparison budget.
// The notice says an edit "may have changed" the source or the stored values.
// For an uncertain source range, the notice identifies a possible source sheet.
//
// Work: the editor builds the preview once at open, and keeps the answer `hasReports`. A
// workbook with no pivot table reads no preview after that, and keeps no copy of the opened
// package: no typed op of core adds a pivot table, and the sheet ops of a session add only empty
// sheets. For a workbook with pivot tables, the store keeps the last preview of each package.
// The notice keeps one summary of each preview (`summaryOf`): one walk of the reports and one of
// the caches, counted in `pivotNoticeWorkTestRecorder`. A notice of any sheet is then a few map
// lookups, whatever the number of sheets.

import {
  pivotTablePreview,
  type PivotCacheEntry,
  type PivotReportProblemCode,
  type PivotStaleReason,
  type PivotTablePreview,
  type PivotTableReport,
  type XlsxPackage,
} from '../store/index.ts';
import { sheetNameKey } from '../store/workbook/workbook-index.ts';
import { decodeXstring } from '../store/workbook/xstring.ts';
import { displayName, type EditorTranslate } from './cell-input.ts';
// Defined as `true` in the package build, so each work probe below is dead code there.
declare const __XLSX_SHIPPING__: true | undefined;

/**
 * The pivot table notice of the shown sheet.
 *
 * - `stale`: a report can be out of date, for the reason `reason`. A report on the shown sheet
 *   counts. A report on another sheet that is stale for `source-edited` counts when the shown
 *   sheet can hold its source: the sheet that its bound cache states, or any sheet when the
 *   source is not certain. So an edit of a source sheet shows the notice there, and a sheet that
 *   cannot hold the source shows only its own reports.
 * - `unavailable`: the editor cannot find the output range of a report of the shown sheet,
 *   cannot count its stored cells, or cannot resolve a stored result: a cell of the location
 *   holds its value only inside an element of another namespace, such as `mc:AlternateContent`,
 *   whose selected content depends on the reading application (`wrapped-output`).
 * - `missing`: the output range of a report of the shown sheet holds no stored cell. The editor
 *   does not build the output.
 * - `stored`: the shown sheet has reports with stored cells, and nothing shows that they are out
 *   of date. The editor cannot confirm that they are current either. The notice says "stored
 *   output", never that the grid shows every cell.
 *
 * Each snapshot can give a new object with the same values: compare the fields.
 *
 * @public
 */
export interface PivotNotice {
  /** The most urgent state of the reports that the notice counts. */
  readonly kind: 'stale' | 'unavailable' | 'missing' | 'stored';
  /**
   * `x:pivotTableDefinition/@name` of the first report of that state: a report of the shown
   * sheet first, in preview order. Can be empty.
   */
  readonly name: string;
  /** The worksheet that holds that report. */
  readonly sheet: string;
  /** The number of reports in that state. At least 1. */
  readonly count: number;
  /**
   * For `stale`: the first reason of the first report. `source-edited` says that an edit can
   * have changed cells of the one sheet range that the bound cache states. `source-sheet-edited`
   * is `source-edited` for a report whose source is not certain: the edit changed a sheet that
   * can hold the source. Otherwise null.
   */
  readonly reason: PivotStaleReason | 'source-sheet-edited' | null;
  /**
   * When `kind` is not `stale`: the reports of other sheets that are stale for `source-edited`
   * and whose source the shown sheet can hold. The notice keeps the state of the shown sheet's
   * own reports and adds them. Otherwise 0.
   */
  readonly otherStale: number;
}

type Kind = PivotNotice['kind'];

/** The order of the notice kinds: the first that applies is shown. */
const KINDS: readonly Kind[] = ['stale', 'unavailable', 'missing', 'stored'];

/** The first report and the number of reports of one kind. */
interface Tally {
  first: PivotTableReport;
  count: number;
}

/**
 * One walk of a preview. The stale reports of a source edit are kept by the sheet that can hold
 * their source: `bySource` for a certain source, by its sheet name key, and `anySource` for a
 * source that is not certain, which any sheet can hold.
 */
interface Summary {
  /** The reports of each sheet, by kind. */
  readonly sheets: ReadonlyMap<string, Map<Kind, Tally>>;
  /** Certain sources: the reports of other sheets, by the key of the source sheet. */
  readonly bySource: ReadonlyMap<string, Tally>;
  /** Uncertain sources: every such report, in preview order. */
  readonly anySource: Tally | null;
  /** The reports of `anySource` that each sheet holds. */
  readonly anyOwn: ReadonlyMap<string, number>;
  /** The notice reason of each stale report. */
  readonly reasons: ReadonlyMap<PivotTableReport, PivotNotice['reason']>;
}

const add = (map: Map<string, Tally>, key: string, report: PivotTableReport) => {
  const tally = map.get(key);
  if (tally) tally.count += 1;
  else map.set(key, { first: report, count: 1 });
};

/**
 * The report problems that leave its cache, and so its source, not certain (`pivot-preview.ts`):
 * the preview then counts an edit of any worksheet as `source-edited`.
 */
const UNCERTAIN_CACHE: ReadonlySet<PivotReportProblemCode> = new Set([
  'no-cache-id',
  'no-cache-relationship',
  'ambiguous-cache',
  'missing-cache',
  'unreadable-cache',
  'unlisted-cache',
  'cache-mismatch',
]);

interface CacheBinding {
  readonly cache: PivotCacheEntry;
  readonly ids: ReadonlySet<number>;
}

/**
 * Whether the source of `report` is one sheet range of this workbook that its cache binds: the
 * report states `@cacheId`, relates to one cache definition part, the workbook lists that id for
 * that part (18.2.17), the part reads, and its source is one sheet range that resolves
 * (18.10.1.95). Any other case is not certain.
 */
function certain(report: PivotTableReport, binding: CacheBinding | undefined): boolean {
  if (report.cacheId === undefined || report.cachePart === undefined) return false;
  if (report.problems.some((p) => UNCERTAIN_CACHE.has(p.code))) return false;
  if (!binding?.ids.has(report.cacheId)) return false;
  const source = binding.cache.definition?.source;
  return source?.availability === 'workbook' && !!source.sheet && !!source.box;
}

const work = { summaries: 0, reportsVisited: 0, cachesVisited: 0, cacheIdsVisited: 0 };

/** @internal The work counters of the notice, for tests. Not on any entry. */
export function pivotNoticeWorkTestRecorder(): {
  snapshot(): Readonly<typeof work>;
  reset(): void;
} {
  return {
    snapshot: () => Object.freeze({ ...work }),
    reset() {
      work.summaries = 0;
      work.reportsVisited = 0;
      work.cachesVisited = 0;
      work.cacheIdsVisited = 0;
    },
  };
}

/**
 * The summary of each preview. A preview is frozen and the store keeps it while its package
 * lives, so the summary dies with it. A summary holds a fixed number of entries for each report
 * and for each sheet that holds a report.
 */
const summaries = new WeakMap<PivotTablePreview, Summary>();

/**
 * The key of a workbook sheet name, as the source names compare with it. `CT_Sheet/@name`
 * (18.2.19) and `CT_WorksheetSource/@sheet` (18.10.1.95) are both `ST_Xstring` (22.9.2.19). The
 * workbook index keeps the raw `@name`, and the preview decodes `@sheet`, so only the raw name is
 * decoded here: `Data_x005F_x0041_` names the sheet `Data_x0041_`. Names then compare without
 * case (`sheetNameKey`), as the preview resolves them.
 */
const workbookSheetKey = (raw: string): string => sheetNameKey(decodeXstring(raw));

const kindOf = (report: PivotTableReport): Kind =>
  report.state === 'unverified' ? 'stored' : report.state;

function summaryOf(preview: PivotTablePreview): Summary {
  const kept = summaries.get(preview);
  if (kept) return kept;
  const caches = new Map<string, CacheBinding>();
  for (const cache of preview.caches) {
    // One part can have several workbook ids. Index them once for every report on the part.
    caches.set(cache.partName, { cache, ids: new Set(cache.cacheIds) });
    if (typeof __XLSX_SHIPPING__ === 'undefined') work.cacheIdsVisited += cache.cacheIds.length;
  }
  const sheets = new Map<string, Map<Kind, Tally>>();
  const bySource = new Map<string, Tally>();
  const any = new Map<string, Tally>();
  const anyOwn = new Map<string, number>();
  const reasons = new Map<PivotTableReport, PivotNotice['reason']>();
  for (const report of preview.tables) {
    const kind = kindOf(report);
    let own = sheets.get(report.sheet);
    if (!own) sheets.set(report.sheet, (own = new Map()));
    const tally = own.get(kind);
    if (tally) tally.count += 1;
    else own.set(kind, { first: report, count: 1 });
    if (kind !== 'stale') continue;
    const binding = report.cachePart === undefined ? undefined : caches.get(report.cachePart);
    const sure = certain(report, binding);
    const reason = report.stale[0] ?? null;
    reasons.set(report, reason === 'source-edited' && !sure ? 'source-sheet-edited' : reason);
    if (!report.stale.includes('source-edited')) continue;
    if (sure) {
      // The preview gives `source.sheet` decoded already: it is not decoded twice.
      const key = sheetNameKey(binding!.cache.definition!.source.sheet!);
      // A report whose source is on its own sheet counts there already.
      if (key !== workbookSheetKey(report.sheet)) add(bySource, key, report);
    } else {
      add(any, '', report);
      anyOwn.set(report.sheet, (anyOwn.get(report.sheet) ?? 0) + 1);
    }
  }
  if (typeof __XLSX_SHIPPING__ === 'undefined') {
    work.summaries += 1;
    work.reportsVisited += preview.tables.length;
    work.cachesVisited += preview.caches.length;
  }
  const summary: Summary = { sheets, bySource, anySource: any.get('') ?? null, anyOwn, reasons };
  summaries.set(preview, summary);
  return summary;
}

/**
 * The notice of the sheet `sheet` in `preview`, or null when no report applies. The reports of
 * `sheet` give the state. The reports of other sheets that are stale for `source-edited` count
 * when `sheet` can hold their source (`PivotNotice`). @internal
 */
export function pivotNoticeOf(preview: PivotTablePreview, sheet: string): PivotNotice | null {
  const summary = summaryOf(preview);
  const own = summary.sheets.get(sheet);
  const certainOthers = summary.bySource.get(workbookSheetKey(sheet));
  const any = summary.anySource;
  const anyOthers = any ? any.count - (summary.anyOwn.get(sheet) ?? 0) : 0;
  const others = (certainOthers?.count ?? 0) + anyOthers;
  const firstOther = certainOthers?.first ?? (anyOthers > 0 ? any!.first : undefined);
  const kind = KINDS.find((k) => own?.has(k));
  const tally = kind ? own!.get(kind)! : undefined;
  const first = tally?.first ?? firstOther;
  if (!first) return null;
  const stale = kind === undefined || kind === 'stale';
  return Object.freeze({
    kind: kind ?? 'stale',
    name: first.name,
    sheet: first.sheet,
    count: (tally?.count ?? 0) + (stale ? others : 0),
    reason: stale ? (summary.reasons.get(first) ?? null) : null,
    otherStale: stale ? 0 : others,
  });
}

/** The facts of an open workbook that the notice reads. @internal */
export interface PivotNoticeSource {
  /** The package of the current revision. */
  readonly pkg: XlsxPackage;
  /** The package as the session opened it, kept only when it holds a pivot table. */
  readonly openedPackage: XlsxPackage | null;
  /** Whether the opened package holds a pivot table (`hasPivotReports`). */
  readonly hasReports: boolean;
}

/**
 * Whether the package `pkg`, as the session opened it, holds a pivot table that a worksheet
 * relates to. The editor reads it once at open. @internal
 */
export function hasPivotReports(pkg: XlsxPackage): boolean {
  return pivotTablePreview(pkg, { opened: pkg }).tables.length > 0;
}

/**
 * What the editor keeps of the opened package for the notice: the package only when it holds a
 * pivot table, so a workbook with none keeps no copy of its first revision. @internal
 */
export function pivotNoticeFacts(pkg: XlsxPackage): Omit<PivotNoticeSource, 'pkg'> {
  const hasReports = hasPivotReports(pkg);
  return { hasReports, openedPackage: hasReports ? pkg : null };
}

/**
 * The notice of the sheet `sheet` of an open workbook, or null. A workbook with no pivot table
 * reads nothing. The preview compares the current package with the opened one, so an edit that
 * undo reverses leaves no stale reason when the comparison reads cells. @internal
 */
export function pivotNotice(
  source: Pick<PivotNoticeSource, 'pkg'> & Partial<PivotNoticeSource>,
  sheet: string
): PivotNotice | null {
  if (!source.hasReports || !source.openedPackage) return null;
  return pivotNoticeOf(pivotTablePreview(source.pkg, { opened: source.openedPackage }), sheet);
}

/** The words of each stale reason. */
const REASON_KEYS = {
  'source-edited': 'status.pivot.reason.sourceEdited',
  'source-sheet-edited': 'status.pivot.reason.sourceSheetEdited',
  'source-formula': 'status.pivot.reason.sourceFormula',
  'output-edited': 'status.pivot.reason.outputEdited',
  'cache-invalid': 'status.pivot.reason.cacheInvalid',
} as const satisfies Record<NonNullable<PivotNotice['reason']>, string>;

/**
 * The full and the brief text of a pivot table notice. The name of a report and of its sheet come
 * from the file: `displayName` removes bidirectional format controls and shortens a long name.
 * @internal
 */
export function pivotNoticeText(
  notice: PivotNotice,
  t: EditorTranslate
): { readonly text: string; readonly brief: string } {
  const sheet = displayName(notice.sheet);
  const table = notice.name
    ? t('status.pivot.named', { name: displayName(notice.name), sheet })
    : t('status.pivot.unnamed', { sheet });
  const others = notice.count - 1;
  const main =
    notice.kind === 'stale'
      ? t('status.pivot.stale', {
          table,
          reason: t(REASON_KEYS[notice.reason ?? 'source-sheet-edited']),
        })
      : t(`status.pivot.${notice.kind}`, { table });
  const more = others > 0 ? ` ${t(`status.pivot.more.${notice.kind}`, { count: others })}` : '';
  const also =
    notice.otherStale > 0 ? ` ${t('status.pivot.otherStale', { count: notice.otherStale })}` : '';
  return { text: `${main}${more}${also}`, brief: t(`status.pivot.brief.${notice.kind}`) };
}
