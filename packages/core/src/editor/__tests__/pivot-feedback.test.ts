// The pivot table notice of the editor (change `workbook-pivot-tables`, task 1.4): stored,
// missing, and stale feedback from the report preview of the store, after edits, undo, and redo.
// The editor never refreshes a report, reads its records, or says that a report is current.
// The workbooks are the small synthetic cases of `scripts/fixtures/pivot-report-cases.ts`.

import { afterEach, beforeEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import { readZip, writeZip } from '@eigenpal/ooxml-core';
import { encodeXstring } from '../../store/workbook/xstring.ts';
import {
  buildPivotWorkbook,
  PIVOT_CONTENT_TYPE,
  PIVOT_REL,
  PIVOT_REPORT_CASES,
  SALES,
} from '../../../../../scripts/fixtures/pivot-report-cases.ts';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { createXlsxEditor, type XlsxEditorInstance } from '../index.ts';
import { englishText } from '../english.ts';
import { sameSlice, statusSlice, statusView } from '../chrome-status.ts';
import {
  pivotNoticeOf,
  pivotNoticeText,
  pivotNoticeWorkTestRecorder,
  type PivotNotice,
} from '../pivot-feedback.ts';
import { pivotWorkTestRecorder } from '../../store/pivot/pivot-work.ts';
import {
  pivotTablePreview,
  readXlsx,
  type PivotTablePreview,
  type PivotTableReport,
} from '../../store/index.ts';
import type { FontSource } from '../../layout/index.ts';

const fontsDir = join(
  dirname(Bun.resolveSync('@docx-editor.dev/fonts/package.json', import.meta.dir)),
  'assets'
);
const FONTS: FontSource[] = [
  {
    family: 'Carlito',
    bold: false,
    italic: false,
    bytes: new Uint8Array(readFileSync(join(fontsDir, 'Carlito-Regular.ttf'))),
    origin: 'substitute',
  },
];

const work = pivotWorkTestRecorder();
const noticeWork = pivotNoticeWorkTestRecorder();
let viewers: XlsxEditorInstance[] = [];
beforeEach(() => {
  work.reset();
  noticeWork.reset();
});
afterEach(() => {
  for (const v of viewers) v.destroy();
  viewers = [];
});

async function open(bytes: Uint8Array): Promise<XlsxEditorInstance> {
  const win = new Window();
  const host = win.document.createElement('div');
  win.document.body.appendChild(host);
  const viewer = createXlsxEditor({ fonts: FONTS });
  viewers.push(viewer);
  viewer.attach(host as unknown as HTMLElement);
  const snap = await viewer.load(bytes);
  expect(snap.status).toBe('ready');
  return viewer;
}

/** The sheets of the worked case: 0 is `Data` (the source), 1 is `Report` (both reports). */
const DATA = 0;
const REPORT = 1;

const notice = (viewer: XlsxEditorInstance) => viewer.snapshot().pivotNotice;
const text = (n: PivotNotice | null) => (n ? pivotNoticeText(n, englishText).text : null);

describe('the pivot table notice of the editor', () => {
  test('a report sheet shows its stored cells and never claims a current result', async () => {
    const viewer = await open(buildPivotWorkbook());
    expect(notice(viewer)).toBeNull();
    viewer.setActiveSheet(REPORT);
    expect(notice(viewer)).toEqual({
      kind: 'stored',
      name: 'Sales',
      sheet: 'Report',
      count: 2,
      reason: null,
      otherStale: 0,
    });
    expect(text(notice(viewer))).toBe(
      'The pivot table Sales on Report shows stored values. The editor does not refresh pivot tables. 1 other pivot table shows only stored output.'
    );
    // The grid shows the stored value, as the file has it.
    viewer.select({ row: 6, col: 3 });
    expect(viewer.snapshot().activeCell?.content).toBe('60');
  });

  test('a source edit marks both reports stale, on the source sheet and on the report sheet', async () => {
    const viewer = await open(buildPivotWorkbook());
    expect(viewer.enterValue('25', { row: 1, col: 2 }).ok).toBe(true);
    // The notice shows where the edit is made, and names the report and its sheet.
    expect(notice(viewer)).toEqual({
      kind: 'stale',
      name: 'Sales',
      sheet: 'Report',
      count: 2,
      reason: 'source-edited',
      otherStale: 0,
    });
    expect(text(notice(viewer))).toBe(
      'The pivot table Sales on Report may be out of date. An edit may have changed its source cells. The editor shows stored values. 1 other pivot table can also be out of date.'
    );
    viewer.setActiveSheet(REPORT);
    expect(notice(viewer)?.kind).toBe('stale');
    // The stored output is not recalculated: the grand total stays 60, not 75.
    viewer.select({ row: 6, col: 3 });
    expect(viewer.snapshot().activeCell?.content).toBe('60');
    expect(work.snapshot().recordsPartsRead).toBe(0);
  });

  test('undo restores the stored state, and redo marks the reports stale again', async () => {
    const viewer = await open(buildPivotWorkbook());
    viewer.setActiveSheet(REPORT);
    const before = notice(viewer);
    viewer.setActiveSheet(DATA);
    expect(viewer.enterValue('25', { row: 1, col: 2 }).ok).toBe(true);
    viewer.setActiveSheet(REPORT);
    expect(notice(viewer)?.kind).toBe('stale');
    expect(viewer.undo().ok).toBe(true);
    viewer.setActiveSheet(REPORT);
    expect(notice(viewer)).toEqual(before);
    viewer.setActiveSheet(DATA);
    expect(notice(viewer)).toBeNull();
    expect(viewer.redo().ok).toBe(true);
    viewer.setActiveSheet(DATA);
    expect(notice(viewer)?.reason).toBe('source-edited');
  });

  test('an edit of a stored output cell marks only its own report', async () => {
    const viewer = await open(buildPivotWorkbook());
    viewer.setActiveSheet(REPORT);
    expect(viewer.enterValue('99', { row: 6, col: 3 }).ok).toBe(true);
    expect(notice(viewer)).toEqual({
      kind: 'stale',
      name: 'Sales',
      sheet: 'Report',
      count: 1,
      reason: 'output-edited',
      otherStale: 0,
    });
    // An output edit is on the report sheet only: the source sheet shows no notice.
    viewer.setActiveSheet(DATA);
    expect(notice(viewer)).toBeNull();
  });

  test('an edit outside the source range changes nothing', async () => {
    const viewer = await open(buildPivotWorkbook());
    expect(viewer.enterValue('1', { row: 8, col: 4 }).ok).toBe(true);
    expect(notice(viewer)).toBeNull();
    viewer.setActiveSheet(REPORT);
    expect(notice(viewer)?.kind).toBe('stored');
  });

  test('a cache that states invalid shows stale output from the open, on its sheet only', async () => {
    const viewer = await open(PIVOT_REPORT_CASES['invalid-cache']());
    expect(notice(viewer)).toBeNull();
    viewer.setActiveSheet(REPORT);
    expect(notice(viewer)).toMatchObject({ kind: 'stale', reason: 'cache-invalid', count: 2 });
    expect(text(notice(viewer))).toContain('The file marks its data for refresh');
  });

  test('missing cache records keep the stored cells, with no fetch and no current claim', async () => {
    const viewer = await open(PIVOT_REPORT_CASES['missing-records']());
    viewer.setActiveSheet(REPORT);
    expect(notice(viewer)?.kind).toBe('stored');
    const message = text(notice(viewer));
    expect(message).toContain('shows stored values. The editor does not refresh pivot tables.');
    expect(message).not.toMatch(/\b(is|are) current\b/);
    expect(work.snapshot().recordsPartsRead).toBe(0);
  });

  test('a report with no stored cells shows missing output; the editor does not build it', async () => {
    const viewer = await open(PIVOT_REPORT_CASES['missing-output']());
    viewer.setActiveSheet(REPORT);
    expect(notice(viewer)).toEqual({
      kind: 'missing',
      name: 'Sales',
      sheet: 'Report',
      count: 1,
      reason: null,
      otherStale: 0,
    });
    expect(text(notice(viewer))).toBe(
      'The pivot table Sales on Report has no stored cells. Saving keeps the pivot table.'
    );
  });

  test('an equal notice keeps the status slice equal, also after an unrelated edit', async () => {
    const viewer = await open(buildPivotWorkbook());
    viewer.setActiveSheet(REPORT);
    const first = notice(viewer);
    const slice = statusSlice(viewer.snapshot());
    viewer.select({ row: 3, col: 1 });
    expect(viewer.enterValue('1', { row: 30, col: 9 }).ok).toBe(true);
    expect(notice(viewer)).toEqual(first);
    expect(sameSlice(statusSlice(viewer.snapshot()), slice)).toBe(true);
  });

  test('a workbook with no pivot table keeps no copy of the opened package', async () => {
    const viewer = await open(buildXlsx({ sheets: [{ name: 'S', rows: row(1, [c('A1', 1)]) }] }));
    const opened = (viewer as unknown as { opened: { openedPackage: unknown } }).opened;
    expect(opened.openedPackage).toBeNull();
  });
});

/** The worked case with its ZIP items changed by `edit`. */
function edited(edit: (z: Map<string, Uint8Array>) => void): Uint8Array {
  const zip = readZip(buildPivotWorkbook());
  if (!zip.ok) throw new Error(zip.reason);
  const z = new Map(zip.entries);
  edit(z);
  return writeZip(z);
}

/** Replace the one occurrence of `from` in the ZIP item `name`. */
function replace(z: Map<string, Uint8Array>, name: string, from: string, to: string) {
  const was = new TextDecoder().decode(z.get(name)!);
  if (was.split(from).length !== 2) throw new Error(`${from} is not once in ${name}`);
  z.set(name, new TextEncoder().encode(was.replace(from, () => to)));
}

const CACHE = '/xl/pivotCache/pivotCacheDefinition1.xml';
const CACHE2 = '/xl/pivotCache/pivotCacheDefinition2.xml';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const wrap = (inner: string) =>
  `<mc:AlternateContent xmlns:mc="${MC}"><mc:Fallback>${inner}</mc:Fallback></mc:AlternateContent>`;

/**
 * Report `Sales` relates to a second cache definition part, so its cache is ambiguous
 * (12.3.11: a report part relates to one cache definition part). `invalid` sets `@invalid` on
 * the second part (18.10.1.67).
 */
const ambiguous = (invalid: boolean) =>
  edited((z) => {
    const first = new TextDecoder().decode(z.get(CACHE)!);
    z.set(
      CACHE2,
      new TextEncoder().encode(first.replace(' r:id="rId1"', invalid ? ' invalid="1"' : ''))
    );
    replace(
      z,
      '/[Content_Types].xml',
      '</Types>',
      `<Override PartName="${CACHE2}" ContentType="${PIVOT_CONTENT_TYPE.cache}"/></Types>`
    );
    replace(
      z,
      '/xl/pivotTables/_rels/pivotTable1.xml.rels',
      '</Relationships>',
      `<Relationship Id="rId2" Type="${PIVOT_REL.cache}" Target="../pivotCache/pivotCacheDefinition2.xml"/></Relationships>`
    );
  });

describe('the notice of an uncertain cache and of wrapped values', () => {
  test('an ambiguous cache keeps the stored output, never current', async () => {
    const viewer = await open(ambiguous(false));
    viewer.setActiveSheet(REPORT);
    expect(notice(viewer)).toMatchObject({ kind: 'stored', name: 'Sales', count: 2 });
    const message = text(notice(viewer));
    expect(message).toContain('shows stored values. The editor does not refresh pivot tables.');
    expect(message).not.toMatch(/\b(is|are) current\b/);
  });

  test('an invalid flag on either related cache part marks the report stale', async () => {
    const viewer = await open(ambiguous(true));
    viewer.setActiveSheet(REPORT);
    expect(notice(viewer)).toMatchObject({ kind: 'stale', name: 'Sales', reason: 'cache-invalid' });
    expect(notice(viewer)?.count).toBe(1);
  });

  test('with an ambiguous cache, an edit of any sheet that can hold the source says so', async () => {
    const viewer = await open(ambiguous(false));
    // E9 is outside the range that the first cache states: the source is not certain.
    expect(viewer.enterValue('1', { row: 8, col: 4 }).ok).toBe(true);
    expect(notice(viewer)).toMatchObject({
      kind: 'stale',
      name: 'Sales',
      sheet: 'Report',
      count: 1,
      reason: 'source-sheet-edited',
    });
    expect(text(notice(viewer))).toBe(
      'The pivot table Sales on Report may be out of date. An edit changed a possible source sheet. The editor shows stored values.'
    );
    // With no certain source, the preview compares sheet parts, not cells. An undo makes new
    // parts, so the report stays stale: a conservative answer, never a current one.
    expect(viewer.undo().ok).toBe(true);
    viewer.setActiveSheet(DATA);
    expect(notice(viewer)).toMatchObject({ kind: 'stale', reason: 'source-sheet-edited' });
  });

  test('a source by a defined name is not certain either', async () => {
    const viewer = await open(PIVOT_REPORT_CASES['named-source']());
    expect(viewer.enterValue('1', { row: 8, col: 4 }).ok).toBe(true);
    expect(notice(viewer)).toMatchObject({ kind: 'stale', reason: 'source-sheet-edited' });
  });

  test('a wrapped output value is output that the editor cannot read, never stored or current', async () => {
    const viewer = await open(
      edited((z) => replace(z, '/xl/worksheets/sheet2.xml', '<v>60</v>', wrap('<v>60</v>')))
    );
    viewer.setActiveSheet(REPORT);
    // The reading application selects the content of `mc:AlternateContent` (ECMA-376 Part 3), so
    // the preview cannot resolve the stored result: `wrapped-output`, `unavailable`.
    expect(notice(viewer)).toEqual({
      kind: 'unavailable',
      name: 'Sales',
      sheet: 'Report',
      count: 1,
      reason: null,
      otherStale: 0,
    });
    expect(text(notice(viewer))).toBe(
      'The pivot table Sales on Report has unreadable output. The grid shows the stored cells. Saving keeps the pivot table.'
    );
    // After a source edit, `Filtered` can be out of date. The notice shows the most urgent state,
    // so it names `Filtered`; `Sales` stays unavailable in the preview, never stored or stale.
    viewer.setActiveSheet(DATA);
    expect(viewer.enterValue('25', { row: 1, col: 2 }).ok).toBe(true);
    viewer.setActiveSheet(REPORT);
    expect(notice(viewer)).toMatchObject({ kind: 'stale', name: 'Filtered', count: 1 });
  });

  test('clearing a wrapped source value is a source edit', async () => {
    const viewer = await open(
      edited((z) => replace(z, '/xl/worksheets/sheet1.xml', '<v>10</v>', wrap('<v>10</v>')))
    );
    viewer.select({ row: 1, col: 2 });
    expect(viewer.clearValues().ok).toBe(true);
    expect(notice(viewer)).toMatchObject({ kind: 'stale', reason: 'source-edited', count: 2 });
  });
});

/**
 * `n` report sheets `Report1` to `Report<n>`, each with its own report and cache over
 * `Data!A1:C4` (one bound cache for each report, 18.2.17). With `missingLast`, the last report has
 * no stored output.
 */
function perSheetReports(n: number, missingLast = false): Uint8Array {
  const zip = readZip(buildPivotWorkbook({ reports: [SALES] }));
  if (!zip.ok) throw new Error(zip.reason);
  const xml = (name: string) => new TextDecoder().decode(zip.entries.get(name)!);
  const rowsOf = (name: string) => xml(name).split('<sheetData>')[1]!.split('</sheetData>')[0]!;
  const enc = (t: string) => new TextEncoder().encode(t);
  const cache = xml(CACHE);
  const table = xml('/xl/pivotTables/pivotTable1.xml');
  const rels = xml('/xl/pivotTables/_rels/pivotTable1.xml.rels');
  const extraParts: [string, string, Uint8Array, string?][] = [];
  const sheets: { name: string; rows: string; rels?: (readonly [string, string, string])[] }[] = [
    { name: 'Data', rows: rowsOf('/xl/worksheets/sheet1.xml') },
  ];
  const listed: string[] = [];
  for (let i = 1; i <= n; i += 1) {
    extraParts.push([
      `xl/pivotCache/pivotCacheDefinition${i}.xml`,
      PIVOT_CONTENT_TYPE.cache,
      enc(cache.replace(' r:id="rId1"', '')),
      PIVOT_REL.cache,
    ]);
    listed.push(`<pivotCache cacheId="${i}" r:id="rIdX${extraParts.length}"/>`);
    const body = table.replace('cacheId="5"', `cacheId="${i}"`).replace('"Sales"', `"Sales${i}"`);
    extraParts.push([`xl/pivotTables/pivotTable${i}.xml`, PIVOT_CONTENT_TYPE.table, enc(body)]);
    extraParts.push([
      `xl/pivotTables/_rels/pivotTable${i}.xml.rels`,
      '',
      enc(rels.replace('Definition1', `Definition${i}`)),
    ]);
    sheets.push({
      name: `Report${i}`,
      rows: missingLast && i === n ? '' : rowsOf('/xl/worksheets/sheet2.xml'),
      rels: [['rIdP1', PIVOT_REL.table, `../pivotTables/pivotTable${i}.xml`]],
    });
  }
  return buildXlsx({
    sheets,
    afterCalcPr: `<pivotCaches>${listed.join('')}</pivotCaches>`,
    extraParts,
  });
}

describe('escaped sheet names (ST_Xstring)', () => {
  /**
   * The worked case with the source sheet named `workbookName` in `CT_Sheet/@name` (18.2.19) and
   * `sourceName` in `CT_WorksheetSource/@sheet` (18.10.1.95), both as written in the file. Both
   * attributes are `ST_Xstring` (22.9.2.19).
   */
  const renamed = (workbookName: string, sourceName: string) =>
    edited((z) => {
      replace(z, '/xl/workbook.xml', 'name="Data"', `name="${workbookName}"`);
      replace(z, CACHE, 'sheet="Data"', `sheet="${sourceName}"`);
    });

  for (const name of ['Data_x0041_', 'East_x0020_', 'Q4_x002F_', 'Qty_x005F_x0041_']) {
    test(`a source edit shows on the source sheet ${name}, written ${encodeXstring(name)}`, async () => {
      const wire = encodeXstring(name);
      const viewer = await open(renamed(wire, wire));
      // The tab holds the raw `@name`; the cache states the same name, decoded by the preview.
      expect(viewer.snapshot().sheets[DATA]?.name).toBe(wire);
      expect(viewer.enterValue('25', { row: 1, col: 2 }).ok).toBe(true);
      expect(notice(viewer)).toEqual({
        kind: 'stale',
        name: 'Sales',
        sheet: 'Report',
        count: 2,
        reason: 'source-edited',
        otherStale: 0,
      });
      viewer.setActiveSheet(REPORT);
      expect(notice(viewer)).toMatchObject({ kind: 'stale', count: 2, reason: 'source-edited' });
      expect(viewer.undo().ok).toBe(true);
      viewer.setActiveSheet(DATA);
      expect(notice(viewer)).toBeNull();
    });
  }

  test('two spellings of one name match, and the decoded name is not decoded twice', async () => {
    // `_x0044_ata` decodes to `Data`, as the cache states it in plain text.
    const same = await open(renamed('_x0044_ata', 'Data'));
    expect(same.enterValue('25', { row: 1, col: 2 }).ok).toBe(true);
    expect(same.snapshot().pivotNotice).toMatchObject({ kind: 'stale', reason: 'source-edited' });
    same.destroy();
    // The cache names `DataA` (written `Data_x0041_`), which no sheet holds: the sheet is
    // `Data_x0041_` (written `Data_x005F_x0041_`). The source is not certain, so the notice
    // never says that the edit changed its source cells.
    const other = await open(renamed('Data_x005F_x0041_', 'Data_x0041_'));
    expect(other.enterValue('25', { row: 1, col: 2 }).ok).toBe(true);
    expect(other.snapshot().pivotNotice).toMatchObject({
      kind: 'stale',
      reason: 'source-sheet-edited',
    });
  });
});

describe('the provenance of a source edit and the sheets that it reaches', () => {
  const noCacheId = (to: string) =>
    edited((z) => replace(z, '/xl/pivotTables/pivotTable1.xml', ' cacheId="5"', to));

  test('a report with no cache id, or one that does not read, has no certain source', async () => {
    for (const to of ['', ' cacheId="bad"']) {
      const viewer = await open(noCacheId(to));
      // E9 is outside the range that the cache states; the preview counts any sheet edit.
      expect(viewer.enterValue('1', { row: 8, col: 4 }).ok).toBe(true);
      expect([to, notice(viewer)]).toEqual([
        to,
        {
          kind: 'stale',
          name: 'Sales',
          sheet: 'Report',
          count: 1,
          reason: 'source-sheet-edited',
          otherStale: 0,
        },
      ]);
      expect(text(notice(viewer))).toContain('An edit changed a possible source sheet');
    }
  });

  test('a source edit does not replace the own state of a sheet that cannot hold the source', async () => {
    const viewer = await open(perSheetReports(2, true));
    viewer.setActiveSheet(2);
    expect(notice(viewer)).toMatchObject({ kind: 'missing', name: 'Sales2', otherStale: 0 });
    viewer.setActiveSheet(0);
    expect(viewer.enterValue('25', { row: 1, col: 2 }).ok).toBe(true);
    // The source sheet shows the report that the edit can have made stale.
    expect(notice(viewer)).toEqual({
      kind: 'stale',
      name: 'Sales1',
      sheet: 'Report1',
      count: 1,
      reason: 'source-edited',
      otherStale: 0,
    });
    // Report2 cannot hold the source of Sales1: it keeps its own missing output.
    viewer.setActiveSheet(2);
    expect(notice(viewer)).toEqual({
      kind: 'missing',
      name: 'Sales2',
      sheet: 'Report2',
      count: 1,
      reason: null,
      otherStale: 0,
    });
    viewer.setActiveSheet(1);
    expect(notice(viewer)).toMatchObject({ kind: 'stale', name: 'Sales1', count: 1 });
  });

  test('one summary for each preview: the work grows with the reports, not with sheets times reports', async () => {
    for (const n of [4, 16, 64]) {
      const viewer = await open(perSheetReports(n));
      viewer.setActiveSheet(0);
      expect(viewer.enterValue('25', { row: 1, col: 2 }).ok).toBe(true);
      noticeWork.reset();
      for (let i = 1; i <= n; i += 1) {
        viewer.setActiveSheet(i);
        expect(notice(viewer)).toMatchObject({ kind: 'stale', name: `Sales${i}`, count: 1 });
      }
      viewer.setActiveSheet(0);
      expect(notice(viewer)).toMatchObject({ kind: 'stale', name: 'Sales1', count: n });
      // The preview of the revision was summarized once, at the edit; no sheet reads it again.
      expect([n, noticeWork.snapshot()]).toEqual([
        n,
        { summaries: 0, reportsVisited: 0, cachesVisited: 0, cacheIdsVisited: 0 },
      ]);
      viewer.destroy();
    }
  });

  test('a summary reads every listed cache id once across reports that name the last id', () => {
    const read = readXlsx(buildPivotWorkbook());
    if (!read.ok) throw new Error(read.error.reason);
    const base = pivotTablePreview(read.pkg);
    for (const n of [4, 16, 64]) {
      const ids = Array.from({ length: n }, (_, i) => i + 1);
      const cache = { ...base.caches[0]!, cacheIds: ids };
      const report: PivotTableReport = {
        ...base.tables[0]!,
        state: 'stale',
        stale: ['source-edited'],
        cacheId: n,
      };
      const preview = {
        ...base,
        tables: Array.from({ length: n }, () => ({ ...report })),
        caches: [cache],
      };
      noticeWork.reset();
      expect(pivotNoticeOf(preview, 'Data')).toMatchObject({ reason: 'source-edited', count: n });
      expect(pivotNoticeOf(preview, 'Report')).toMatchObject({ reason: 'source-edited', count: n });
      expect(noticeWork.snapshot()).toEqual({
        summaries: 1,
        reportsVisited: n,
        cachesVisited: 1,
        cacheIdsVisited: n,
      });
    }
  });

  test('a summary visits each report and each cache once', () => {
    const read = readXlsx(perSheetReports(32));
    if (!read.ok) throw new Error(read.error.reason);
    const p = pivotTablePreview(read.pkg, { opened: read.pkg });
    noticeWork.reset();
    for (let i = 1; i <= 32; i += 1) pivotNoticeOf(p, `Report${i}`);
    expect(noticeWork.snapshot()).toEqual({
      summaries: 1,
      reportsVisited: 32,
      cachesVisited: 32,
      cacheIdsVisited: 32,
    });
  });
});

describe('the work of the notice', () => {
  test('a workbook with no pivot table reads no preview after the open', async () => {
    const viewer = await open(
      buildXlsx({ sheets: [{ name: 'S', rows: row(1, [c('A1', 1), c('B1', 2)]) }] })
    );
    work.reset();
    viewer.select({ row: 0, col: 1 });
    expect(viewer.enterValue('3', { row: 0, col: 0 }).ok).toBe(true);
    expect(viewer.undo().ok).toBe(true);
    expect(viewer.addSheet().ok).toBe(true);
    expect(notice(viewer)).toBeNull();
    expect(work.snapshot().previews).toBe(0);
    expect(work.snapshot().sheetPartsChecked).toBe(0);
  });

  test('a selection change reads no preview; an edit builds one, bounded by its ranges', async () => {
    const viewer = await open(buildPivotWorkbook());
    viewer.setActiveSheet(REPORT);
    work.reset();
    for (let r = 0; r < 8; r += 1) viewer.select({ row: r, col: 1 });
    viewer.setActiveSheet(DATA);
    expect(work.snapshot().previews).toBe(0);
    expect(viewer.enterValue('25', { row: 1, col: 2 }).ok).toBe(true);
    const counts = work.snapshot();
    expect(counts.previews).toBe(1);
    // The source range A1:C4 holds 12 stored cells; the output parts did not change.
    expect(counts.comparedCells).toBe(12);
    expect(counts.recordsPartsRead).toBe(0);
  });
});

describe('the notice text and the status strip', () => {
  const report = (over: Partial<PivotTableReport>): PivotTableReport =>
    ({
      name: 'R',
      sheet: 'S',
      state: 'unverified',
      stale: [],
      problems: [],
      ...over,
    }) as PivotTableReport;
  const preview = (tables: PivotTableReport[]): PivotTablePreview =>
    ({ tables, caches: [], problems: [] }) as PivotTablePreview;

  test('the own reports give the state; an uncertain source edit adds to every sheet', () => {
    const p = preview([
      report({ name: 'A', sheet: 'S', state: 'missing' }),
      report({ name: 'B', sheet: 'S', state: 'unavailable' }),
      report({ name: 'C', sheet: 'T', state: 'stale', stale: ['cache-invalid'] }),
      // No cache: the source is not certain, so any sheet can hold it.
      report({ name: 'D', sheet: 'T', state: 'stale', stale: ['source-edited'] }),
    ]);
    expect(pivotNoticeOf(p, 'S')).toEqual({
      kind: 'unavailable',
      name: 'B',
      sheet: 'S',
      count: 1,
      reason: null,
      otherStale: 1,
    });
    expect(text(pivotNoticeOf(p, 'S'))).toEndWith(
      ' 1 pivot table on another sheet can also be out of date. This sheet can contain source cells.'
    );
    expect(pivotNoticeOf(p, 'T')).toMatchObject({ kind: 'stale', name: 'C', count: 2 });
    expect(pivotNoticeOf(p, 'U')).toMatchObject({
      kind: 'stale',
      name: 'D',
      count: 1,
      reason: 'source-sheet-edited',
    });
    const q = preview([
      report({ name: 'A', sheet: 'S', state: 'missing' }),
      report({ name: 'B', sheet: 'S', state: 'unavailable' }),
    ]);
    expect(pivotNoticeOf(q, 'S')).toMatchObject({ kind: 'unavailable', name: 'B' });
    expect(pivotNoticeOf(q, 'T')).toBeNull();
  });

  test('a name from the file shows no format control, and a report with no name says so', () => {
    const named: PivotNotice = {
      kind: 'unavailable',
      name: 'Sa\u202Eles',
      sheet: 'Rep\u2066ort',
      count: 1,
      reason: null,
      otherStale: 0,
    };
    expect(text(named)).toBe(
      'The pivot table Sales on Report has unreadable output. The grid shows the stored cells. Saving keeps the pivot table.'
    );
    expect(text({ ...named, name: '', count: 3 })).toBe(
      'An unnamed pivot table on Report has unreadable output. The grid shows the stored cells. Saving keeps the pivot table. 2 other pivot tables have output that the editor cannot read.'
    );
  });

  test('each stale reason has its words, and each kind has a brief text', () => {
    const base: PivotNotice = {
      kind: 'stale',
      name: 'R',
      sheet: 'S',
      count: 1,
      reason: null,
      otherStale: 0,
    };
    expect(text({ ...base, reason: 'source-edited' })).toContain(
      'An edit may have changed its source cells'
    );
    expect(text({ ...base, reason: 'source-formula' })).toContain(
      'A source formula may give a different result'
    );
    expect(text({ ...base, reason: 'output-edited' })).toContain(
      'An edit may have changed its stored values'
    );
    for (const kind of ['stale', 'unavailable', 'missing', 'stored'] as const)
      expect(pivotNoticeText({ ...base, kind }, englishText).brief).not.toBe('');
  });

  test('the strip shows the notice after the stale-results notice, short when another shows', async () => {
    const viewer = await open(buildPivotWorkbook({ reports: [{ ...SALES, output: undefined }] }));
    viewer.setActiveSheet(REPORT);
    const view = statusView(statusSlice(viewer.snapshot()), false, englishText);
    if (view.kind !== 'strip') throw new Error(view.kind);
    expect(view.notices.map((n) => n.id)).toEqual([
      'pasteBelowTable',
      'formulaReplaced',
      'textEntry',
      'stale',
      'pivot',
      'filter',
      'protected',
      'conditionalHidden',
      'pastLimit',
      'viewWaits',
      'insertSteps',
      'rowsBelowFilter',
    ]);
    const pivot = view.notices[4]!;
    expect(pivot).toMatchObject({
      on: true,
      short: false,
      brief: 'A pivot table has no stored cells.',
    });
    const waits = statusView(statusSlice(viewer.snapshot()), true, englishText);
    if (waits.kind !== 'strip') throw new Error(waits.kind);
    expect(waits.notices[9]).toMatchObject({ id: 'viewWaits', on: true, short: true });
    // With no pivot table, the notice is mounted with no text.
    viewer.setActiveSheet(DATA);
    const none = statusView(statusSlice(viewer.snapshot()), false, englishText);
    if (none.kind !== 'strip') throw new Error(none.kind);
    expect(none.notices[4]).toMatchObject({ id: 'pivot', on: false, text: '' });
  });
});
