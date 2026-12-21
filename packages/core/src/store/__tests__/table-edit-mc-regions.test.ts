// Merged ranges, sheet filters and pivot cache sources inside Markup Compatibility content
// (change `workbook-table-editing`, task 2.1). `mc:AlternateContent` (ECMA-376 Part 3, 7.5) can
// hold a merge list (`x:mergeCells`, Part 1, 18.3.1.55), a merged range (`x:mergeCell`,
// 18.3.1.54), the sheet filter (`x:autoFilter`, 18.3.1.2) or a pivot cache source
// (`x:worksheetSource`, 18.10.1.95) in each branch. A consumer can read any branch, so a table
// never meets a wrapped merged range or filter, and a table edit that would change what a
// wrapped source names is refused. A wrapped one that does not meet the table refuses nothing.

import { describe, expect, test } from 'bun:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import type { FixtureWorkbook } from '../../../../../scripts/fixtures/builder.ts';
import { buildPivotWorkbook } from '../../../../../scripts/fixtures/pivot-report-cases.ts';
import { canonicalPackageFingerprint, readXlsx, type XlsxPackage } from '../package/package.ts';
import { saveXlsx } from '../package-write/save.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import type { OpRejection, WorkbookOp } from '../store/ops.ts';
import { fruitWorkbook, open, tablesOn } from './table-edit-helpers.ts';

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const OPT = 'urn:example:optional';
/** The forms of a wrapper: both branches, and one branch. */
const WRAPS: Readonly<Record<string, (x: string) => string>> = {
  'both branches': (x) =>
    `<mc:AlternateContent xmlns:mc="${MC}" xmlns:fo="${OPT}"><mc:Choice Requires="fo">${x}</mc:Choice><mc:Fallback>${x}</mc:Fallback></mc:AlternateContent>`,
  'mc:Choice only': (x) =>
    `<mc:AlternateContent xmlns:mc="${MC}" xmlns:fo="${OPT}"><mc:Choice Requires="fo">${x}</mc:Choice><mc:Fallback/></mc:AlternateContent>`,
  'mc:Fallback only': (x) =>
    `<mc:AlternateContent xmlns:mc="${MC}" xmlns:fo="urn:example:opt"><mc:Choice Requires="fo"/><mc:Fallback>${x}</mc:Fallback></mc:AlternateContent>`,
};

function outcome(pkg: XlsxPackage, op: WorkbookOp): string {
  const store = new WorkbookDocumentStore(pkg);
  const before = canonicalPackageFingerprint(store.package);
  const r = store.transact([op]);
  if (!r.ok) {
    expect(canonicalPackageFingerprint(store.package)).toBe(before);
    return r.rejection.code;
  }
  return 'ok';
}

/** The fruit workbook with `content` before the merges of `sheet`. */
function withContent(content: string, sheet = 'Other'): XlsxPackage {
  const wb = fruitWorkbook();
  const out: FixtureWorkbook = {
    ...wb,
    sheets: wb.sheets.map((s) => (s.name === sheet ? { ...s, beforeMerges: content } : s)),
  };
  return open(out);
}

const create = (ref = 'A1:B2'): WorkbookOp => ({
  op: 'createTable',
  sheet: 'Other',
  ref,
  name: 'Notes',
  hasHeaders: true,
});
const merges = (ref: string) => `<mergeCells count="1"><mergeCell ref="${ref}"/></mergeCells>`;
const filter = (ref: string) => `<autoFilter ref="${ref}"/>`;

// mc:ProcessContent (ECMA-376 Part 3, 7.3) identifies a wrapper by namespace and local name.
function foreign(local: string, child: string): string {
  return `<fo:${local} xmlns:fo="${OPT}" xmlns:mc="${MC}" mc:Ignorable="fo" mc:ProcessContent="fo:${local}">${child}</fo:${local}>`;
}

describe('a wrapped merged range or sheet filter', () => {
  test('a foreign wrapper can share a local name with a worksheet container', () => {
    for (const local of ['extLst', 'sheetData', 'customSheetView']) {
      expect(outcome(withContent(foreign(local, merges('B2:C2'))), create())).toBe('table-overlap');
      expect(outcome(withContent(foreign(local, filter('A1:B2'))), create())).toBe('table-overlap');
    }
  });

  test('the plain ones refuse', () => {
    expect(outcome(withContent(merges('B2:C2')), create())).toBe('table-overlap');
    expect(outcome(withContent(filter('A1:B2')), create())).toBe('table-overlap');
  });

  for (const [form, wrap] of Object.entries(WRAPS)) {
    test(`a merge list, ${form}: one that meets refuses, one that does not passes`, () => {
      expect(outcome(withContent(wrap(merges('B2:C2'))), create())).toBe('table-overlap');
      expect(outcome(withContent(wrap(merges('D5:E5'))), create())).toBe('ok');
    });
    test(`a merged range in the plain list, ${form}`, () => {
      const list = (ref: string) =>
        `<mergeCells count="1">${wrap(`<mergeCell ref="${ref}"/>`)}</mergeCells>`;
      expect(outcome(withContent(list('B2:C2')), create())).toBe('table-overlap');
      expect(outcome(withContent(list('D5:E5')), create())).toBe('ok');
    });
    test(`a sheet filter, ${form}`, () => {
      expect(outcome(withContent(wrap(filter('A1:B2'))), create())).toBe('table-overlap');
      expect(outcome(withContent(wrap(filter('D5:E6'))), create())).toBe('ok');
    });
  }

  test('the refusal names the wrapped range', () => {
    const store = new WorkbookDocumentStore(
      withContent(WRAPS['mc:Fallback only']!(merges('B2:C2')))
    );
    const r = store.transact([create()]);
    const rejection = (r as { rejection: OpRejection }).rejection;
    expect([rejection.subject, rejection.detail]).toEqual([
      'Other!B2:C2',
      'the merged range B2:C2 in an alternate form meets Other!A1:B2',
    ]);
  });

  test('a wrapped range that does not read refuses', () => {
    const wrap = WRAPS['both branches']!;
    expect(outcome(withContent(wrap(merges('B2:'))), create())).toBe('table-overlap');
    expect(outcome(withContent(wrap('<autoFilter/>')), create())).toBe('table-overlap');
  });

  test('the filter of a custom sheet view is not the sheet filter, wrapped or not', () => {
    const views =
      '<customSheetViews><customSheetView guid="{00000000-0000-0000-0000-000000000001}">' +
      `${filter('A1:B2')}</customSheetView></customSheetViews>`;
    expect(outcome(withContent(views), create())).toBe('ok');
    expect(outcome(withContent(WRAPS['both branches']!(views)), create())).toBe('ok');
  });

  test('a resize and an append meet a wrapped merged range too', () => {
    // `Fruit` is A1:B3 on `S`.
    const pkg = withContent(WRAPS['both branches']!(merges('C2:D2')), 'S');
    expect(outcome(pkg, { op: 'resizeTable', sheet: 'S', table: 'Fruit', ref: 'A1:C3' })).toBe(
      'table-overlap'
    );
    expect(outcome(pkg, { op: 'resizeTable', sheet: 'S', table: 'Fruit', ref: 'A1:B4' })).toBe(
      'ok'
    );
    const below = withContent(WRAPS['both branches']!(merges('A4:B4')), 'S');
    expect(outcome(below, { op: 'appendTableRows', sheet: 'S', table: 'Fruit', count: 1 })).toBe(
      'table-overlap'
    );
    expect(tablesOn(below, 'S').map((t) => t.displayName)).toEqual(['Fruit']);
  });
});

describe('pivot cache sources', () => {
  const CACHE = 'xl/pivotCache/pivotCacheDefinition1.xml';
  // The pivot workbook with the table `SalesSource` over its source range `Data!A1:C4`.
  const base = (() => {
    const read = readXlsx(buildPivotWorkbook());
    if (!read.ok) throw new Error(JSON.stringify(read.error));
    const store = new WorkbookDocumentStore(read.pkg);
    const r = store.transact([
      { op: 'createTable', sheet: 'Data', ref: 'A1:C4', name: 'SalesSource', hasHeaders: true },
    ]);
    if (!r.ok) throw new Error(JSON.stringify(r.rejection));
    return saveXlsx(store.package);
  })();
  /** The workbook with `source` in place of the `x:cacheSource` of the cache. */
  const withSource = (
    source: string,
    {
      names = '',
      sheetName = 'Data',
      wrapField = false,
    }: { names?: string; sheetName?: string; wrapField?: boolean } = {}
  ): XlsxPackage => {
    const files = unzipSync(base);
    const book = 'xl/workbook.xml';
    if (sheetName !== 'Data')
      files[book] = strToU8(strFromU8(files[book]!).replace('name="Data"', `name="${sheetName}"`));
    if (names)
      files[book] = strToU8(
        strFromU8(files[book]!).replace(
          '</sheets>',
          () => `</sheets><definedNames>${names}</definedNames>`
        )
      );
    const text = strFromU8(files[CACHE]!);
    const next = text.replace(/<cacheSource[^>]*>[\s\S]*?<\/cacheSource>/, source);
    expect(next).not.toBe(text);
    files[CACHE] = strToU8(
      wrapField
        ? next.replace(/<cacheField\s[^>]*>[\s\S]*?<\/cacheField>/, WRAPS['both branches']!)
        : next
    );
    const read = readXlsx(zipSync(files));
    if (!read.ok) throw new Error(JSON.stringify(read.error));
    return read.pkg;
  };
  const cacheSource = (inner: string) => `<cacheSource type="worksheet">${inner}</cacheSource>`;
  const named = (name: string) => `<worksheetSource name="${name}"/>`;
  const ranged = (ref: string) => `<worksheetSource ref="${ref}" sheet="Data"/>`;
  const rangeSets = (items: string) =>
    `<cacheSource type="consolidation"><consolidation><rangeSets>${items}</rangeSets></consolidation></cacheSource>`;
  const rename = (name = 'Food'): WorkbookOp => ({
    op: 'renameTable',
    sheet: 'Data',
    table: 'SalesSource',
    name,
  });
  const renameColumn: WorkbookOp = {
    op: 'renameTableColumn',
    sheet: 'Data',
    table: 'SalesSource',
    column: 1,
    name: 'Zone',
  };

  test('a plain source that names the table refuses', () => {
    expect(outcome(withSource(cacheSource(named('SalesSource'))), rename())).toBe(
      'table-reference'
    );
  });

  // x:rangeSet (CT_RangeSet, ECMA-376 Part 1, 18.10.1.79) can name a table or a cell range.
  const overlap = '<rangeSet sheet="Data" ref="A1:C2"/>';
  const apart = '<rangeSet sheet="Data" ref="G1:I3"/>';

  test('a foreign wrapper keeps the ranges it contains in the check', () => {
    for (const local of ['extLst', 'sheetData', 'customSheetView']) {
      expect(outcome(withSource(rangeSets(foreign(local, overlap))), renameColumn)).toBe(
        'table-reference'
      );
      expect(outcome(withSource(rangeSets(foreign(local, apart))), renameColumn)).toBe('ok');
    }
  });

  test('an extension inside a real extension list does not supply a cache source', () => {
    const extension = `<extLst><ext uri="urn:test">${foreign('extLst', overlap)}</ext></extLst>`;
    const source = cacheSource(WRAPS['mc:Fallback only']!(extension));
    expect(outcome(withSource(source), renameColumn)).toBe('ok');
  });

  test('a range without a sheet can refer to the edited worksheet', () => {
    for (const form of [
      (ref: string) => cacheSource(`<worksheetSource ref="${ref}"/>`),
      (ref: string) => rangeSets(`<rangeSet ref="${ref}"/>`),
      (ref: string) => cacheSource(WRAPS['both branches']!(`<worksheetSource ref="${ref}"/>`)),
    ]) {
      expect(outcome(withSource(form('A1:C2')), renameColumn)).toBe('table-reference');
      expect(outcome(withSource(form('G1:I4')), renameColumn)).toBe('ok');
      expect(outcome(withSource(form('A1:C2')), rename())).toBe('ok');
    }
  });

  // A pivot source can name x:definedName (CT_DefinedName, ECMA-376 Part 1, 18.2.5).
  const definitions =
    '<definedName name="Regions">Data!$A$1:$C$4</definedName>' +
    '<definedName name="OtherRegions">Report!$A$1:$C$4</definedName>' +
    '<definedName name="Far">Data!$H$1:$H$4</definedName>';
  for (const [kind, form] of Object.entries({
    worksheet: (name: string) => cacheSource(named(name)),
    wrapped: (name: string) => cacheSource(WRAPS['both branches']!(named(name))),
    consolidation: (name: string) => rangeSets(`<rangeSet name="${name}"/>`),
  })) {
    test(`a ${kind} source checks the range of its defined name`, () => {
      const source = form('r_x0065_GIONS');
      const pkg = withSource(source, { names: definitions });
      expect(outcome(pkg, renameColumn)).toBe('table-reference');
      expect(outcome(pkg, rename())).toBe('ok');
      expect(outcome(withSource(form('Far'), { names: definitions }), renameColumn)).toBe('ok');
      expect(outcome(withSource(form('OtherRegions'), { names: definitions }), renameColumn)).toBe(
        'ok'
      );
      const alternate = WRAPS['mc:Fallback only']!(
        `<definedName name="R_x0065_gions" localSheetId="0">'D_x0061_ta'!$B$2</definedName>`
      );
      expect(outcome(withSource(source, { names: alternate }), renameColumn)).toBe(
        'table-reference'
      );
      const scoped = '<definedName name="Regions" localSheetId="1">Report!$D$1</definedName>';
      expect(outcome(withSource(source, { names: scoped + definitions }), renameColumn)).toBe(
        'table-reference'
      );
      const alias = '<definedName name="Chosen">Regions</definedName>';
      expect(
        outcome(withSource(form('Chosen'), { names: definitions + alias }), renameColumn)
      ).toBe('table-reference');
    });
  }

  // CT_PivotCacheDefinition (18.10.1.67) permits one x:cacheSource (CT_CacheSource,
  // 18.10.1.7). Check additional sources in malformed input in either order.
  const repeated = (item: string) => {
    const other = '<worksheetSource sheet="Report" ref="A1:C2"/>';
    return [
      cacheSource(other + item),
      cacheSource(item + other),
      cacheSource(other) + cacheSource(item),
      cacheSource(item) + cacheSource(other),
    ];
  };
  test('a second worksheet source can refer to the same table or its headings', () => {
    for (const source of repeated(ranged('A1:C2')))
      expect(outcome(withSource(source), renameColumn)).toBe('table-reference');
    for (const source of repeated(named('SalesSource')))
      expect(outcome(withSource(source), rename())).toBe('table-reference');
  });

  test('a second worksheet source can select only the first record', () => {
    const sort: WorkbookOp = {
      op: 'sortTable',
      sheet: 'Data',
      table: 'SalesSource',
      keys: [{ column: 1, descending: true }],
    };
    for (const source of repeated(ranged('A1:C2')))
      expect(outcome(withSource(source), sort)).toBe('table-reference');
    expect(outcome(withSource(cacheSource(named('SalesSource'))), sort)).toBe('ok');
    for (const source of repeated(named('SalesSource')))
      expect(outcome(withSource(source), sort)).toBe('table-reference');
    for (const source of repeated(ranged('A1:C4')))
      expect(outcome(withSource(source), sort)).toBe('ok');
  });

  test('a column change checks every consolidation range on the sheet', () => {
    const pkg = withSource(rangeSets(apart + overlap));
    expect(outcome(pkg, renameColumn)).toBe('table-reference');
    expect(outcome(pkg, rename())).toBe('ok');
    expect(outcome(withSource(rangeSets(apart)), renameColumn)).toBe('ok');
    const onOtherSheet = '<rangeSet sheet="Report" ref="A1:C2"/>';
    expect(outcome(withSource(rangeSets(onOtherSheet)), renameColumn)).toBe('ok');
  });

  test('a consolidation name binds both the existing name and the proposed name', () => {
    const pkg = withSource(rangeSets('<rangeSet name="salesSource"/>'));
    expect(outcome(pkg, rename())).toBe('table-reference');
    expect(outcome(pkg, { op: 'convertTableToRange', sheet: 'Data', table: 'SalesSource' })).toBe(
      'table-reference'
    );
    const other = withSource(rangeSets('<rangeSet name="Food"/>'));
    expect(outcome(other, rename())).toBe('table-reference');
    expect(outcome(other, rename('OtherName'))).toBe('ok');
  });

  // x:cacheFields (CT_CacheFields, 18.10.1.4) can contain x:cacheField (CT_CacheField, 18.10.1.3)
  // in alternate branches. The source can still select only the first record.
  test('a sort refuses an unreadable cache and a partial source without a sheet', () => {
    const sort: WorkbookOp = {
      op: 'sortTable',
      sheet: 'Data',
      table: 'SalesSource',
      keys: [{ column: 1, descending: true }],
    };
    const partial = cacheSource(ranged('A1:C2'));
    expect(outcome(withSource(partial, { wrapField: true }), sort)).toBe('table-reference');
    expect(outcome(withSource(cacheSource('<worksheetSource ref="A1:C2"/>')), sort)).toBe(
      'table-reference'
    );
    expect(outcome(withSource(cacheSource('<worksheetSource ref="A1:C4"/>')), sort)).toBe('ok');
    expect(outcome(withSource(rangeSets(foreign('extLst', overlap))), sort)).toBe(
      'table-reference'
    );
    expect(outcome(withSource(rangeSets(foreign('extLst', apart))), sort)).toBe('ok');
    expect(outcome(withSource(cacheSource(named('Regions')), { names: definitions }), sort)).toBe(
      'ok'
    );
    const subset = definitions.replace('$C$4', '$C$2');
    expect(outcome(withSource(cacheSource(named('Regions')), { names: subset }), sort)).toBe(
      'table-reference'
    );
  });

  test('a sort keeps each consolidation range over the same records', () => {
    const sort: WorkbookOp = {
      op: 'sortTable',
      sheet: 'Data',
      table: 'SalesSource',
      keys: [{ column: 1, descending: true }],
    };
    const fallback = WRAPS['mc:Fallback only']!;
    const partial = '<rangeSet sheet="D_x0061_ta" ref="A1:C2"/>';
    const all = '<rangeSet sheet="Data" ref="A1:C4"/>';
    expect(outcome(withSource(rangeSets(overlap)), sort)).toBe('table-reference');
    expect(outcome(withSource(rangeSets(all + fallback(partial))), sort)).toBe('table-reference');
    expect(outcome(withSource(rangeSets(all + apart)), sort)).toBe('ok');
    const source = '<worksheetSource sheet="D_x0061_ta" ref="A1:C2"/>';
    expect(outcome(withSource(cacheSource(fallback(source))), sort)).toBe('table-reference');
  });

  test('a sort compares the decoded cache and workbook sheet names once', () => {
    const sheet = 'D_x0061_ta';
    const sort: WorkbookOp = {
      op: 'sortTable',
      sheet,
      table: 'SalesSource',
      keys: [{ column: 1, descending: true }],
    };
    for (const source of [
      cacheSource(ranged('A1:C2')),
      cacheSource(WRAPS['mc:Fallback only']!(ranged('A1:C2'))),
      rangeSets(overlap),
    ]) {
      expect(outcome(withSource(source, { sheetName: sheet }), sort)).toBe('table-reference');
      const literal = source.replace('sheet="Data"', 'sheet="D_x005F_x0061_ta"');
      expect(outcome(withSource(literal, { sheetName: sheet }), sort)).toBe('ok');
    }
  });

  test('source names and sheet names decode one escape layer', () => {
    const wrap = WRAPS['mc:Fallback only']!;
    for (const source of [
      (name: string) => wrap(cacheSource(named(name))),
      (name: string) => rangeSets(`<rangeSet name="${name}"/>`),
    ]) {
      expect(outcome(withSource(source('S_x0061_lesSource')), rename())).toBe('table-reference');
      expect(outcome(withSource(source('S_x005F_x0061_lesSource')), rename())).toBe('ok');
    }
    const cell = 'sheet="D_x0061_ta" ref="A1:C2"';
    const sheet = cacheSource(wrap(`<worksheetSource ${cell}/>`));
    expect(outcome(withSource(sheet), renameColumn)).toBe('table-reference');
    const set = rangeSets(`<rangeSet ${cell}/>`);
    expect(outcome(withSource(set), renameColumn)).toBe('table-reference');
  });

  for (const [form, wrap] of Object.entries(WRAPS)) {
    test(`a consolidation range inside or outside the wrapper, ${form}`, () => {
      expect(outcome(withSource(rangeSets(wrap(overlap))), renameColumn)).toBe('table-reference');
      expect(outcome(withSource(wrap(rangeSets(overlap))), renameColumn)).toBe('table-reference');
      expect(outcome(withSource(rangeSets(wrap(apart))), renameColumn)).toBe('ok');
    });
    test(`a source inside the cache source, ${form}`, () => {
      expect(outcome(withSource(cacheSource(wrap(named('SalesSource')))), rename())).toBe(
        'table-reference'
      );
      expect(outcome(withSource(cacheSource(wrap(named('salessource')))), rename())).toBe(
        'table-reference'
      );
      expect(outcome(withSource(cacheSource(wrap(named('OtherName')))), rename())).toBe('ok');
    });
    test(`a wrapped cache source, ${form}`, () => {
      expect(outcome(withSource(wrap(cacheSource(named('SalesSource')))), rename())).toBe(
        'table-reference'
      );
      expect(outcome(withSource(wrap(cacheSource(named('OtherName')))), rename())).toBe('ok');
    });
    test(`a wrapped source range on the sheet, ${form}`, () => {
      // A column rename changes what a range over the header row reads; a table rename does not.
      expect(outcome(withSource(cacheSource(wrap(ranged('A1:C4')))), renameColumn)).toBe(
        'table-reference'
      );
      expect(outcome(withSource(wrap(cacheSource(ranged('B2:B3')))), renameColumn)).toBe(
        'table-reference'
      );
      expect(outcome(withSource(cacheSource(wrap(ranged('H1:H4')))), renameColumn)).toBe('ok');
      expect(outcome(withSource(cacheSource(wrap(ranged('A1:C4')))), rename())).toBe('ok');
      expect(outcome(withSource(cacheSource(wrap(ranged('A1:')))), renameColumn)).toBe(
        'table-reference'
      );
    });
  }

  test('the refusal names the cache part', () => {
    const pkg = withSource(cacheSource(WRAPS['mc:Fallback only']!(named('SalesSource'))));
    const store = new WorkbookDocumentStore(pkg);
    const r = store.transact([rename()]);
    const rejection = (r as { rejection: OpRejection }).rejection;
    expect([rejection.subject, rejection.detail]).toEqual([
      'a pivot table cache',
      `/${CACHE}: a source names the table SalesSource`,
    ]);
  });
});
