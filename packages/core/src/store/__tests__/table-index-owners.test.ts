// Owners and schema forms of the table index (change `workbook-table-editing`, task 1.1): two
// worksheet parts that share one root object, the `ST_Ref` forms of a table and filter area
// (ECMA-376 Part 1, 18.18.62 and 18.17.2.3.1), relationship ids as `xsd:ID` (Part 2, 6.5.3.4),
// the expanded root names of the relationship part (Part 2, 6.5.3.3) and the Styles part (Part 1,
// 18.8.39), and the content type of a Table Definition part (Part 1, 12.3.21) in the formula
// scope.

import { describe, expect, test } from 'bun:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { buildXlsx, NS_R, type FixtureWorkbook } from '../../../../../scripts/fixtures/builder.ts';
import {
  itemsTableXml,
  tablePreviewWorkbook,
} from '../../../../../scripts/fixtures/table-cases.ts';
import { readXlsx, type PackagePart, type XlsxPackage } from '../package/package.ts';
import { saveXlsx } from '../package-write/save.ts';
import { formulaScope } from '../formula/references.ts';
import {
  sheetTables,
  tableRange,
  tableSheetCacheTestHooks,
  workbookTables,
  type TableProblemCode,
} from '../workbook/table-index.ts';
import { workbookIndex } from '../workbook/workbook-index.ts';
import { isTableContentType, TABLE_CONTENT_TYPE } from '../workbook/table-types.ts';
import { tableWorkTestRecorder } from '../workbook/table-work.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';

const SHEET = '/xl/worksheets/sheet1.xml';
const TABLE_REL = `${NS_R}/table`;

function read(bytes: Uint8Array): XlsxPackage {
  const out = readXlsx(bytes);
  if (!out.ok) throw new Error(JSON.stringify(out.error));
  return out.pkg;
}
const open = (wb: FixtureWorkbook) => read(buildXlsx(wb));
const codes = (st: { problems: readonly { code: TableProblemCode }[] }) =>
  st.problems.map((p) => p.code);

/** The workbook bytes with one entry changed by `edit`. */
function withEntry(path: string, edit: (text: string) => string): XlsxPackage {
  const files = unzipSync(buildXlsx(tablePreviewWorkbook()));
  files[path] = strToU8(edit(strFromU8(files[path]!)));
  return read(zipSync(files));
}

describe('worksheet parts that share one root object', () => {
  test('each worksheet part reports its own name, and the saved bytes do not change', () => {
    const w = tablePreviewWorkbook();
    const normal = open({
      sheets: ['First', 'Second', 'Third'].map((name) => ({ ...w.sheets[1]!, name })),
    });
    const second = normal.parts.get('/xl/worksheets/sheet2.xml') as PackagePart & { kind: 'xml' };
    const third = normal.parts.get('/xl/worksheets/sheet3.xml') as PackagePart & { kind: 'xml' };
    expect(second.xml.root).toEqual(third.xml.root);
    const shared: XlsxPackage = {
      ...normal,
      parts: new Map(normal.parts).set(second.partName, {
        ...second,
        xml: { ...second.xml, root: third.xml.root },
      }),
    };
    const names = (pkg: XlsxPackage) => workbookTables(pkg).sheets.map((s) => s.sheetPart);
    const all = [
      '/xl/worksheets/sheet1.xml',
      '/xl/worksheets/sheet2.xml',
      '/xl/worksheets/sheet3.xml',
    ];
    expect(names(normal)).toEqual(all);
    // Read the third sheet first, so its result is the cached one for the shared root.
    expect(sheetTables(shared, '/xl/worksheets/sheet3.xml').sheetPart).toBe(third.partName);
    expect(names(shared)).toEqual(all);
    expect(sheetTables(shared, second.partName).filter?.range).toEqual([0, 0, 3, 1]);
    expect(Buffer.from(saveXlsx(shared)).equals(Buffer.from(saveXlsx(normal)))).toBe(true);
  });
});

describe('ST_Ref forms (18.18.62, 18.17.2.3.1)', () => {
  test('lower case, absolute ends and leading zeros name the same area', () => {
    for (const ref of ['A1:D6', 'a1:d6', '$A$1:$D$6', 'A$1:$d6', 'A001:D006', 'D6:A1']) {
      expect(tableRange(ref)).toEqual([0, 0, 5, 3]);
    }
    expect(tableRange('xfd1048576')).toEqual([1_048_575, 16_383, 1_048_575, 16_383]);
    expect(tableRange(`A${'0'.repeat(4096)}1:B2`)).toEqual([0, 0, 1, 1]);
    for (const ref of [
      '',
      'A1:',
      ':A1',
      'A1:B2:C3',
      'A0',
      'XFE1',
      'A1048577',
      'A:A',
      '1:1',
      ' A1',
      'A1 ',
      '$$A1',
      'A$$1',
      'AAAA1',
      'A1.5',
    ]) {
      expect(tableRange(ref)).toBeUndefined();
    }
  });

  test('a long text is refused with no split and at most two reads of each character', () => {
    const text = `A1:${':'.repeat(1 << 16)}`;
    let reads = 0;
    let splits = 0;
    const probe = {
      length: text.length,
      indexOf: (s: string, from?: number) => {
        reads += text.length - (from ?? 0);
        return text.indexOf(s, from);
      },
      charCodeAt: (i: number) => {
        reads += 1;
        return text.charCodeAt(i);
      },
      split: () => {
        splits += 1;
        return [];
      },
    } as unknown as string;
    expect(tableRange(probe)).toBeUndefined();
    expect(splits).toBe(0);
    expect(reads).toBeLessThanOrEqual(2 * text.length);
  });

  test('a table and filter area in another A1 spelling keeps the table and its buttons', () => {
    for (const [table, filter] of [
      ['a1:d6', 'A1:D5'],
      ['A1:D6', 'a1:d5'],
      ['$A$1:$D$6', 'A1:D5'],
      ['A001:D006', 'A001:D005'],
    ] as const) {
      const xml = itemsTableXml()
        .replace('ref="A1:D6"', `ref="${table}"`)
        .replace('ref="A1:D5"', `ref="${filter}"`);
      const st = sheetTables(open(tablePreviewWorkbook({ items: xml })), SHEET);
      expect(codes(st)).toEqual([]);
      const items = st.tables.find((t) => t.displayName === 'Items');
      expect(items?.range).toEqual([0, 0, 5, 3]);
      expect(items?.filter?.buttons).toEqual({ row: 0, left: 0, right: 3 });
    }
  });
});

describe('relationship ids are xsd:ID (Part 2, 6.5.3.4)', () => {
  const withRels = (ids: readonly string[]) => {
    const w = tablePreviewWorkbook();
    const rels = ids.map(
      (id, i) => [id, TABLE_REL, i === 1 ? '../../../bad.xml' : '../tables/table1.xml'] as const
    );
    return sheetTables(
      open({
        ...w,
        sheets: [{ ...w.sheets[0]!, rels: [...rels, w.sheets[0]!.rels![1]!] }, w.sheets[1]!],
      }),
      SHEET
    );
  };

  test('a padded id is the collapsed id', () => {
    for (const id of ['   rIdT1  ', '\trIdT1\n']) {
      const st = withRels([id]);
      expect(codes(st)).toEqual([]);
      expect(st.tables.map((t) => t.partName)).toEqual([
        '/xl/tables/table1.xml',
        '/xl/tables/table2.xml',
      ]);
    }
  });

  test('two ids that differ only in whitespace are a duplicate, also with an invalid target', () => {
    for (const ids of [
      ['rIdT1', '   rIdT1  '],
      ['  rIdT1', 'rIdT1'],
      ['rIdT1', 'rIdT1'],
    ]) {
      const st = withRels(ids);
      expect(st.problems).toEqual([{ code: 'duplicate-relationship-id', relId: 'rIdT1' }]);
      expect(st.tables.map((t) => t.partName)).toEqual(['/xl/tables/table2.xml']);
    }
  });

  /** The workbook with `x:tablePart/@r:id` of Items set to `ref` (none when undefined) and the
   * `@Id` of its relationship set to `id`, both as written. */
  const withIds = (ref: string | undefined, id: string, second?: string) => {
    const files = unzipSync(buildXlsx(tablePreviewWorkbook()));
    const sheet = 'xl/worksheets/sheet1.xml';
    const rels = 'xl/worksheets/_rels/sheet1.xml.rels';
    files[sheet] = strToU8(
      strFromU8(files[sheet]!).replace('r:id="rIdT1"', ref === undefined ? '' : `r:id="${ref}"`)
    );
    let text = strFromU8(files[rels]!).replace('Id="rIdT1"', `Id="${id}"`);
    // A second relationship with the id `second` and an invalid target.
    if (second !== undefined)
      text = text.replace(
        '</Relationships>',
        `<Relationship Id="${second}" Type="${TABLE_REL}" Target="../../../bad.xml"/></Relationships>`
      );
    files[rels] = strToU8(text);
    return sheetTables(read(zipSync(files)), SHEET);
  };

  test('an id that is an NCName after the collapse names its relationship', () => {
    for (const [ref, id] of [
      ['rIdT1', 'rIdT1'],
      ['Åä很', '  Åä很  '],
      ['_123.aa-b', ' _123.aa-b '],
    ] as const) {
      const st = withIds(ref, id);
      expect(codes(st)).toEqual([]);
      expect(st.tables.map((t) => [t.displayName, t.relId])).toEqual([
        ['Items', ref],
        ['Rates', 'rIdT2'],
      ]);
    }
  });

  test('a blank id, an inner space, a leading digit or hyphen, and a colon name nothing', () => {
    for (const [ref, id] of [
      ['', '  '],
      [undefined, '  '],
      ['a b', 'a    b'],
      ['0004', '0004'],
      ['-1', '-1'],
      ['id:t', 'id:t'],
      // `@r:id` is an `xsd:string`: a padded `@r:id` is not the id `rIdT1`.
      [' rIdT1', 'rIdT1'],
    ] as const) {
      const st = withIds(ref, id);
      expect(st.problems).toEqual([{ code: 'missing-part', relId: ref ?? '' }]);
      expect(st.tables.map((t) => t.displayName)).toEqual(['Rates']);
    }
  });

  test('a missing @r:id names no relationship, even one with a blank id', () => {
    for (const id of ['rIdT1', '', '  ']) {
      const st = withIds(undefined, id);
      expect(st.problems).toEqual([{ code: 'missing-part', relId: '' }]);
      expect(st.tables.map((t) => t.displayName)).toEqual(['Rates']);
    }
  });

  test('two invalid ids are not a duplicate, and a valid duplicate still is', () => {
    for (const id of ['0004', 'id:t', '  ']) {
      const ref = id.trim();
      expect(withIds(ref, id, id).problems).toEqual([{ code: 'missing-part', relId: ref }]);
    }
    expect(withIds('rIdT1', 'rIdT1', ' rIdT1\n').problems).toEqual([
      { code: 'duplicate-relationship-id', relId: 'rIdT1' },
    ]);
    expect(codes(withIds('rIdT1', 'rIdT1', 'rId T1'))).toEqual([]);
    const mixed = withRels(['rIdT1', 'rId T1']);
    expect(codes(mixed)).toEqual([]);
    expect(mixed.tables.map((t) => t.partName)).toEqual([
      '/xl/tables/table1.xml',
      '/xl/tables/table2.xml',
    ]);
    expect(codes(withRels(['rIdT1', '\trIdT1 ']))).toEqual(['duplicate-relationship-id']);
  });
});

describe('expanded root names', () => {
  const foreign = (tag: string) => (text: string) =>
    text.replace(`<${tag} `, `<z:${tag} xmlns:z="urn:opaque" `).replace(`</${tag}>`, `</z:${tag}>`);

  test('a relationship part with a foreign root has no relationship (Part 2, 6.5.3.3)', () => {
    const pkg = withEntry('xl/worksheets/_rels/sheet1.xml.rels', foreign('Relationships'));
    const st = sheetTables(pkg, SHEET);
    expect(st.tables).toEqual([]);
    expect(codes(st)).toEqual(['missing-part', 'missing-part']);
  });

  test('a Styles part with a foreign root gives no table style bands (Part 1, 18.8.39)', () => {
    const control = sheetTables(open(tablePreviewWorkbook()), SHEET).tables[0]?.style;
    expect(control).toMatchObject({ source: 'workbook', rowBands: [2, 1] });
    const st = sheetTables(withEntry('xl/styles.xml', foreign('styleSheet')), SHEET);
    expect(st.tables[0]?.style).toMatchObject({ source: 'implied', rowBands: [1, 1] });
  });
});

describe('the content type of a Table Definition part (Part 1, 12.3.21)', () => {
  test('the formula scope folds case, as the table index does', () => {
    for (const fold of [
      (s: string) => s,
      (s: string) => s.toLowerCase(),
      (s: string) => s.toUpperCase(),
    ]) {
      const w = tablePreviewWorkbook();
      const pkg = open({
        ...w,
        extraParts: w.extraParts!.map(([path, type, bytes]) => [path, fold(type), bytes] as const),
      });
      expect(sheetTables(pkg, SHEET).tables.map((t) => t.displayName)).toEqual(['Items', 'Rates']);
      expect([...formulaScope(pkg).tables]).toEqual(['ITEMS', 'RATES']);
    }
  });
});

describe('style facts work', () => {
  const rec = tableWorkTestRecorder();
  const caches = tableSheetCacheTestHooks();
  const style = () => {
    const { styleFactsBuilds, styleFactsHits, sheetBuilds } = rec.snapshot();
    return { styleFactsBuilds, styleFactsHits, sheetBuilds };
  };

  test('fresh input builds the style facts once, and a second sheet build hits', () => {
    const pkg = open(tablePreviewWorkbook());
    rec.reset();
    sheetTables(pkg, SHEET);
    expect(style()).toEqual({ styleFactsBuilds: 1, styleFactsHits: 0, sheetBuilds: 1 });
    rec.reset();
    sheetTables(pkg, SHEET);
    expect(style()).toEqual({ styleFactsBuilds: 0, styleFactsHits: 0, sheetBuilds: 0 });
    caches.clear();
    rec.reset();
    sheetTables(pkg, SHEET);
    expect(style()).toEqual({ styleFactsBuilds: 0, styleFactsHits: 1, sheetBuilds: 1 });
    caches.clearStyleFacts();
    expect(caches.styleStats().entries).toBe(0);
    caches.clear();
    rec.reset();
    sheetTables(pkg, SHEET);
    expect(style()).toEqual({ styleFactsBuilds: 1, styleFactsHits: 0, sheetBuilds: 1 });
    expect(caches.styleStats().entries).toBe(1);
  });

  test('a new Styles part object builds again, and an edit that keeps it does not', () => {
    const pkg = open(tablePreviewWorkbook());
    sheetTables(pkg, SHEET);
    // The caches key on the XML tree of the Styles part, which an edit of the part replaces.
    const stylesPart = workbookIndex(pkg)!.stylesPart!;
    const old = pkg.parts.get(stylesPart) as PackagePart & { kind: 'xml' };
    const replaced: XlsxPackage = {
      ...pkg,
      parts: new Map(pkg.parts).set(stylesPart, { ...old, xml: { ...old.xml } }),
    };
    rec.reset();
    sheetTables(replaced, SHEET);
    expect(style()).toEqual({ styleFactsBuilds: 1, styleFactsHits: 0, sheetBuilds: 1 });

    // The first text of the workbook adds a content type override, which builds the sheet index
    // again, and the Styles part stays the same object.
    const store = new WorkbookDocumentStore(pkg);
    const edit = store.transact([
      { op: 'setCellValue', sheet: 'Items', ref: 'A9', value: { type: 'string', value: 'x' } },
    ]);
    expect(edit.ok).toBe(true);
    rec.reset();
    sheetTables(store.package, SHEET);
    expect(style()).toEqual({ styleFactsBuilds: 0, styleFactsHits: 1, sheetBuilds: 1 });
  });

  test('a Styles part with a foreign root counts neither', () => {
    const pkg = withEntry('xl/styles.xml', (text) =>
      text
        .replace('<styleSheet ', '<z:styleSheet xmlns:z="urn:opaque" ')
        .replace('</styleSheet>', '</z:styleSheet>')
    );
    rec.reset();
    sheetTables(pkg, SHEET);
    expect(style()).toEqual({ styleFactsBuilds: 0, styleFactsHits: 0, sheetBuilds: 1 });
  });
});

describe('content type work', () => {
  const rec = tableWorkTestRecorder();

  test('the comparison folds ASCII case, ignores outer whitespace and checks length first', () => {
    const padded = `${' \t\n\r'.repeat(1 << 14)}${TABLE_CONTENT_TYPE.toUpperCase()}\n`;
    for (const type of [
      TABLE_CONTENT_TYPE,
      TABLE_CONTENT_TYPE.toUpperCase(),
      ` ${TABLE_CONTENT_TYPE}\t`,
      padded,
    ])
      expect(isTableContentType(type)).toBe(true);
    const sameLength = `${TABLE_CONTENT_TYPE.slice(0, -1)}X`;
    for (const type of ['', ' ', sameLength, `${TABLE_CONTENT_TYPE}x`, 'application/xml'])
      expect(isTableContentType(type)).toBe(false);
    // A long type of another length costs the reads of its two ends.
    const other = `application/vnd.example.${'extra'.repeat(4096)}`;
    let reads = 0;
    const probe = {
      length: other.length,
      charCodeAt: (i: number) => {
        reads += 1;
        return other.charCodeAt(i);
      },
    } as unknown as string;
    expect(isTableContentType(probe)).toBe(false);
    expect(reads).toBe(2);
  });

  /** A store over the preview workbook with `n` parts that share one `Default` content type. */
  const withExtras = (n: number, type: string) => {
    const files = unzipSync(buildXlsx(tablePreviewWorkbook()));
    const path = '[Content_Types].xml';
    files[path] = strToU8(
      strFromU8(files[path]!).replace(
        '</Types>',
        `<Default Extension="dat" ContentType="${type}"/></Types>`
      )
    );
    for (let i = 0; i < n; i += 1) files[`xl/extras/${i}.dat`] = strToU8('1');
    return new WorkbookDocumentStore(read(zipSync(files)));
  };

  test('repeated formula edits compare each distinct content type once, whatever the parts', () => {
    const counts: number[][] = [];
    for (const n of [4, 32]) {
      const store = withExtras(n, `application/vnd.example.${'extra'.repeat(n)}`);
      const perEdit: number[] = [];
      for (let k = 0; k < 3; k += 1) {
        const edit = store.transact([
          {
            op: 'setCellValue',
            sheet: 'Items',
            ref: 'K1',
            value: { type: 'formula', text: `A1+${k + 1}` },
          },
        ]);
        expect(edit.ok).toBe(true);
        rec.reset();
        expect([...formulaScope(store.package).tables]).toEqual(['ITEMS', 'RATES']);
        perEdit.push(rec.snapshot().contentTypeChecks);
      }
      counts.push(perEdit);
    }
    // The same count for 4 and 32 shared parts, and the same count for each edit.
    expect(counts[0]![0]).toBeGreaterThan(0);
    expect(counts[1]).toEqual(counts[0]);
    expect(new Set(counts[0]).size).toBe(1);
  });

  test('a sheet build compares each distinct content type of its table parts once', () => {
    const pkg = open(tablePreviewWorkbook());
    rec.reset();
    sheetTables(pkg, SHEET);
    const { contentTypeReads, contentTypeChecks } = rec.snapshot();
    expect(contentTypeReads).toBe(2);
    // Both table parts have the table content type, so one comparison serves both.
    expect(contentTypeChecks).toBe(1);
  });
});
