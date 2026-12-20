// Focused controls for the lexical forms and the relationship ids of the pivot reader (change
// `workbook-pivot-tables`, task 1.3). The W3C XML Schema `collapse` facet removes only space,
// tab, carriage return, and line feed; the no-break space (U+00A0), the narrow no-break space
// (U+202F), and other space characters stay, so a value padded with them is not valid. The
// relationship `Id` is an `xsd:ID` (`opc-relationships.xsd`, ECMA-376 Part 2); a reference
// (`r:id`, `ST_RelationshipId`) is an `xsd:string`.

import { describe, expect, test } from 'bun:test';
import { readZip, writeZip } from '@eigenpal/ooxml-core';
import {
  buildPivotWorkbook,
  PIVOT_CONTENT_TYPE,
  PIVOT_REL,
} from '../../../../../scripts/fixtures/pivot-report-cases.ts';
import { readXlsx, type XlsxPackage } from '../index.ts';
import {
  xmlTrim,
  xsBoolean,
  xsDateTime,
  xsDouble,
  xsId,
  xsInt,
  xsUnsignedInt,
} from '../pivot/pivot-lexical.ts';
import { pivotTablePreview } from '../pivot/pivot-preview.ts';
import { readPivotCacheRecords } from '../pivot/pivot-records.ts';

const CACHE = '/xl/pivotCache/pivotCacheDefinition1.xml';
const REPORT = '/xl/pivotTables/pivotTable1.xml';
const CACHE_RELS = '/xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels';
const WORKBOOK = '/xl/workbook.xml';
const WORKBOOK_RELS = '/xl/_rels/workbook.xml.rels';
const TYPES = '/[Content_Types].xml';

const NBSP = '\u00A0';
const NNBSP = '\u202F';
/** Space characters that `String.prototype.trim` removes and `collapse` keeps. */
const NOT_XML_SPACE = [NBSP, NNBSP, '\u2028', '\uFEFF', '\u3000', '\u2003'];
/** The XML whitespace characters. */
const XML_SPACE = [' ', '\t', '\r', '\n'];

type Zip = Map<string, Uint8Array>;
const text = (z: Zip, name: string) => new TextDecoder().decode(z.get(name)!);
const put = (z: Zip, name: string, value: string) => z.set(name, new TextEncoder().encode(value));
function replace(z: Zip, name: string, from: string, to: string) {
  const was = text(z, name);
  if (was.split(from).length !== 2) throw new Error(`${from} is not once in ${name}`);
  put(z, name, was.replace(from, to));
}
const rel = (id: string, type: string, target: string) =>
  `<Relationship Id="${id}" Type="${type}" Target="${target}"/>`;
const addRel = (z: Zip, name: string, xml: string) =>
  replace(z, name, '</Relationships>', `${xml}</Relationships>`);

function open(edit: (z: Zip) => void): XlsxPackage {
  const zip = readZip(buildPivotWorkbook());
  if (!zip.ok) throw new Error(zip.reason);
  const z: Zip = new Map(zip.entries);
  edit(z);
  const read = readXlsx(writeZip(z));
  if (!read.ok) throw new Error(read.error.reason);
  return read.pkg;
}

/** Characters as code points, so a failed check names them. */
const shown = (s: string) =>
  [...s].map((c) => (c.charCodeAt(0) > 126 ? `U+${c.charCodeAt(0).toString(16)}` : c)).join('');

describe('the collapse facet removes XML whitespace only', () => {
  test('xmlTrim removes space, tab, carriage return, and line feed, and nothing else', () => {
    for (const w of XML_SPACE) expect(xmlTrim(`${w}a b${w}${w}`)).toBe('a b');
    for (const w of NOT_XML_SPACE) expect(shown(xmlTrim(`${w}a${w}`))).toBe(shown(`${w}a${w}`));
    expect(xmlTrim(undefined)).toBeUndefined();
  });

  test('every typed reader accepts XML whitespace padding and refuses other padding', () => {
    const readers: [string, (raw: string) => unknown, string, unknown][] = [
      ['xsd:boolean', xsBoolean, 'true', true],
      ['xsd:int', xsInt, '-0012', -12],
      ['xsd:unsignedInt', xsUnsignedInt, '+0007', 7],
      ['xsd:double', xsDouble, '1.5E2', 150],
      ['xsd:dateTime', xsDateTime, '2024-02-29T00:00:00Z', '2024-02-29T00:00:00Z'],
      ['xsd:ID', xsId, 'rId1', 'rId1'],
    ];
    for (const [type, read, value, want] of readers) {
      for (const w of XML_SPACE)
        expect([type, shown(w), read(`${w}${value}${w}`)]).toEqual([type, shown(w), want]);
      for (const w of NOT_XML_SPACE) {
        // U+FEFF is a name character of XML 1.0 (fifth edition), so it can be part of an ID; it
        // is checked below.
        if (type === 'xsd:ID' && w === '\uFEFF') continue;
        expect([type, shown(w), read(`${w}${value}`)]).toEqual([type, shown(w), undefined]);
        expect([type, shown(w), read(`${value}${w}`)]).toEqual([type, shown(w), undefined]);
      }
    }
  });
});

describe('xsd:ID', () => {
  test('an NCName after collapse is valid, also with letters outside ASCII', () => {
    for (const id of ['rId1', '_r', 'r.1-x_y', 'Ïd1', '関係1', 'r\u00B7d'])
      expect(xsId(id)).toBe(id);
    expect(xsId(' \trId1\n ')).toBe('rId1');
    // Not removed as padding: it stays part of the value, which `isNcName` accepts.
    expect(xsId('\uFEFFrId1')).toBe('\uFEFFrId1');
  });

  test('an empty, padded with another space, digit-first, spaced, or prefixed value is not', () => {
    for (const id of [
      '',
      '   ',
      '1rId',
      '-r',
      '.r',
      'r Id',
      'r\tId',
      'r:Id1',
      `rId1${NBSP}`,
      `${NNBSP}rId1`,
      `r${NBSP}Id`,
      NBSP,
    ])
      expect([shown(id), xsId(id)]).toEqual([shown(id), undefined]);
  });
});

describe('the records relationship by id', () => {
  const records = (pkg: XlsxPackage) => pivotTablePreview(pkg).caches[0]!.definition!.records;
  const withId = (id: string) => (z: Zip) => replace(z, CACHE_RELS, 'Id="rId1"', `Id="${id}"`);

  test('a valid Id padded with XML whitespace names its value', () => {
    const pkg = open(withId('  rId1 '));
    expect(records(pkg)).toBe('stored');
    const read = readPivotCacheRecords(pkg, CACHE);
    expect(read.ok && read.records.length).toBe(3);
  });

  test('an Id and a reference with letters outside ASCII match', () => {
    const pkg = open((z) => {
      withId('関係1')(z);
      replace(z, CACHE, 'r:id="rId1"', 'r:id="関係1"');
    });
    expect(records(pkg)).toBe('stored');
  });

  test('a malformed Id makes the lookup ambiguous, and the read refuses', () => {
    for (const id of [
      '  ',
      '1rId1',
      'rId 1',
      'r:Id1',
      `rId1${NBSP}`,
      `rId1${NNBSP}`,
      `${NBSP}rId1`,
    ]) {
      const pkg = open(withId(id));
      expect([shown(id), records(pkg)]).toEqual([shown(id), 'ambiguous']);
      expect(readPivotCacheRecords(pkg, CACHE)).toEqual({ ok: false, reason: 'ambiguous-records' });
    }
  });

  test('a malformed Id of another relationship of the part makes the lookup ambiguous', () => {
    const pkg = open((z) =>
      addRel(z, CACHE_RELS, rel(`x${NBSP}`, PIVOT_REL.records, 'pivotCacheRecords1.xml'))
    );
    expect(records(pkg)).toBe('ambiguous');
  });

  test('two Ids that collapse to one value are ambiguous, also when one does not resolve', () => {
    const padded = open((z) =>
      addRel(z, CACHE_RELS, rel(' rId1 ', PIVOT_REL.records, 'pivotCacheRecords1.xml'))
    );
    expect(records(padded)).toBe('ambiguous');
    // The package reader drops a relationship whose target leaves the package; the index reads it.
    const dropped = open((z) =>
      addRel(z, CACHE_RELS, rel('rId1', PIVOT_REL.records, '../../../../outside.xml'))
    );
    expect(records(dropped)).toBe('ambiguous');
  });

  test('a reference that is not exactly an NCName is ambiguous; an unknown one names nothing', () => {
    for (const ref of [' rId1', 'rId1 ', `rId1${NBSP}`, ''])
      expect([
        shown(ref),
        records(open((z) => replace(z, CACHE, 'r:id="rId1"', `r:id="${ref}"`))),
      ]).toEqual([shown(ref), 'ambiguous']);
    expect(records(open((z) => replace(z, CACHE, 'r:id="rId1"', 'r:id="rId7"')))).toBe(
      'unavailable'
    );
  });
});

describe('the workbook cache relationship by id', () => {
  const listed = (pkg: XlsxPackage) => pivotTablePreview(pkg).problems;
  const withId = (id: string) => (z: Zip) => replace(z, WORKBOOK_RELS, 'Id="rIdX1"', `Id="${id}"`);

  test('a padded or non-ASCII valid Id lists the cache', () => {
    expect(listed(open(withId('\trIdX1 ')))).toEqual([]);
    expect(
      listed(
        open((z) => {
          withId('キャッシュ')(z);
          replace(z, WORKBOOK, 'r:id="rIdX1"', 'r:id="キャッシュ"');
        })
      )
    ).toEqual([]);
  });

  test('a malformed Id anywhere in the workbook relationships lists no cache part', () => {
    for (const id of ['1rIdX1', 'rId X1', `rIdX1${NNBSP}`])
      expect([shown(id), listed(open(withId(id)))]).toEqual([
        shown(id),
        [{ code: 'unlisted-part', cacheId: 5 }],
      ]);
    const other = open((z) => replace(z, WORKBOOK_RELS, 'Id="rId3"', 'Id="r:3"'));
    expect(listed(other)).toEqual([{ code: 'unlisted-part', cacheId: 5 }]);
  });
});

describe('string values with padding', () => {
  test('a content type padded with another space character is not the pivot type', () => {
    const typed = (pad: string) =>
      pivotTablePreview(
        open((z) =>
          replace(
            z,
            TYPES,
            `"${PIVOT_CONTENT_TYPE.cache}"`,
            `"${pad}${PIVOT_CONTENT_TYPE.cache}${pad}"`
          )
        )
      ).caches[0]!.failure;
    expect(typed(' ')).toBeUndefined();
    expect(typed(NBSP)).toBe('wrong-type');
  });

  test('a padded source type is outside the enumeration, so the source is uncertain', () => {
    // `ST_SourceType` (18.18.75) restricts `xsd:string`: whitespace is kept.
    const source = pivotTablePreview(
      open((z) => replace(z, CACHE, 'type="worksheet"', 'type=" worksheet "'))
    ).caches[0]!.definition!.source;
    expect(source).toMatchObject({ type: 'unknown', availability: 'uncertain' });
  });

  test('a range reference keeps its range with XML whitespace, and loses it with another space', () => {
    const sourceOf = (ref: string) =>
      pivotTablePreview(open((z) => replace(z, CACHE, 'ref="A1:C4"', `ref="${ref}"`))).caches[0]!
        .definition!.source.availability;
    expect(sourceOf(' A1:C4 ')).toBe('workbook');
    expect(sourceOf(`A1:C4${NBSP}`)).toBe('uncertain');
    const locationOf = (ref: string) =>
      pivotTablePreview(
        open((z) => replace(z, REPORT, 'ref="A3:D7"', `ref="${ref}"`))
      ).tables[0]!.problems.map((p) => p.code);
    expect(locationOf(' A3:D7 ')).toEqual([]);
    expect(locationOf(`${NNBSP}A3:D7`)).toEqual(['bad-location']);
  });
});
