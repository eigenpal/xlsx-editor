// Table ops and Markup Compatibility content that a plain reader does not see (change
// `workbook-table-editing`, task 2.1). ECMA-376 Part 3: an element of an ignorable namespace
// (7.2) that `mc:ProcessContent` (7.3) names is unwrapped (9.2), and `mc:AlternateContent` (7.5)
// gives one `mc:Choice` (7.6) or its `mc:Fallback` (7.7) (9.3). The checks read namespace names,
// so a prefix alias is the same content. Each refusal has a control that passes: content of
// another namespace with nothing that the op changes stays whole.
//
// The fixture: table `Fruit` is `S!A1:B3` (`CT_Table`, Part 1, 18.5.1.2) with columns `Item` and
// `Qty`; `S!D1` holds `SUM(B2:B3)` (`x:f`, 18.3.1.40); sheets `S`, `Plain` and `Other`
// (`x:sheet`, 18.2.19, in `x:sheets`, 18.2.20).

import { describe, expect, test } from 'bun:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { buildXlsx, type FixtureWorkbook } from '../../../../../scripts/fixtures/builder.ts';
import { canonicalPackageFingerprint, readXlsx, type XlsxPackage } from '../package/package.ts';
import { saveXlsx } from '../package-write/save.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import type { WorkbookOp } from '../store/ops.ts';
import { MAX_CARRIER_READINGS } from '../table-edit/carrier-text.ts';
import { fruitWorkbook, fruitXml, tablesOn } from './table-edit-helpers.ts';

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
/** An element of an ignorable namespace that `mc:ProcessContent` names. */
const wrap = (body: string, prefix = 'mc') =>
  `<add:wrapper xmlns:add="urn:example:added" xmlns:${prefix}="${MC}" ${prefix}:Ignorable="add" ${prefix}:ProcessContent="add:wrapper">${body}</add:wrapper>`;
/** An `mc:AlternateContent` whose `mc:Choice` requires a namespace that no reader knows. */
const alt = (choice: string, fallback: string, prefix = 'mc') =>
  `<${prefix}:AlternateContent xmlns:${prefix}="${MC}" xmlns:foo="urn:example:opt"><${prefix}:Choice Requires="foo">${choice}</${prefix}:Choice><${prefix}:Fallback>${fallback}</${prefix}:Fallback></${prefix}:AlternateContent>`;
/**
 * An `mc:AlternateContent` with an ignorable child beside its branches (Part 3, 7.5 allows one)
 * that holds `body`, and branches that hold none.
 */
const beside = (body: string) =>
  `<mc:AlternateContent xmlns:mc="${MC}" xmlns:add="urn:example:added" mc:Ignorable="add" mc:ProcessContent="add:wrapper"><add:wrapper>${body}</add:wrapper><mc:Choice Requires="add"/><mc:Fallback/></mc:AlternateContent>`;
/** An ignorable note with no SpreadsheetML content, kept as it is. */
const NOTE = `<add:note xmlns:add="urn:example:added" xmlns:mc="${MC}" mc:Ignorable="add">kept</add:note>`;

const SELECT = { sheet: 'S', table: 'Fruit' } as const;
const renameQty: WorkbookOp = { op: 'renameTableColumn', ...SELECT, column: 5, name: 'Count' };
const createNotes: WorkbookOp = {
  op: 'createTable',
  sheet: 'S',
  ref: 'C1:C3',
  name: 'Notes',
  hasHeaders: true,
};
const enlarge: WorkbookOp = { op: 'resizeTable', ...SELECT, ref: 'A1:C3' };
const remove: WorkbookOp = { op: 'deleteTable', ...SELECT, confirm: 'delete-values' };

function open(bytes: Uint8Array): XlsxPackage {
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

/** The fixture with an edit of one part of its bytes. */
function build(wb: FixtureWorkbook, part?: string, edit?: (xml: string) => string): XlsxPackage {
  const files = unzipSync(buildXlsx(wb));
  if (part && edit) {
    const xml = strFromU8(files[part]!);
    const next = edit(xml);
    expect(next).not.toBe(xml);
    files[part] = strToU8(next);
  }
  return open(zipSync(files));
}

/** The code of the refusal of `op`, or `ok`. A refusal leaves the package as it was. */
function outcome(pkg: XlsxPackage, op: WorkbookOp): string {
  const store = new WorkbookDocumentStore(pkg);
  const before = canonicalPackageFingerprint(store.package);
  const r = store.transact([op]);
  if (!r.ok) {
    expect(canonicalPackageFingerprint(store.package)).toBe(before);
    return `${r.rejection.code} ${r.rejection.subject}`;
  }
  return 'ok';
}

/** The package after `op`, which must apply, with its save and reopen. */
function applied(pkg: XlsxPackage, op: WorkbookOp): XlsxPackage {
  const store = new WorkbookDocumentStore(pkg);
  const r = store.transact([op]);
  if (!r.ok) throw new Error(JSON.stringify(r.rejection));
  return open(saveXlsx(store.package));
}

const sheetXml = (pkg: XlsxPackage) =>
  strFromU8(unzipSync(saveXlsx(pkg))['xl/worksheets/sheet1.xml']!);

/** The fixture with the cell `D1` given `content` in place of its formula and value. */
function withD1(content: string): XlsxPackage {
  const wb = fruitWorkbook();
  const sheet = wb.sheets[0]!;
  const rows = sheet.rows.replace(/<c r="D1".*?<\/c>/, `<c r="D1">${content}</c>`);
  expect(rows).not.toBe(sheet.rows);
  return build({ ...wb, sheets: [{ ...sheet, rows }, ...wb.sheets.slice(1)] });
}

describe('formula text inside Markup Compatibility content (Part 3, 9.2, 9.3)', () => {
  const NAMES = 'SUM(Fruit[Qty])';
  const OTHER = 'SUM(B2:B3)';
  const forms: readonly (readonly [string, string])[] = [
    ['plain', NAMES],
    ['a processed wrapper', wrap(NAMES)],
    ['a processed wrapper with an alias prefix', wrap(NAMES, 'q')],
    ['a Choice', alt(NAMES, OTHER)],
    ['a Fallback', alt(OTHER, NAMES)],
    ['a wrapper in a Choice', alt(wrap(NAMES), OTHER)],
    ['an alternate in a wrapper, with an alias prefix', wrap(alt(OTHER, NAMES, 'm2'))],
    ['text split by a wrapper', `SUM(${wrap('Fruit')}[Qty])`],
  ];

  for (const [name, text] of forms) {
    test(`a cell formula: ${name}`, () => {
      expect(outcome(withD1(`<f>${text}</f><v>8</v>`), renameQty)).toBe('table-reference S!D1');
    });

    test(`a defined name: ${name}`, () => {
      const wb: FixtureWorkbook = {
        ...fruitWorkbook(),
        definedNames: `<definedName name="AName">${text}</definedName>`,
      };
      expect(outcome(build(wb), renameQty)).toBe('table-reference defined name AName');
    });
  }

  test('a rule formula in a processed wrapper', () => {
    const wb = fruitWorkbook();
    const rule = `<conditionalFormatting sqref="F1"><cfRule type="expression" priority="1"><formula>${wrap('Fruit[Qty]')}&gt;3</formula></cfRule></conditionalFormatting>`;
    const pkg = build({
      ...wb,
      sheets: [{ ...wb.sheets[0]!, afterMerges: rule }, ...wb.sheets.slice(1)],
    });
    expect(outcome(pkg, renameQty)).toBe('table-reference S!F1');
  });

  test('a table formula in a processed wrapper', () => {
    const table = fruitXml().replace(
      '<tableColumn id="1" name="Item"/>',
      `<tableColumn id="1" name="Item"><calculatedColumnFormula>${wrap('Fruit[Qty]')}</calculatedColumnFormula></tableColumn>`
    );
    expect(outcome(build(fruitWorkbook({ table })), renameQty)).toMatch(/^table-reference /);
  });

  test('controls: wrapped text that names no table applies, and keeps the wrapper whole', () => {
    const content = `<f>${wrap(OTHER)}</f><v>8</v>`;
    const after = applied(withD1(content), renameQty);
    expect(tablesOn(after, 'S')[0]!.columns.map((c) => c.name)).toEqual(['Item', 'Count']);
    expect(sheetXml(after)).toContain(`<c r="D1">${content}</c>`);
    expect(outcome(withD1(`<f>${alt(OTHER, OTHER)}</f><v>8</v>`), renameQty)).toBe('ok');
    expect(outcome(withD1(`<f>${OTHER}${NOTE}</f><v>8</v>`), renameQty)).toBe('ok');
  });

  test(`more than ${MAX_CARRIER_READINGS} readings refuse as text that does not read`, () => {
    // Each wrapper is read removed or unwrapped: five give 32 texts.
    const many = Array.from({ length: 5 }, (_, i) => wrap(String(i))).join('');
    const store = new WorkbookDocumentStore(withD1(`<f>${many}</f><v>8</v>`));
    const r = store.transact([renameQty]);
    expect(r.ok ? 'ok' : r.rejection.detail).toContain('more readings than the check reads');
    // Four give 16 texts, which the check reads.
    const four = Array.from({ length: 4 }, (_, i) => wrap(String(i))).join('');
    expect(outcome(withD1(`<f>${four}</f><v>8</v>`), renameQty)).toBe('ok');
  });
});

describe('a sheet listed inside Markup Compatibility content (18.2.20)', () => {
  const book = 'xl/workbook.xml';
  const wrapPlain = (w: (s: string) => string) => (xml: string) =>
    xml.replace(/<sheet name="Plain"[^>]*\/>/, (s) => w(s));

  for (const [name, w] of [
    ['a processed wrapper', (s: string) => wrap(s)],
    ['a processed wrapper with an alias prefix', (s: string) => wrap(s, 'q')],
    ['an alternate', (s: string) => alt(s, s)],
    ['a wrapper in a Choice', (s: string) => alt(wrap(s), '')],
  ] as const)
    test(`every table op refuses: ${name}`, () => {
      const pkg = build(fruitWorkbook(), book, wrapPlain(w));
      for (const op of [renameQty, createNotes, remove])
        expect(outcome(pkg, op)).toBe('table-unverified /xl/workbook.xml');
    });

  test('a sheet list inside a wrapper of the workbook refuses', () => {
    const pkg = build(fruitWorkbook(), book, (xml) =>
      xml.replace(/<sheets>.*?<\/sheets>/, (s) => wrap(s))
    );
    expect(outcome(pkg, renameQty)).toBe('table-unverified /xl/workbook.xml');
  });

  test('control: a note with no SpreadsheetML content in the list stays, and the op applies', () => {
    const pkg = build(fruitWorkbook(), book, (xml) => xml.replace('</sheets>', `${NOTE}</sheets>`));
    expect(outcome(pkg, renameQty)).toBe('ok');
  });
});

describe('an array formula inside a processed wrapper (18.3.1.40)', () => {
  /** The fixture with an array master in `at`, over `ref`, given in `w`. */
  function arrayAt(at: string, ref: string, w: (s: string) => string): XlsxPackage {
    const wb = fruitWorkbook();
    const sheet = wb.sheets[0]!;
    const master = `<c r="${at}">${w(`<f t="array" ref="${ref}">B2:B3</f>`)}<v>3</v></c>`;
    const rows = sheet.rows
      .replace(/<c r="C2".*?<\/c>/, at === 'C2' ? master : '$&')
      .replace(/(<row r="2".*?)<\/row>/, at === 'C2' ? '$1</row>' : `$1${master}</row>`)
      .replace(/<c r="B3".*?<\/c>/, '$&<c r="C3"><v>5</v></c>');
    return build({ ...wb, sheets: [{ ...sheet, rows }, ...wb.sheets.slice(1)] });
  }

  for (const [name, w] of [
    ['a processed wrapper', (s: string) => wrap(s)],
    ['a processed wrapper in a Choice', (s: string) => alt(wrap(s), s)],
    ['a processed wrapper in a processed wrapper', (s: string) => wrap(wrap(s))],
    ['an ignorable child beside the branches of an alternate', beside],
  ] as const)
    test(`a new or a larger table refuses to meet it: ${name}`, () => {
      const pkg = arrayAt('C2', 'C2:C3', w);
      expect(outcome(pkg, createNotes)).toBe('table-overlap S!C2:C3');
      expect(outcome(pkg, enlarge)).toBe('table-overlap S!C2:C3');
    });

  test('control: a wrapped array range beside the table applies', () => {
    const pkg = arrayAt('E2', 'E2:E3', (s) => wrap(s));
    expect(outcome(pkg, createNotes)).toBe('ok');
    expect(outcome(pkg, enlarge)).toBe('ok');
  });
});

describe('a shared formula follower inside a processed wrapper (18.3.1.40)', () => {
  /** `B2` is the master of `B2:B4` (`E2`), `B3` a direct follower, `B4` a follower in `w`. */
  function shared(w: (s: string) => string, b3 = '<f t="shared" si="0"/>'): XlsxPackage {
    const wb = fruitWorkbook();
    const sheet = wb.sheets[0]!;
    const rows =
      sheet.rows
        .replace(
          /<c r="B2".*?<\/c>/,
          '<c r="B2"><f t="shared" si="0" ref="B2:B4">E2</f><v>3</v></c>'
        )
        .replace(/<c r="B3".*?<\/c>/, `<c r="B3">${b3}<v>5</v></c>`)
        .replace(/(<row r="2".*?)<\/row>/, '$1<c r="E2"><v>3</v></c></row>')
        .replace(/(<row r="3".*?)<\/row>/, '$1<c r="E3"><v>5</v></c></row>') +
      `<row r="4"><c r="B4">${w('<f t="shared" si="0"/>')}<v>8</v></c><c r="E4"><v>8</v></c></row>`;
    return build({ ...wb, sheets: [{ ...sheet, rows }, ...wb.sheets.slice(1)] });
  }

  for (const [name, w] of [
    ['a processed wrapper', (s: string) => wrap(s)],
    ['a processed wrapper with an alias prefix', (s: string) => wrap(s, 'q')],
    ['a processed wrapper in a Choice', (s: string) => alt(wrap(s), '')],
    ['an alternate in a processed wrapper', (s: string) => wrap(alt(s, s))],
    ['an ignorable child beside the branches of an alternate', beside],
  ] as const)
    test(`deleting the table with its master refuses: ${name}`, () => {
      expect(outcome(shared(w), remove)).toBe('shared-formula S!B2:B4');
    });

  test('a value edit of the master refuses when a processed wrapper holds a follower', () => {
    const pkg = shared((s) => s, wrap('<f t="shared" si="0"/>'));
    const set: WorkbookOp = {
      op: 'setCellValue',
      sheet: 'S',
      ref: 'B2',
      value: { type: 'number', value: 1 },
    };
    expect(outcome(pkg, set)).toBe('shared-formula S!B2:B4');
  });

  test('controls: a plain follower is unshared, and a wrapper with no formula stays whole', () => {
    const plain = applied(
      shared((s) => s),
      remove
    );
    expect(sheetXml(plain)).toContain('<c r="B4"><f>E4</f><v>8</v></c>');
    const note = applied(
      shared(() => NOTE),
      remove
    );
    expect(sheetXml(note)).toContain(`<c r="B4">${NOTE}<v>8</v></c>`);
  });
});

describe('a row formula of a rule or a validation outside the table (18.3.1.10, 18.3.1.32)', () => {
  const shrink: WorkbookOp = { op: 'resizeTable', ...SELECT, ref: 'A1:B2' };
  const enlargeRows: WorkbookOp = { op: 'appendTableRows', ...SELECT, count: 1 };
  const rule = (sqref: string, f: string) =>
    `<conditionalFormatting sqref="${sqref}"><cfRule type="expression" priority="1"><formula>${f}&gt;3</formula></cfRule></conditionalFormatting>`;
  const validation = (sqref: string, f: string) =>
    `<dataValidations count="1"><dataValidation type="custom" sqref="${sqref}"><formula1>${f}&gt;3</formula1></dataValidation></dataValidations>`;
  const on = (afterMerges: string) => {
    const wb = fruitWorkbook();
    return build({ ...wb, sheets: [{ ...wb.sheets[0]!, afterMerges }, ...wb.sheets.slice(1)] });
  };

  for (const [kind, make] of [
    ['rule', rule],
    ['validation', validation],
  ] as const) {
    test(`a ${kind} on a row that the resize removes refuses`, () => {
      expect(outcome(on(make('D3', 'Fruit[@Qty]')), shrink)).toBe('table-reference S!D3');
      expect(outcome(on(make('D2 D3', 'Fruit[@Qty]')), shrink)).toBe('table-reference S!D2 D3');
      expect(outcome(on(make('D4', 'Fruit[[#This Row],[Qty]]')), enlargeRows)).toBe(
        'table-reference S!D4'
      );
    });

    test(`controls: a ${kind} on a row that stays, or with no row item, applies`, () => {
      expect(outcome(on(make('D2', 'Fruit[@Qty]')), shrink)).toBe('ok');
      expect(outcome(on(make('D3', 'SUM(Fruit[Qty])')), shrink)).toBe('ok');
      expect(outcome(on(make('D3', '$B$3')), shrink)).toBe('ok');
    });
  }
});

describe('a header value inside Markup Compatibility content (18.3.1.96)', () => {
  // `x:v` is ST_Xstring text (22.9.2.19). An `mc:AlternateContent` (Part 3, 7.5) or a processed
  // wrapper (7.3) in it hides which text a consumer reads, so no column takes it as a name.
  const strings = Array.from({ length: 11 }, (_, i) => `<si><t>Notes${i}</t></si>`);
  function headerAt(t: 'n' | 's', value: string): XlsxPackage {
    const wb = fruitWorkbook();
    const sheet = wb.sheets[0]!;
    const rows = sheet.rows.replace(/<c r="C1".*?<\/c>/, `<c r="C1" t="${t}"><v>${value}</v></c>`);
    expect(rows).not.toBe(sheet.rows);
    const sheets = [{ ...sheet, rows }, ...wb.sheets.slice(1)];
    return build({ ...wb, sheets, ...(t === 's' ? { rawStrings: strings } : {}) });
  }
  const forms = {
    alternate: `1${alt('0', '0')}`,
    processed: `1${wrap('0')}`,
    'alias prefix': `1${alt('0', '0', 'm2')}`,
  } as const;

  for (const t of ['n', 's'] as const) {
    for (const [kind, value] of Object.entries(forms)) {
      test(`a ${t} header with text in ${kind} content refuses`, () => {
        const pkg = headerAt(t, value);
        expect(outcome(pkg, createNotes)).toBe('table-headers-invalid S!C1');
        expect(outcome(pkg, enlarge)).toBe('table-headers-invalid S!C1');
      });
    }

    test(`control: a plain ${t} header gives its caption`, () => {
      const pkg = headerAt(t, '10');
      const named = (op: WorkbookOp) =>
        tablesOn(applied(pkg, op), 'S').at(-1)?.columns.at(-1)?.name;
      const name = t === 's' ? 'Notes10' : '10';
      expect(named(createNotes)).toBe(name);
      expect(named(enlarge)).toBe(name);
      expect(sheetXml(applied(pkg, enlarge))).toContain('<c r="C1" t="' + t + '"');
    });
  }
});
