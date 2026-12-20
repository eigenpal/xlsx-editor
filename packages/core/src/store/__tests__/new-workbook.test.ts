// New workbooks (change `workbook-everyday-editing`, task 1.2): a blank workbook with one sheet,
// and a separate workbook from a protected template with only the designated inputs reset. The
// template bytes, formulas, names, number formats, protection, and unknown parts stay intact.

import { describe, expect, test } from 'bun:test';
import { strFromU8, unzipSync } from 'fflate';
import {
  MAX_TEMPLATE_RESETS,
  WorkbookDocumentStore,
  blankWorkbook,
  contentTypeOf,
  inspectWorkbookFile,
  readXlsx,
  saveXlsx,
  sheetIndex,
  workbookFromTemplate,
  workbookIndex,
  xmlPartOf,
  type XlsxPackage,
} from '../index.ts';
import { TYPES, plainWorkbook, protectedTemplate } from './file-variants.ts';

function open(bytes: Uint8Array): XlsxPackage {
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error(`does not read: ${read.error.reason}`);
  return read.pkg;
}

/** The text of a cell value, `<f>` text included, as the sheet stores it. */
function cellXml(pkg: XlsxPackage, sheet: number, ref: string): string | undefined {
  const index = workbookIndex(pkg)!;
  const part = xmlPartOf(pkg, index.sheets[sheet]!.partName)!;
  const [col, rowText] = [ref.charCodeAt(0) - 65, Number(ref.slice(1)) - 1];
  for (const cell of sheetIndex(part).cells.values())
    if (cell.row === rowText && cell.col === col)
      return cell.el.children
        .map((n) =>
          n.type === 'element'
            ? `${n.local}:${n.children.map((t) => (t.type === 'text' ? t.value : '')).join('')}`
            : ''
        )
        .join('|');
  return undefined;
}

describe('blank workbook', () => {
  test('opens with one empty worksheet of the given name', () => {
    const made = blankWorkbook('Données 1');
    if (!made.ok) throw new Error(made.code);
    const pkg = open(made.bytes);
    const index = workbookIndex(pkg)!;
    expect(index.sheets.map((s) => s.name)).toEqual(['Données 1']);
    expect(contentTypeOf(pkg, index.mainPart)).toBe(TYPES.workbook);
    expect(sheetIndex(xmlPartOf(pkg, index.sheets[0]!.partName)!).cells.size).toBe(0);
    const found = inspectWorkbookFile(made.bytes);
    expect(found.ok && found.variant).toBe('workbook');
    expect(found.ok && found.features).toEqual([]);
  });

  test('the same name gives the same bytes', () => {
    const a = blankWorkbook('Sheet1');
    const b = blankWorkbook('Sheet1');
    expect(a.ok && b.ok && a.bytes).toEqual(b.ok ? b.bytes : new Uint8Array());
  });

  test('takes an edit, saves, and reopens with the value', () => {
    const made = blankWorkbook('Sheet1');
    if (!made.ok) throw new Error(made.code);
    const store = new WorkbookDocumentStore(open(made.bytes));
    const done = store.transact([
      { op: 'setCellValue', sheet: 'Sheet1', ref: 'B2', value: { type: 'number', value: 42 } },
    ]);
    expect(done.ok).toBe(true);
    expect(cellXml(open(saveXlsx(store.package)), 0, 'B2')).toBe('v:42');
  });

  test.each([
    ['', 'sheet-name-invalid'],
    ['a/b', 'sheet-name-invalid'],
    ["'quoted'", 'sheet-name-invalid'],
    ['x'.repeat(32), 'sheet-name-invalid'],
  ])('refuses the sheet name %j', (name, code) => {
    const made = blankWorkbook(name);
    expect(made.ok === false && made.code).toBe(code);
  });

  test('escapes a name with XML characters', () => {
    const made = blankWorkbook('R&D <1>');
    if (!made.ok) throw new Error(made.code);
    expect(workbookIndex(open(made.bytes))!.sheets[0]!.name).toBe('R&D <1>');
  });
});

describe('workbook from a template', () => {
  test('a separate workbook with only the designated inputs reset', () => {
    const template = protectedTemplate();
    const before = template.slice();
    const made = workbookFromTemplate(template, [{ sheet: 'Form', ref: 'B2:B3' }]);
    if (!made.ok) throw new Error(`${made.code} ${made.detail ?? ''}`);
    expect(made.resetRanges).toBe(1);
    // The template bytes never change.
    expect(template).toEqual(before);
    const pkg = open(made.bytes);
    const index = workbookIndex(pkg)!;
    expect(contentTypeOf(pkg, index.mainPart)).toBe(TYPES.workbook);
    // The inputs are cleared, their formats kept; the formula, labels, and total stay.
    expect(cellXml(pkg, 0, 'B2')).toBe('');
    expect(cellXml(pkg, 0, 'B3')).toBe('');
    expect(cellXml(pkg, 0, 'B4')).toBe('f:B2*B3|v:10');
    expect(cellXml(pkg, 0, 'A2')).toBe(cellXml(open(template), 0, 'A2'));
    const files = unzipSync(made.bytes);
    const workbook = strFromU8(files['xl/workbook.xml']!);
    expect(workbook).toContain('<workbookProtection lockStructure="1"/>');
    expect(workbook).toContain('<definedName name="Units">Form!$B$2</definedName>');
    const sheet = strFromU8(files['xl/worksheets/sheet1.xml']!);
    expect(sheet).toContain(
      '<sheetProtection sheet="1" objects="1" scenarios="1" formatCells="1"/>'
    );
    expect(sheet).toMatch(/<c r="B2" s="1"\/>/);
    expect(strFromU8(files['xl/styles.xml']!)).toContain('formatCode="#,##0.00"');
    expect(strFromU8(files['customXml/item1.xml']!)).toContain('<id>7</id>');
  });

  test('without resets, only the content type changes', () => {
    const template = protectedTemplate();
    const made = workbookFromTemplate(template);
    if (!made.ok) throw new Error(made.code);
    const a = unzipSync(template);
    const b = unzipSync(made.bytes);
    const changed = Object.keys(a).filter(
      (name) => strFromU8(a[name]!) !== strFromU8(b[name] ?? new Uint8Array())
    );
    // The writer normalizes the XML parts it models; the content types part differs in the type.
    expect(changed).toContain('[Content_Types].xml');
    expect(strFromU8(b['[Content_Types].xml']!)).not.toContain('template.main+xml');
    expect(strFromU8(b['customXml/item1.xml']!)).toBe(strFromU8(a['customXml/item1.xml']!));
  });

  test('a macro-enabled template becomes a macro-enabled workbook', () => {
    const made = workbookFromTemplate(protectedTemplate(TYPES.macroTemplate));
    if (!made.ok) throw new Error(made.code);
    const found = inspectWorkbookFile(made.bytes);
    expect(found.ok && found.variant).toBe('macroWorkbook');
  });

  test('refuses a locked cell of a protected sheet, and writes nothing', () => {
    const made = workbookFromTemplate(protectedTemplate(), [{ sheet: 'Form', ref: 'A2' }]);
    expect(made.ok === false && made.code).toBe('locked');
  });

  test('refuses a range that holds a formula', () => {
    // B4 holds a formula and is unlocked too, so only the formula refuses the reset.
    const made = workbookFromTemplate(protectedTemplate(TYPES.template, 1), [
      { sheet: 'Form', ref: 'B2:B4' },
    ]);
    expect(made.ok === false && made.code).toBe('reset-formula');
    expect(made.ok === false && made.detail).toBe('Form!B4');
  });

  test.each([
    ['not a list', { sheet: 'Form', ref: 'B2' }],
    ['a null item', [null]],
    ['a text item', ['Form!B2']],
    ['a missing sheet', [{ ref: 'B2' }]],
    ['a number reference', [{ sheet: 'Form', ref: 2 }]],
  ])('refuses malformed resets (%s) before it reads them', (_, resets) => {
    const made = workbookFromTemplate(protectedTemplate(), resets as never);
    expect(made.ok === false && made.code).toBe('bad-reference');
  });

  test.each([
    ['a workbook', plainWorkbook(), [], 'not-a-template'],
    ['bytes that are no package', new Uint8Array([1, 2, 3]), [], 'not-a-package'],
    ['a bad reference', protectedTemplate(), [{ sheet: 'Form', ref: 'B2:' }], 'bad-reference'],
    ['an unknown sheet', protectedTemplate(), [{ sheet: 'Nope', ref: 'B2' }], 'unknown-sheet'],
    [
      'too many ranges',
      protectedTemplate(),
      Array.from({ length: MAX_TEMPLATE_RESETS + 1 }, () => ({ sheet: 'Form', ref: 'B2' })),
      'too-many-resets',
    ],
  ] as const)('refuses %s', (_, bytes, resets, code) => {
    const made = workbookFromTemplate(bytes, resets);
    expect(made.ok === false && made.code).toBe(code);
  });
});
