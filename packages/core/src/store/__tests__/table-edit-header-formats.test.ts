// The caption of a header cell is the text that the cell shows (change `workbook-table-editing`,
// task 2.1; `x:tableColumn/@name`, `CT_TableColumn`, ECMA-376 Part 1, 18.5.1.3). The cell format
// (`x:xf` of `x:cellXfs`, 18.8.10 and 18.8.45; `x:numFmt`, 18.8.30, in `x:numFmts`, 18.8.31) can
// decorate or hide a text and show a number in another form, and a style sheet with Markup
// Compatibility content (Part 3, 7.3 and 7.5) has no single format for a cell. A header whose
// shown text is not certain refuses; rich text keeps its own text. `x:v` (18.3.1.96) is
// `ST_Xstring` (22.9.2.19), but for a number, a boolean and a shared string index it holds that
// value, not text, so an escape there is not decoded. Each workbook is a small synthetic fixture.

import { describe, expect, test } from 'bun:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx, type XlsxPackage } from '../package/package.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import type { WorkbookOp } from '../store/ops.ts';
import { tableValidationTestRecorder } from '../table-edit/validate-work.ts';
import { fruitWorkbook, open, tablesOn } from './table-edit-helpers.ts';

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const alternate = (body: string) =>
  `<mc:AlternateContent xmlns:mc="${MC}" xmlns:foo="urn:example:opt">` +
  `<mc:Choice Requires="foo">${body}</mc:Choice><mc:Fallback>${body}</mc:Fallback></mc:AlternateContent>`;
const processed = (body: string) =>
  `<foo:carry xmlns:mc="${MC}" xmlns:foo="urn:example:opt" mc:Ignorable="foo" ` +
  `mc:ProcessContent="foo:carry">${body}</foo:carry>`;
const xf = (id: number) =>
  `<xf numFmtId="${id}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`;

const create: WorkbookOp = {
  op: 'createTable',
  sheet: 'S',
  ref: 'C1:C3',
  hasHeaders: true,
  name: 'Notes',
};
const grow: WorkbookOp = { op: 'resizeTable', sheet: 'S', table: 'Fruit', ref: 'A1:C3' };

interface Header {
  /** The `x:c` of C1, which a new column takes its name from. */
  readonly cell: string;
  /** Custom number formats, and cell formats after the default at index 0. */
  readonly numFmts?: readonly string[];
  readonly cellXfs?: readonly string[];
  /** A change of the saved styles part. */
  readonly styles?: (xml: string) => string;
}

function workbook(h: Header): XlsxPackage {
  const wb = fruitWorkbook();
  const ws = wb.sheets[0]!;
  const rows = ws.rows.replace(/<c r="C1".*?<\/c>/, h.cell);
  const parts = unzipSync(
    buildXlsx({
      ...wb,
      sheets: [{ ...ws, rows }, ...wb.sheets.slice(1)],
      strings: ['Note', '_x0041_'],
      styles: { numFmts: h.numFmts ?? [], cellXfs: h.cellXfs ?? [] },
    })
  );
  if (h.styles) parts['xl/styles.xml'] = strToU8(h.styles(strFromU8(parts['xl/styles.xml']!)));
  const read = readXlsx(zipSync(parts));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

/** The new column name of `op`, or the rejection. */
function caption(h: Header, op: WorkbookOp): string | { code: string; subject?: string } {
  const pkg = workbook(h);
  const store = new WorkbookDocumentStore(pkg);
  const r = store.transact([op]);
  if (!r.ok) {
    expect(store.package).toBe(pkg);
    return { code: r.rejection.code, subject: r.rejection.subject };
  }
  return tablesOn(store.package, 'S').at(-1)!.columns.at(-1)!.name;
}
const refused = { code: 'table-headers-invalid', subject: 'S!C1' };
/** A change of every cell's format: the resize reads the header row from A1, and refuses there. */
const everyCell = { code: 'table-headers-invalid', subject: 'S!A1' };
const both = (h: Header, want: string | typeof refused, resized = want) => {
  expect(caption(h, create)).toEqual(want);
  expect(caption(h, grow)).toEqual(resized);
};

describe('a number header shows its stored text only in General', () => {
  test('General with no custom code: the caption is the stored text', () => {
    both({ cell: '<c r="C1"><v>45000</v></c>' }, '45000');
    both({ cell: '<c r="C1"><v>0.5</v></c>' }, '0.5');
    // `@s` reads as the grid reads it: decimal digits, leading zeros allowed.
    both({ cell: '<c r="C1" s="00"><v>0</v></c>' }, '0');
  });

  test('-0 shows 0, so it refuses', () => {
    both({ cell: '<c r="C1"><v>-0</v></c>' }, refused);
    both({ cell: '<c r="C1"><v>-1</v></c>' }, '-1');
  });

  test('a format other than General, or a custom code for id 0, refuses', () => {
    both({ cell: '<c r="C1" s="1"><v>45000</v></c>', cellXfs: [xf(14)] }, refused);
    both(
      { cell: '<c r="C1"><v>0.5</v></c>', numFmts: ['<numFmt numFmtId="0" formatCode="0%"/>'] },
      refused,
      everyCell
    );
    both(
      {
        cell: '<c r="C1"><v>5</v></c>',
        numFmts: ['<numFmt numFmtId="0" formatCode="general"/>'],
      },
      '5'
    );
    // `+0` is no style index that the grid reads.
    both({ cell: '<c r="C1" s="+0"><v>0</v></c>' }, refused);
  });
});

describe('a style sheet with markup compatibility content refuses', () => {
  const first = '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>';
  const at0 = (wrap: (s: string) => string) => (xml: string) => xml.replace(first, wrap(xf(14)));
  test.each([
    ['an alternate cell format', at0(alternate)],
    ['a processed cell format', at0(processed)],
    ['an alternate General cell format', (xml: string) => xml.replace(first, alternate(first))],
    [
      'an alternate cell format list',
      (xml: string) => xml.replace(/<cellXfs.*?<\/cellXfs>/, (list) => alternate(list)),
    ],
    ['a second cell format list', (xml: string) => xml.replace(/(<cellXfs.*?<\/cellXfs>)/, '$1$1')],
    [
      'an alternate custom format',
      (xml: string) =>
        xml.replace(
          '<fonts',
          `<numFmts count="1">${alternate('<numFmt numFmtId="0" formatCode="0%"/>')}</numFmts><fonts`
        ),
    ],
  ])('%s', (_, styles) => {
    // Shown with the plain lists, the cell is a General number; a reader that takes the wrapped
    // content can show a date or a percentage.
    both({ cell: '<c r="C1"><v>45000</v></c>', styles }, refused, everyCell);
    both({ cell: '<c r="C1" t="inlineStr"><is><t>Note</t></is></c>', styles }, refused, everyCell);
  });

  test('two custom codes for one id refuse', () => {
    both(
      {
        cell: '<c r="C1" s="1" t="inlineStr"><is><t>Note</t></is></c>',
        cellXfs: [xf(164)],
        numFmts: [
          '<numFmt numFmtId="164" formatCode="@"/>',
          '<numFmt numFmtId="164" formatCode="&quot;x &quot;@"/>',
        ],
      },
      refused
    );
  });
});

describe('a plain text header shows as stored only when its format does not change it', () => {
  const decorated = ['<numFmt numFmtId="164" formatCode="0;0;0;&quot;prefix &quot;@"/>'];
  const hidden = ['<numFmt numFmtId="164" formatCode="0;0;0;"/>'];
  const texts = [
    '<c r="C1" s="1" t="inlineStr"><is><t>Note</t></is></c>',
    '<c r="C1" s="1" t="s"><v>0</v></c>',
    '<c r="C1" s="1" t="str"><v>Note</v></c>',
  ];

  test('a text section that decorates or hides the text refuses', () => {
    for (const cell of texts)
      for (const numFmts of [decorated, hidden])
        both({ cell, numFmts, cellXfs: [xf(164)] }, refused);
  });

  test('a built-in format, or a custom @ or General, shows the text', () => {
    for (const cell of texts) {
      both({ cell, cellXfs: [xf(14)] }, 'Note');
      both({ cell, cellXfs: [xf(49)] }, 'Note');
      both(
        { cell, cellXfs: [xf(164)], numFmts: ['<numFmt numFmtId="164" formatCode="@"/>'] },
        'Note'
      );
      both(
        { cell, cellXfs: [xf(164)], numFmts: ['<numFmt numFmtId="164" formatCode="General"/>'] },
        'Note'
      );
    }
  });

  test('rich text keeps its own text, whatever the format', () => {
    const rich =
      '<c r="C1" s="1" t="inlineStr"><is><r><rPr><b/></rPr><t>No</t></r><r><t>te</t></r></is></c>';
    expect(caption({ cell: rich, numFmts: decorated, cellXfs: [xf(164)] }, create)).toBe('Note');
    expect(caption({ cell: rich, numFmts: hidden, cellXfs: [xf(164)] }, create)).toBe('Note');
  });
});

describe('the value of a number, a boolean or a shared string index is not escaped text', () => {
  test('an escape there refuses, as the grid shows no value', () => {
    both({ cell: '<c r="C1"><v>_x0031_</v></c>' }, refused);
    both({ cell: '<c r="C1" t="b"><v>_x0031_</v></c>' }, refused);
    both({ cell: '<c r="C1" t="s"><v>_x0030_</v></c>' }, refused);
  });

  test('an escape in text is one character', () => {
    // The shared string `_x0041_` is the text `A`: `x:t` and the value of `str` are text.
    both({ cell: '<c r="C1" t="s"><v>1</v></c>' }, 'A');
    both({ cell: '<c r="C1" t="str"><v>_x0042_</v></c>' }, 'B');
    both({ cell: '<c r="C1" t="b"><v>1</v></c>' }, 'TRUE');
  });
});

describe('a custom code is compared as written', () => {
  // A space before or after `@` or `General` is a literal character of the section (18.8.31),
  // so the cell shows the text with a space, and the caption is not the stored text.
  const texts = [
    '<c r="C1" s="1" t="inlineStr"><is><t>Note</t></is></c>',
    '<c r="C1" s="1" t="s"><v>0</v></c>',
  ];
  const code = (formatCode: string) => [`<numFmt numFmtId="164" formatCode="${formatCode}"/>`];

  test('a space around @ or General refuses a text header', () => {
    for (const cell of texts)
      for (const formatCode of [' @', '@ ', ' General', 'General '])
        both({ cell, cellXfs: [xf(164)], numFmts: code(formatCode) }, refused);
  });

  test('a space around General refuses a number header', () => {
    for (const formatCode of [' General', 'General '])
      both(
        {
          cell: '<c r="C1"><v>1</v></c>',
          numFmts: [`<numFmt numFmtId="0" formatCode="${formatCode}"/>`],
        },
        refused,
        everyCell
      );
  });

  test('controls: the exact codes, any letter case of General, and rich text', () => {
    for (const cell of texts)
      for (const formatCode of ['@', 'General', 'GENERAL'])
        both({ cell, cellXfs: [xf(164)], numFmts: code(formatCode) }, 'Note');
    const rich =
      '<c r="C1" s="1" t="inlineStr"><is><r><rPr><b/></rPr><t>No</t></r><r><t>te</t></r></is></c>';
    both({ cell: rich, cellXfs: [xf(164)], numFmts: code(' @') }, 'Note');
  });
});

describe('the custom codes are read once for each style sheet', () => {
  /** Header cells H1.. in the columns after `from`, each with the custom code `@`. */
  const headers = (from: number, n: number) =>
    Array.from({ length: n }, (_, i) => {
      const col = String.fromCharCode(65 + from + i);
      return `<c r="${col}1" s="1" t="inlineStr"><is><t>H${i + 1}</t></is></c>`;
    });
  /** `m` custom codes: `@` at 164, then others that no cell uses. */
  const numFmts = (m: number) =>
    Array.from({ length: m }, (_, i) =>
      i === 0
        ? '<numFmt numFmtId="164" formatCode="@"/>'
        : `<numFmt numFmtId="${164 + i}" formatCode="0.${'0'.repeat(i)}"/>`
    );

  function work(op: 'create' | 'grow', n: number, m: number) {
    const styles = { numFmts: numFmts(m), cellXfs: [xf(164)] };
    const records = row(2, [c('A2', 2)]);
    let pkg: XlsxPackage;
    let edit: WorkbookOp;
    if (op === 'create') {
      pkg = open({ sheets: [{ name: 'S', rows: row(1, headers(0, n)) + records }], styles });
      const last = String.fromCharCode(64 + n);
      edit = { op: 'createTable', sheet: 'S', name: 'Notes', ref: `A1:${last}2`, hasHeaders: true };
    } else {
      // The table `Fruit` at A1:B3 grows over the n new header cells after it.
      const wb = fruitWorkbook();
      const first = {
        ...wb.sheets[0]!,
        rows: row(1, [c('A1', 'Item'), c('B1', 'Qty'), ...headers(2, n)]) + records,
      };
      pkg = open({ ...wb, sheets: [first, ...wb.sheets.slice(1)], styles });
      edit = {
        op: 'resizeTable',
        sheet: 'S',
        table: 'Fruit',
        ref: `A1:${String.fromCharCode(66 + n)}3`,
      };
    }
    const rec = tableValidationTestRecorder();
    rec.reset();
    expect(new WorkbookDocumentStore(pkg).transact([edit]).ok).toBe(true);
    const { formatCodesRead, headerCellsRead } = rec.snapshot();
    return { formatCodesRead, headerCellsRead };
  }

  /** The header cells that each edit reads: the new columns, and for growth the kept ones. */
  const HEADERS = { create: (n: number) => n, grow: (n: number) => n + 2 };

  for (const op of ['create', 'grow'] as const)
    test(`${op}: the work is the headers plus the custom codes, not their product`, () => {
      for (const n of [4, 8, 16])
        for (const m of [4, 8, 16]) {
          const { formatCodesRead, headerCellsRead } = work(op, n, m);
          expect([n, m, formatCodesRead, headerCellsRead]).toEqual([n, m, m, HEADERS[op](n)]);
        }
    });
});
