/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Stored values with no single meaning (server task 2.2): value content in a markup-compatibility
// wrapper (ECMA-376 Part 3, 7.5), string items with hidden text (`CT_Rst`, Part 1, 18.4.8), a
// shared string table whose order is not proven (`CT_Sst`, 18.4.9), branches that disagree, sheet
// indexes with problems, `xsd:boolean` flags with whitespace (`CT_CalcPr`, 18.2.2;
// `CT_SheetCalcPr`, 18.3.1.79), a package with no workbook, proof values, and the cost of
// sizing text.
import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { writeZip } from '@eigenpal/ooxml-core';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { runFormulas } from '../../formula-engine/run';
import { MAX_PROOF_TEXT, proofLayer, provenCellSource } from '../proven-source';
import { readStoredPage, type ReadPage, type ReadRequest } from '../read-pages';
import { snapshotCellSource } from '../sheet-reader';
import { openWorkbookSnapshot, type WorkbookSnapshot } from '../snapshot';
import { open, quantityBook } from './fixtures';

const ROOT = join(import.meta.dir, '../../../../..');
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const alt = (fallback: string, choice = fallback) =>
  `<mc:AlternateContent xmlns:mc="${MC}" xmlns:u="urn:example"><mc:Choice Requires="u">` +
  `${choice}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`;

function read(s: WorkbookSnapshot, request: Partial<ReadRequest> = {}) {
  return readStoredPage(s, null, {
    revision: s.revision,
    generation: 0,
    sheet: 0,
    r0: 0,
    c0: 0,
    r1: 99,
    c1: 9,
    ...request,
  });
}
function page(s: WorkbookSnapshot, request: Partial<ReadRequest> = {}): ReadPage {
  const r = read(s, request);
  if (!r.ok) throw new Error(r.refusal);
  return r.page;
}

/** One sheet `S` with `A1` as given and `B1` = `formula`, opened. */
function cellBook(
  a1: string,
  formula: string,
  extra: Parameters<typeof buildXlsx>[0] = { sheets: [] }
) {
  return open(
    buildXlsx({
      ...extra,
      sheets: [{ name: 'S', rows: row(1, [a1, `<c r="B1"><f>${formula}</f></c>`]) }],
    })
  ).snapshot;
}

function fullRun(s: WorkbookSnapshot) {
  const made = provenCellSource(s, null);
  if (!made.ok) throw new Error(made.refusal);
  const r = runFormulas(made.source, made.source.formulas());
  if (r.status !== 'done') throw new Error(r.cap);
  return { results: r.results.get('S')!, source: made.source };
}

const unknownA1 = { kind: 'unsupported', reason: 'unknown-input', subject: 'A1' } as const;

describe('values with no single meaning are unknown', () => {
  const cases: [string, () => WorkbookSnapshot][] = [
    ['a wrapped value', () => cellBook(`<c r="A1">${alt('<v>9</v>')}</c>`, 'A1+1')],
    [
      'a wrapped inline string',
      () => cellBook(`<c r="A1" t="inlineStr"><is>${alt('<t>abc</t>')}</is></c>`, 'LEN(A1)'),
    ],
    [
      'a wrapped shared string item',
      () =>
        cellBook('<c r="A1" t="s"><v>0</v></c>', 'LEN(A1)', {
          sheets: [],
          rawStrings: [`<si>${alt('<t>abc</t>')}</si>`],
        }),
    ],
    [
      'a shared string index after a wrapped item',
      () =>
        cellBook('<c r="A1" t="s"><v>0</v></c>', 'LEN(A1)', {
          sheets: [],
          rawStrings: [alt('<si><t>abc</t></si>'), '<si><t>xy</t></si>'],
        }),
    ],
  ];
  for (const [label, make] of cases)
    test(label, () => {
      const s = make();
      const { results, source } = fullRun(s);
      expect(source.cell('S', 0, 0)).toEqual({ kind: 'unknown' });
      expect(results.get('B1')).toEqual(unknownA1);
      // The read lists the cell as unknown: it never disappears or shows another item.
      expect(page(s).cells[0]).toMatchObject({ row: 0, col: 0, value: { kind: 'unknown' } });
    });

  test('keep a stored scalar visible while withholding unknown value metadata from calculation', () => {
    for (const source of ['<v>9</v>', '<f>2+1</f><v>9</v>']) {
      const s = cellBook('<c r="A1" vm="1">' + source + '</c>', 'A1+1');
      expect(page(s).cells[0]).toMatchObject({ value: { kind: 'number', value: 9 } });
      const run = fullRun(s);
      expect(run.source.cell('S', 0, 0)).toEqual({ kind: 'unknown' });
      expect(run.results.get('B1')).toEqual(unknownA1);
    }
  });

  test('a known scalar does not supply an unverified value record', () => {
    const s = cellBook('<c r="A1" vm="1"><f>2+1</f><v>9</v></c>', 'A1+1');
    const proof = proofLayer(s, 1, [
      { sheet: 'S', row: 0, col: 0, value: { kind: 'number', value: 3 } },
    ]);
    if (!proof.ok) throw Error(proof.refusal);
    expect(proof.layer.get('S', 0, 0)).toEqual({ kind: 'number', value: 3 });
    const made = provenCellSource(s, proof.layer);
    if (!made.ok) throw Error(made.refusal);
    expect(made.source.cell('S', 0, 0)).toEqual({ kind: 'unknown' });
  });
  test('cell metadata does not change a formula reference (CT_Cell, 18.3.1.4)', () => {
    const s = cellBook('<c r="A1" cm="1"><v>9</v></c>', 'A1+1');
    expect(fullRun(s).results.get('B1')).toEqual({ kind: 'number', value: 10 });
    expect(page(s).cells[0]!.value).toEqual({ kind: 'number', value: 9 });
  });
  test('a plain value and a proven shared string order still read (control)', () => {
    const s = cellBook('<c r="A1" t="s"><v>1</v></c>', 'LEN(A1)', {
      sheets: [],
      strings: ['abc', 'xy'],
    });
    expect(fullRun(s).results.get('B1')).toEqual({ kind: 'number', value: 2 });
    expect(page(s).cells[0]!.value).toEqual({ kind: 'string', value: 'xy' });
  });
});

describe('wrapped formula branches that disagree', () => {
  const fallbackConstant = () =>
    cellBook(`<c r="A1">${alt('<v>9</v>', '<f>20+3</f><v>23</v>')}</c>`, 'A1+1');

  test('the display and the stored source keep the branch choice of core', () => {
    const s = fallbackConstant();
    expect(snapshotCellSource(s)!.cell('S', 0, 0)).toMatchObject({ kind: 'formula', text: '20+3' });
    expect(page(s).cells[0]).toMatchObject({ value: { kind: 'number', value: 23 }, formula: true });
  });

  test('a run neither calculates nor reads it, and a proof cannot name it', () => {
    const s = fallbackConstant();
    const made = provenCellSource(s, null);
    if (!made.ok) throw new Error(made.refusal);
    expect([...made.source.formulas()].map((f) => f.col)).toEqual([1]);
    expect(made.work().blockedFormulas).toBe(1);
    const { results, source } = fullRun(s);
    expect(results.has('A1')).toBe(false);
    expect(results.get('B1')).toEqual(unknownA1);
    expect(source.cell('S', 0, 0)).toEqual({ kind: 'unknown' });
    const value = { kind: 'number', value: 23 } as const;
    expect(proofLayer(s, 1, [{ sheet: 'S', row: 0, col: 0, value }])).toEqual({
      ok: false,
      refusal: 'ambiguous-formula',
    });
  });

  test('two branch formulas that differ are blocked; the test source keeps its choice', () => {
    const s = openWorkbookSnapshot(readFileSync(join(ROOT, 'fixtures/wrapped-formula.xlsx')));
    if (!s.ok) throw new Error(s.refusal);
    expect(snapshotCellSource(s.snapshot)!.cell('Wrapped', 0, 1)).toMatchObject({ text: '2+2' });
    const made = provenCellSource(s.snapshot, null);
    expect(made.ok && made.source.cell('Wrapped', 0, 1)).toEqual({ kind: 'unknown' });
    expect(made.ok && made.source.cell('Wrapped', 1, 1)).toMatchObject({ text: '3+3' });
  });
});

describe('sheet indexes with problems', () => {
  for (const [label, cells] of [
    ['a duplicate cell', '<c r="A1"><v>1</v></c><c r="A1"><v>2</v></c>'],
    ['a wrapped cell element', alt('<c r="A1"><v>9</v></c>')],
  ] as const)
    test(`${label}: the read is refused, never complete`, () => {
      const s = open(buildXlsx({ sheets: [{ name: 'S', rows: row(1, [cells]) }] })).snapshot;
      expect(read(s)).toEqual({ ok: false, refusal: 'unavailable-sheet' });
    });
});

describe('xsd:boolean flags', () => {
  test('XML whitespace around a flag value is read', () => {
    const s = open(quantityBook('calcId="1" fullCalcOnLoad=" true " calcCompleted=" 0 "')).snapshot;
    expect(s.calc).toEqual({ fullCalcOnLoad: true, calcCompleted: false });
    expect(page(s).cells[1]).toMatchObject({ formula: true, stale: true });
    const sheet = open(
      buildXlsx({
        sheets: [{ name: 'S', rows: row(1, [c('A1', 1)]), calcPr: 'fullCalcOnLoad="\t1\n"' }],
      })
    ).snapshot;
    // The raw flag of the sheet, whether or not the sheet holds a formula.
    expect(sheet.sheets[0]!.stale).toBe(true);
    expect(page(sheet).cells[0]).toMatchObject({ formula: false, stale: false });
  });

  test('a value that is not an xsd:boolean is null, not a flag', () => {
    const s = open(quantityBook('calcId="1" fullCalcOnLoad="yes" calcCompleted="2"')).snapshot;
    expect(s.calc).toEqual({ fullCalcOnLoad: false, calcCompleted: null });
  });
});

describe('open refusals', () => {
  test('a package with no workbook part is no-workbook', () => {
    const types =
      '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="xml" ContentType="application/xml"/></Types>';
    const bytes = writeZip(new Map([['/[Content_Types].xml', new TextEncoder().encode(types)]]));
    expect(openWorkbookSnapshot(bytes)).toEqual({ ok: false, refusal: 'no-workbook' });
  });
});

describe('proof values', () => {
  const s = open(quantityBook()).snapshot;
  const refusal = (value: unknown, col = 1) => {
    const r = proofLayer(s, 1, [{ sheet: 'Calc', row: 0, col, value: value as never }]);
    return r.ok ? 'ok' : r.refusal;
  };

  test('a value of the engine, finite and bounded', () => {
    for (const value of [
      { kind: 'number', value: Number.NaN },
      { kind: 'number', value: Number.POSITIVE_INFINITY },
      { kind: 'number', value: '4' },
      { kind: 'string', text: 'x'.repeat(MAX_PROOF_TEXT + 1) },
      { kind: 'error', code: '#NOPE!' },
      { kind: 'boolean', value: 1 },
      null,
    ])
      expect(refusal(value)).toBe('bad-value');
    expect(refusal({ kind: 'number', value: 4 })).toBe('ok');
  });

  test('only a formula cell takes a proof; a constant never shows a proven value', () => {
    expect(refusal({ kind: 'number', value: 88 }, 0)).toBe('not-formula');
  });
});

describe('the cost of sizing text', () => {
  /** `n` cells that name one shared string item of `text`. */
  const shared = (text: string, n: number) =>
    open(
      buildXlsx({
        strings: [text],
        sheets: [
          {
            name: 'S',
            rows: Array.from({ length: n }, (_, i) =>
              row(i + 1, [c(`A${i + 1}`, 0, { t: 's' })])
            ).join(''),
          },
        ],
      })
    ).snapshot;

  test('a text longer than the value bound is too-large with no read of its text', () => {
    const p = page(shared('Q'.repeat(65_537), 32), { r1: 31, c1: 0 });
    expect(p.cells.length).toBe(32);
    expect(p.cells[0]!.value).toEqual({ kind: 'too-large', codeUnits: 65_537 });
    expect(p.work.textUnits).toBe(0);
  });

  test('a shared item is sized once, then served from its cache', () => {
    const s = shared('é'.repeat(20_000), 32);
    const cold = page(s, { r1: 31, c1: 0 });
    // 40,000 bytes for each cell: 6 cells fit in 256 KiB.
    expect(cold.cells.length).toBe(6);
    expect(cold.work.textUnits).toBe(20_000);
    const warm = page(s, { r1: 31, c1: 0, after: cold.next! });
    expect(warm.work.textUnits).toBe(0);
  });
});
