/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Content that markup compatibility (ECMA-376 Part 3, 7.2, 7.3, 7.5 and 9.2 to 9.4) can change
// (server task 2.2): an array formula or data table master (`CT_CellFormula`, Part 1, 18.3.1.40)
// in an element that a reader can unwrap, text of `x:v` (`ST_Xstring`, 18.3.1.96), `x:f` and
// `x:definedName` (`CT_DefinedName`, 18.2.5) with an element child, a cursor whose fields change
// on a second read, and the branch comparisons of a wrapped shared master, once for a snapshot.
import { describe, expect, test } from 'bun:test';
import { readZip, writeZip } from '@eigenpal/ooxml-core';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { buildFormulaGraph } from '../../formula-engine/graph';
import { runFormulas } from '../../formula-engine/run';
import { proofLayer, provenCellSource } from '../proven-source';
import { readStoredPage, type ReadCursor } from '../read-pages';
import type { WorkbookSnapshot } from '../snapshot';
import { gridBook, open } from './fixtures';

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const DECL = `xmlns:mc="${MC}" xmlns:u="urn:example" mc:Ignorable="u"`;
const keep = (body: string) => `<u:keep ${DECL} mc:ProcessContent="u:keep">${body}</u:keep>`;
const note = (body: string) => `<u:note ${DECL}>${body}</u:note>`;
const choose = (a: string, b: string) =>
  `<mc:AlternateContent ${DECL}><mc:Choice Requires="u">${a}</mc:Choice>` +
  `<mc:Fallback>${b}</mc:Fallback></mc:AlternateContent>`;

function patch(bytes: Uint8Array, suffix: string, change: (xml: string) => string): Uint8Array {
  const zip = readZip(bytes);
  if (!zip.ok) throw new Error('zip');
  const files = new Map(zip.entries);
  const key = [...files.keys()].find((k) => k.endsWith(suffix))!;
  const xml = new TextDecoder().decode(files.get(key));
  const changed = change(xml);
  expect(changed).not.toBe(xml);
  files.set(key, new TextEncoder().encode(changed));
  return writeZip(files);
}
function source(s: WorkbookSnapshot) {
  const made = provenCellSource(s, null);
  if (!made.ok) throw new Error(made.refusal);
  return made.source;
}
function run(s: WorkbookSnapshot) {
  const src = source(s);
  const r = runFormulas(src, src.formulas());
  if (r.status !== 'done') throw new Error(r.cap);
  return Object.fromEntries(r.results.get('S') ?? []);
}
function page(s: WorkbookSnapshot) {
  const r = readStoredPage(s, null, {
    revision: s.revision,
    generation: 0,
    sheet: 0,
    r0: 0,
    c0: 0,
    r1: 1,
    c1: 4,
  });
  if (!r.ok) throw new Error(r.refusal);
  return r.page.cells;
}
const UNKNOWN_B1 = { kind: 'unsupported', reason: 'unknown-input', subject: 'B1' } as const;

describe('an array master in an element that a reader can unwrap', () => {
  for (const f of [
    '<f t="array" ref="A1:B1">{2,4}</f>',
    '<f t="dataTable" ref="A1:B1" r1="E2" dtr="1"/>',
  ]) {
    const book = buildXlsx({
      calcPr: 'calcId="1" fullCalcOnLoad="1"',
      sheets: [
        {
          name: 'S',
          rows: row(1, [
            `<c r="A1">${f}<v>2</v></c>`,
            c('B1', 400),
            c('C1', 401, { f: 'B1+1' }),
            c('D1', 400, { f: 'SUM(B1:B1)' }),
          ]),
        },
      ],
    });
    for (const [label, wrap] of [
      ['direct (control)', (x: string) => x],
      ['kept', keep],
      ['kept twice', (x: string) => keep(keep(x))],
    ] as const)
      test(`${f.slice(0, 16)}, ${label}: its range is output, stale and unknown to a run`, () => {
        const bytes =
          label === 'direct (control)'
            ? book
            : patch(book, 'sheet1.xml', (x) => x.replace(f, wrap(f)));
        const s = open(bytes).snapshot;
        const [a1, b1] = page(s);
        expect(b1).toMatchObject({ row: 0, col: 1, stale: true, derived: 'array' });
        // The master is never output of its own range.
        expect(a1!.derived).toBeNull();
        expect(source(s).cell('S', 0, 1)).toEqual({ kind: 'unknown' });
        const results = run(s);
        expect(results.C1).toEqual(UNKNOWN_B1);
        expect(results.D1).toEqual(UNKNOWN_B1);
      });
  }
});

describe('text with an element child has no single value', () => {
  const plain = buildXlsx({
    definedNames: '<definedName name="Amount">S!$A$1</definedName>',
    sheets: [
      {
        name: 'S',
        rows:
          row(1, [
            c('A1', 1),
            c('B1', 2, { f: 'A1+1' }),
            c('C1', 3, { f: 'B1+1' }),
            c('D1', 2, { f: 'Amount+1' }),
          ]) + row(12, [c('A12', 20)]),
      },
    ],
  });
  const forms = [
    ['an ignorable element', (tag: string) => tag + note('2')],
    ['equal branches', (tag: string) => tag.slice(0, -1) + choose('1', '1')],
  ] as const;

  test('plain text reads as it is (control)', () => {
    const s = open(plain).snapshot;
    expect(run(s)).toEqual({
      B1: { kind: 'number', value: 2 },
      C1: { kind: 'number', value: 3 },
      D1: { kind: 'number', value: 2 },
    });
    expect(
      proofLayer(s, 1, [{ sheet: 'S', row: 0, col: 1, value: { kind: 'number', value: 5 } }]).ok
    ).toBe(true);
  });

  for (const [label, form] of forms) {
    test(`${label} in an x:v: the cell is unknown, never the joined text`, () => {
      const s = open(patch(plain, 'sheet1.xml', (x) => x.replace('<v>1', form('<v>1')))).snapshot;
      expect(page(s)[0]!.value).toEqual({ kind: 'unknown' });
      expect(source(s).cell('S', 0, 0)).toEqual({ kind: 'unknown' });
      expect(run(s).B1).toEqual({ kind: 'unsupported', reason: 'unknown-input', subject: 'A1' });
    });

    test(`${label} in a cached x:v: the cache is unknown`, () => {
      const s = open(patch(plain, 'sheet1.xml', (x) => x.replace('<v>2', form('<v>2')))).snapshot;
      expect(page(s)[1]).toMatchObject({ formula: true, value: { kind: 'unknown' } });
      expect(source(s).cell('S', 0, 1)).toMatchObject({ kind: 'formula', stored: null });
    });

    test(`${label} in an x:f: the formula is unknown and takes no proof`, () => {
      const s = open(
        patch(plain, 'sheet1.xml', (x) => x.replace('<f>A1+1', form('<f>A1+1')))
      ).snapshot;
      expect(source(s).cell('S', 0, 1)).toEqual({ kind: 'unknown' });
      const proof = proofLayer(s, 1, [
        { sheet: 'S', row: 0, col: 1, value: { kind: 'number', value: 5 } },
      ]);
      expect(proof.ok).toBe(false);
      expect(run(s).C1).toEqual(UNKNOWN_B1);
    });

    test(`${label} in an x:definedName: the name is ambiguous`, () => {
      const tag = '<definedName name="Amount">S!$A$1';
      const s = open(patch(plain, 'workbook.xml', (x) => x.replace(tag, form(tag)))).snapshot;
      expect(run(s).D1).toEqual({
        kind: 'unsupported',
        reason: 'outside-subset',
        subject: 'duplicate-name',
      });
      expect(run(s).B1).toEqual({ kind: 'number', value: 2 });
    });
  }

  test('a shared master with an element child: the master and each child are unknown', () => {
    const shared = buildXlsx({
      sheets: [
        {
          name: 'S',
          rows:
            row(1, [
              c('A1', 1),
              '<c r="B1"><f t="shared" si="0" ref="B1:B2">A1+1</f><v>2</v></c>',
            ]) +
            row(2, [
              c('A2', 2),
              '<c r="B2"><f t="shared" si="0"/><v>3</v></c>',
              c('C2', 4, { f: 'B2+1' }),
            ]),
        },
      ],
    });
    expect(source(open(shared).snapshot).cell('S', 1, 1)).toMatchObject({ text: 'A2+1' });
    const s = open(
      patch(shared, 'sheet1.xml', (x) =>
        x.replace('ref="B1:B2">A1+1', `ref="B1:B2">A1+1${note('1')}`)
      )
    ).snapshot;
    expect(source(s).cell('S', 0, 1)).toEqual({ kind: 'unknown' });
    expect(source(s).cell('S', 1, 1)).toEqual({ kind: 'unknown' });
    expect(s.work().translations).toBe(0);
    expect(run(s).C2).toEqual({ kind: 'unsupported', reason: 'unknown-input', subject: 'B2' });
  });

  test('a note of other namespaces only beside rows and cells keeps the sheet (control)', () => {
    const cells = [c('A1', 1), c('B1', 2, { f: 'A1+1' })];
    const label = note('<u:label>example</u:label>');
    for (const rows of [label + row(1, cells), row(1, [cells[0]!, label, cells[1]!])]) {
      const s = open(buildXlsx({ sheets: [{ name: 'S', rows }] })).snapshot;
      expect(run(s)).toEqual({ B1: { kind: 'number', value: 2 } });
    }
  });
});

describe('formula branches whose joined text is equal', () => {
  // Core reads the Fallback (Part 3, 9.3), so only the branch comparison sees the Choice.
  const book = (choice: string) =>
    buildXlsx({
      sheets: [
        {
          name: 'S',
          rows: row(1, [
            c('A1', 1),
            `<c r="B1">${choose(`<f>${choice}</f><v>2</v>`, '<f>A1+1</f><v>2</v>')}</c>`,
          ]),
        },
      ],
    });

  test('equal plain branches read as one formula (control)', () => {
    expect(source(open(book('A1+1')).snapshot).cell('S', 0, 1)).toMatchObject({ text: 'A1+1' });
  });

  test('a cached x:v of the branches with an element child is unknown', () => {
    const v = `<v>2${note('2')}</v>`;
    const bytes = buildXlsx({
      sheets: [
        {
          name: 'S',
          rows: row(1, [
            c('A1', 1),
            `<c r="B1">${choose(`<f>A1+1</f>${v}`, `<f>A1+1</f>${v}`)}</c>`,
          ]),
        },
      ],
    });
    const s = open(bytes).snapshot;
    expect(source(s).cell('S', 0, 1)).toMatchObject({
      kind: 'formula',
      text: 'A1+1',
      stored: null,
    });
    expect(page(s)[1]!.value).toEqual({ kind: 'unknown' });
  });

  test('a branch with an element child disagrees, even when the joined text is equal', () => {
    // A reader removes the ignorable element and reads `A1+` in that branch (Part 3, 9.2 and 9.4).
    const s = open(book(`A1+${note('1')}`)).snapshot;
    expect(source(s).cell('S', 0, 1)).toEqual({ kind: 'unknown' });
  });
});

describe('a cursor is read once', () => {
  test('a row that changes on a second read: the page starts at the checked row', () => {
    const s = open(gridBook(4)).snapshot;
    const base = { revision: s.revision, generation: 0, sheet: 0, r0: 2, c0: 0, r1: 2, c1: 0 };
    let reads = 0;
    const after = {
      ...base,
      get row() {
        reads += 1;
        return reads === 1 ? 2 : 0;
      },
      col: 0,
    } as ReadCursor;
    const r = readStoredPage(s, null, { ...base, after });
    expect(reads).toBe(1);
    if (!r.ok) throw new Error(r.refusal);
    expect(r.page.cells.map((x) => [x.row, x.col])).toEqual([[2, 0]]);
  });
});

describe('the branches of a wrapped shared master', () => {
  for (const equal of [true, false])
    test(`${equal ? 'equal' : 'unequal'} branches are compared once for a snapshot`, () => {
      const formula = `B1+"${'x'.repeat(64)}"`;
      const content = `<f t="shared" si="0" ref="A1:A9">${formula}</f><v>0</v>`;
      const other = equal ? content : content.replace('x"<', 'y"<');
      const rows =
        row(1, [
          `<c r="A1"><mc:AlternateContent xmlns:mc="${MC}" xmlns:u="urn:example">` +
            `<mc:Choice Requires="u">${content}</mc:Choice><mc:Fallback>${other}</mc:Fallback>` +
            '</mc:AlternateContent></c>',
          c('B1', 1),
        ]) +
        Array.from({ length: 8 }, (_, j) =>
          row(j + 2, [`<c r="A${j + 2}"><f t="shared" si="0"/><v>0</v></c>`])
        ).join('');
      const s = open(buildXlsx({ sheets: [{ name: 'S', rows }] })).snapshot;
      const src = source(s);
      const listed = [...src.formulas()].length;
      expect([...src.formulas()].length).toBe(listed);
      buildFormulaGraph(src, { maxBuildCodeUnits: 1 });
      runFormulas(src, src.formulas());
      // A second source of the same snapshot compares nothing again.
      const again = source(s);
      runFormulas(again, again.formulas());
      expect(s.work().branchComparisons).toBe(1);
      expect(listed).toBe(equal ? 9 : 0);
    });
});
