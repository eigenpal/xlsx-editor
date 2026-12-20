// The cached results of a save copy (server task 2.4, design section 5 of the change
// `server-workbook-calculation`): typed `x:v` caches for number, logical, text and error results
// (ECMA-376 Part 1, 18.3.1.4, 18.3.1.96, 18.18.11, 18.17.3), the formula identity (18.3.1.40,
// 18.18.6), cell ownership, unresolved cells, the sheet and workbook flags (18.3.1.79, 18.2.2),
// the calculation chain (18.6), and the guards that keep the write off a live store and out of
// a client batch. Each workbook is a small synthetic fixture; each result is supplied by the
// test, with no evaluator.

import { describe, expect, test } from 'bun:test';
import {
  buildXlsx,
  c,
  row,
  type FixtureWorkbook,
} from '../../../../../scripts/fixtures/builder.ts';
import {
  contentTypeOf,
  readXlsx,
  relationshipsOf,
  xmlPartOf,
  type XlsxPackage,
} from '../package/package.ts';
import type { Element } from '../package/tree.ts';
import { attr, child, textOf } from '../package/query.ts';
import { saveXlsx } from '../package-write/save.ts';
import { workbookIndex } from '../workbook/workbook-index.ts';
import { cellKey, sheetIndex } from '../workbook/sheet-index.ts';
import { parseCellRef } from '../cell-ref.ts';
import {
  createSaveCopyStore,
  WorkbookDocumentStore,
  type SaveCopyStore,
} from '../store/document-store.ts';
import {
  CACHED_RESULTS_OP,
  cachedResultsWrite,
  type CachedCell,
  type CachedResult,
  type CachedResults,
  type CachedSheet,
} from '../store/cached-results.ts';
import type { WorkbookOp } from '../store/ops.ts';

const S1 = '/xl/worksheets/sheet1.xml';
const S2 = '/xl/worksheets/sheet2.xml';
const CHAIN_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml';
const CHAIN_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain';

function open(wb: FixtureWorkbook): XlsxPackage {
  const read = readXlsx(buildXlsx(wb));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

/** Save and open again, as a consumer reads the saved file. */
function reopen(pkg: XlsxPackage): XlsxPackage {
  const read = readXlsx(saveXlsx(pkg));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

function cellOf(pkg: XlsxPackage, ref: string, part = S1): Element | undefined {
  const a = parseCellRef(ref)!;
  return sheetIndex(xmlPartOf(pkg, part)!).cells.get(cellKey(a.row, a.col))?.el;
}

/** What a consumer reads of a cell: `@t`, `x:v`, `x:f`, and `@s`. */
function readCell(pkg: XlsxPackage, ref: string, part = S1) {
  const el = cellOf(pkg, ref, part)!;
  const v = child(el, 'x:v');
  return {
    t: attr(el, 't') ?? null,
    v: v ? textOf(v) : null,
    f: textOf(child(el, 'x:f')),
    s: attr(el, 's') ?? null,
  };
}

const calcPr = (pkg: XlsxPackage) => {
  const root = xmlPartOf(pkg, workbookIndex(pkg)!.mainPart)!.root;
  const el = child(root, 'x:calcPr');
  return el ? Object.fromEntries(el.attrs.map((a) => [a.local, a.value])) : null;
};
const sheetFlag = (pkg: XlsxPackage, part = S1) =>
  attr(child(xmlPartOf(pkg, part)!.root, 'x:sheetCalcPr'), 'fullCalcOnLoad') ?? null;

const num = (value: number): CachedResult => ({ type: 'number', value });
const cached = (
  ref: string,
  text: string,
  result: CachedResult | null,
  type: CachedCell['formula']['type'] = 'normal'
): CachedCell => ({ ref, formula: { type, text }, result });
const sheet = (name: string, current: boolean, cells: CachedCell[]): CachedSheet => ({
  sheet: name,
  current,
  cells,
});
const results = (sheets: CachedSheet[], workbookCurrent = false): CachedResults => ({
  sheets,
  workbookCurrent,
});

function write(store: SaveCopyStore, r: CachedResults) {
  return store.transact([cachedResultsWrite(r)]);
}

/** A worksheet with every kind of result and an input. */
const typed = (): FixtureWorkbook => ({
  sheets: [
    {
      name: 'S',
      calcPr: 'fullCalcOnLoad="1"',
      rows: row(1, [
        c('A1', 4),
        c('B1', 1, { f: 'A1*2', s: 1 }),
        c('C1', undefined, { f: 'A1>3' }),
        `<c r="D1" t="str" cm="1"><f>"a"&amp;A1</f><v>old</v><extLst><ext uri="{0}"/></extLst></c>`,
        c('E1', undefined, { f: '1/0' }),
        c('F1', undefined, { f: 'DATE(2024,3,1)' }),
      ]),
    },
  ],
  styles: {
    cellXfs: ['<xf numFmtId="14" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/>'],
  },
  calcPr:
    'calcId="191029" calcMode="manual" iterate="1" iterateCount="7" forceFullCalc="1" fullCalcOnLoad="1" calcCompleted="0"',
});

const typedResults = (current: boolean) =>
  results(
    [
      sheet('S', current, [
        cached('B1', 'A1*2', num(8)),
        cached('C1', 'A1>3', { type: 'boolean', value: true }),
        cached('D1', '"a"&A1', { type: 'string', value: '  a4\u0001_x0041_/_x0041\r' }),
        cached('E1', '1/0', { type: 'error', value: '#DIV/0!' }),
        cached('F1', 'DATE(2024,3,1)', num(45352)),
      ]),
    ],
    current
  );

describe('typed caches (18.3.1.96, 18.18.11)', () => {
  test('number, logical, text and error results read back with their types after reopen', () => {
    const pinned = open(typed());
    const store = createSaveCopyStore(pinned);
    expect(write(store, typedResults(true))).toEqual({ ok: true, revision: 1 });
    const pkg = reopen(store.package);
    expect(readCell(pkg, 'B1')).toEqual({ t: null, v: '8', f: 'A1*2', s: '1' });
    expect(readCell(pkg, 'C1')).toEqual({ t: 'b', v: '1', f: 'A1>3', s: null });
    // The text is escaped as an ST_Xstring (22.9.2.19): a control character and a literal escape.
    expect(readCell(pkg, 'D1')).toEqual({
      t: 'str',
      v: '  a4_x0001__x005F_x0041_/_x005F_x0041_x000D_',
      f: '"a"&A1',
      s: null,
    });
    expect(readCell(pkg, 'E1')).toEqual({ t: 'e', v: '#DIV/0!', f: '1/0', s: null });
    // A date is its serial, as a number.
    expect(readCell(pkg, 'F1')).toEqual({ t: null, v: '45352', f: 'DATE(2024,3,1)', s: null });
    // The input, the cell metadata and the extension list stay.
    expect(readCell(pkg, 'A1')).toEqual({ t: null, v: '4', f: '', s: null });
    const d1 = cellOf(pkg, 'D1')!;
    expect(attr(d1, 'cm')).toBe('1');
    expect(d1.children.flatMap((n) => (n.type === 'element' ? [n.local] : []))).toEqual([
      'f',
      'v',
      'extLst',
    ]);
  });

  test('a negative zero, a large and a small number', () => {
    const store = createSaveCopyStore(
      open({
        sheets: [
          {
            name: 'S',
            rows: row(1, [
              c('A1', undefined, { f: '-0' }),
              c('B1', undefined, { f: '10^21' }),
              c('C1', undefined, { f: '1/3' }),
            ]),
          },
        ],
      })
    );
    const r = write(
      store,
      results([
        sheet('S', true, [
          cached('A1', '-0', num(-0)),
          cached('B1', '10^21', num(1e21)),
          cached('C1', '1/3', num(1 / 3)),
        ]),
      ])
    );
    expect(r.ok).toBe(true);
    const pkg = reopen(store.package);
    expect(['A1', 'B1', 'C1'].map((ref) => readCell(pkg, ref).v)).toEqual([
      '0',
      '1e+21',
      String(1 / 3),
    ]);
    expect(Number(readCell(pkg, 'C1').v)).toBe(1 / 3);
  });

  test('each refused value: not finite, an unknown error, too long, or of no type', () => {
    const pinned = open(typed());
    const store = createSaveCopyStore(pinned);
    const one = (result: unknown) =>
      write(store, results([sheet('S', false, [cached('B1', 'A1*2', result as CachedResult)])]));
    for (const value of [Number.NaN, Infinity, -Infinity])
      expect(one(num(value))).toMatchObject({
        ok: false,
        rejection: { code: 'bad-value', subject: 'S!B1' },
      });
    expect(one({ type: 'error', value: '#SPILL!' })).toMatchObject({
      rejection: { code: 'bad-value' },
    });
    expect(one({ type: 'string', value: 'a'.repeat(32_768) })).toMatchObject({
      rejection: { code: 'text-too-long' },
    });
    expect(one({ type: 'date', value: '2024-01-01' })).toMatchObject({
      rejection: { code: 'bad-value' },
    });
    expect(one({ type: 'boolean', value: 1 })).toMatchObject({ rejection: { code: 'bad-value' } });
    expect(store.package).toBe(pinned);
    expect(store.revision).toBe(0);
  });
});

describe('formula identity and ownership (18.3.1.40, 18.18.6)', () => {
  test('a result for another formula text or type is refused as stale', () => {
    const store = createSaveCopyStore(open(typed()));
    expect(
      write(store, results([sheet('S', false, [cached('B1', 'A1*3', num(12))])]))
    ).toMatchObject({ ok: false, rejection: { code: 'stale-revision', subject: 'S!B1' } });
    expect(
      write(store, results([sheet('S', false, [cached('B1', 'A1*2', num(8), 'array')])]))
    ).toMatchObject({ ok: false, rejection: { code: 'stale-revision' } });
  });

  const shared = (): FixtureWorkbook => ({
    sheets: [
      {
        name: 'S',
        rows:
          row(1, [c('A1', 1), '<c r="B1"><f t="shared" ref="B1:B3" si="0">A1*2</f><v>0</v></c>']) +
          row(2, [c('A2', 2), '<c r="B2"><f t="shared" si="0"/><v>0</v></c>']) +
          row(3, [c('A3', 3), '<c r="B3"><f t="shared" si="0"/></c>']),
      },
    ],
  });

  test('a shared child names the master text moved to it; the group stays shared', () => {
    const store = createSaveCopyStore(open(shared()));
    expect(
      write(store, results([sheet('S', false, [cached('B2', 'A1*2', num(4), 'shared')])]))
    ).toMatchObject({ rejection: { code: 'stale-revision', subject: 'S!B2' } });
    const r = write(
      store,
      results([
        sheet('S', true, [
          cached('B1', 'A1*2', num(2), 'shared'),
          cached('B2', 'A2*2', num(4), 'shared'),
          cached('B3', 'A3*2', num(6), 'shared'),
        ]),
      ])
    );
    expect(r.ok).toBe(true);
    const pkg = reopen(store.package);
    expect(['B1', 'B2', 'B3'].map((ref) => readCell(pkg, ref).v)).toEqual(['2', '4', '6']);
    expect(attr(child(cellOf(pkg, 'B1')!, 'x:f'), 'ref')).toBe('B1:B3');
    expect(attr(child(cellOf(pkg, 'B3')!, 'x:f'), 'si')).toBe('0');
  });

  const ranges = (): FixtureWorkbook => ({
    sheets: [
      {
        name: 'S',
        rows:
          row(1, [
            c('A1', 1),
            '<c r="B1"><f t="array" ref="B1:B2">A1:A2*2</f><v>2</v></c>',
            '<c r="C1"><f t="array" ref="C1">SUM(A1:A2)</f><v>0</v></c>',
            '<c r="D1"><f t="dataTable" ref="D1:D2" dt2D="0" dtr="0" r1="A1"/><v>0</v></c>',
          ]) + row(2, [c('A2', 2), '<c r="B2"><v>4</v></c>', '<c r="D2"><v>0</v></c>']),
      },
    ],
  });

  test('an array master takes its own result; a cell of its range and a data table take none', () => {
    const store = createSaveCopyStore(open(ranges()));
    expect(
      write(store, results([sheet('S', false, [cached('B2', 'A1:A2*2', num(4), 'array')])]))
    ).toMatchObject({ rejection: { code: 'bad-reference', subject: 'S!B2' } });
    expect(write(store, results([sheet('S', false, [cached('D1', '', num(1))])]))).toMatchObject({
      rejection: { code: 'bad-reference', subject: 'S!D1' },
    });
    expect(write(store, results([sheet('S', false, [cached('A1', 'A1', num(1))])]))).toMatchObject({
      rejection: { code: 'bad-reference', subject: 'S!A1' },
    });
    // A sheet with an array range of more than its own cell, or a data table, is never current.
    const masters = [
      cached('B1', 'A1:A2*2', num(2), 'array'),
      cached('C1', 'SUM(A1:A2)', num(3), 'array'),
    ];
    expect(write(store, results([sheet('S', true, masters)]))).toMatchObject({
      rejection: { code: 'bad-value', subject: 'S!B1' },
    });
    expect(write(store, results([sheet('S', false, masters)])).ok).toBe(true);
    const pkg = reopen(store.package);
    expect(['B1', 'B2', 'C1', 'D1'].map((ref) => readCell(pkg, ref).v)).toEqual([
      '2',
      '4',
      '3',
      '0',
    ]);
  });

  test('a cell that cannot take a result: no cell, two names, x:is, @vm, or a wrapped formula', () => {
    const store = createSaveCopyStore(
      open({
        sheets: [
          {
            name: 'S',
            rows: row(1, [
              '<c r="A1" t="inlineStr"><f>"x"</f><is><t>x</t></is></c>',
              '<c r="B1" vm="1"><f>1</f><v>1</v></c>',
              c('C1', 1, { f: '1' }),
              '<c r="D1"><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:q="urn:q"><mc:Choice Requires="q"><f>1</f></mc:Choice></mc:AlternateContent></c>',
            ]),
          },
        ],
      })
    );
    const one = (cells: CachedCell[]) => write(store, results([sheet('S', false, cells)]));
    expect(one([cached('A1', '"x"', num(1))])).toMatchObject({
      rejection: { code: 'bad-reference', subject: 'S!A1' },
    });
    expect(one([cached('B1', '1', num(1))])).toMatchObject({
      rejection: { code: 'bad-reference', subject: 'S!B1' },
    });
    expect(one([cached('Z9', '1', num(1))])).toMatchObject({
      rejection: { code: 'bad-reference', subject: 'S!Z9' },
    });
    expect(one([cached('C1', '1', num(1)), cached('C1', '1', num(2))])).toMatchObject({
      rejection: { code: 'bad-reference', subject: 'S!C1' },
    });
    expect(one([cached('C1:C2', '1', num(1))])).toMatchObject({
      rejection: { code: 'bad-reference' },
    });
    expect(one([cached('D1', '1', num(1))])).toMatchObject({
      rejection: { code: 'cell-alternate-content', subject: 'S!D1' },
    });
    expect(store.revision).toBe(0);
  });

  test('an unknown sheet and a sheet named twice', () => {
    const store = createSaveCopyStore(open(typed()));
    expect(write(store, results([sheet('T', false, [])]))).toMatchObject({
      rejection: { code: 'unknown-sheet' },
    });
    expect(write(store, results([sheet('S', false, []), sheet('s', false, [])]))).toMatchObject({
      rejection: { code: 'bad-value', subject: 's' },
    });
  });
});

describe('unresolved cells keep their previous cache', () => {
  test('a null result changes neither x:v nor @t, and fabricates none', () => {
    const pinned = open(typed());
    const store = createSaveCopyStore(pinned);
    const r = write(
      store,
      results([
        sheet('S', false, [
          cached('B1', 'A1*2', num(8)),
          cached('C1', 'A1>3', null),
          cached('D1', '"a"&A1', null),
        ]),
      ])
    );
    expect(r.ok).toBe(true);
    const pkg = reopen(store.package);
    expect(readCell(pkg, 'C1')).toEqual({ t: null, v: null, f: 'A1>3', s: null });
    expect(readCell(pkg, 'D1')).toMatchObject({ t: 'str', v: 'old' });
    // The rows that the write did not change are the pinned rows.
    expect(cellOf(store.package, 'D1')).toBe(cellOf(pinned, 'D1'));
  });

  test('a current claim with an unresolved or a missing formula is refused', () => {
    const store = createSaveCopyStore(open(typed()));
    const all = typedResults(true).sheets[0]!.cells;
    const unresolved = all.map((c) => (c.ref === 'E1' ? { ...c, result: null } : c));
    expect(write(store, results([sheet('S', true, unresolved)]))).toMatchObject({
      rejection: { code: 'bad-value', subject: 'S!E1' },
    });
    expect(write(store, results([sheet('S', true, all.slice(1))]))).toMatchObject({
      rejection: { code: 'bad-value', subject: 'S!B1' },
    });
    expect(store.revision).toBe(0);
  });
});

describe('flags (18.3.1.79, 18.2.2)', () => {
  const twoSheets = (): FixtureWorkbook => ({
    sheets: [
      {
        name: 'S',
        calcPr: 'fullCalcOnLoad="1"',
        rows: row(1, [c('A1', 1), c('B1', 0, { f: 'A1+1' })]),
      },
      { name: 'T', rows: row(1, [c('A1', undefined, { f: 'NOW()' })]) },
    ],
    calcPr: 'calcId="191029" calcMode="autoNoTable" fullCalcOnLoad="1"',
  });

  test('partial: the current sheet is cleared, the other set, the workbook incomplete', () => {
    const store = createSaveCopyStore(open(twoSheets()));
    const r = write(
      store,
      results([
        sheet('S', true, [cached('B1', 'A1+1', num(2))]),
        sheet('T', false, [cached('A1', 'NOW()', null)]),
      ])
    );
    expect(r.ok).toBe(true);
    const pkg = reopen(store.package);
    expect([sheetFlag(pkg, S1), sheetFlag(pkg, S2)]).toEqual([null, '1']);
    expect(calcPr(pkg)).toEqual({
      calcId: '191029',
      calcMode: 'autoNoTable',
      fullCalcOnLoad: '1',
      calcCompleted: '0',
    });
    // The new x:sheetCalcPr follows x:sheetData (CT_Worksheet).
    const root = xmlPartOf(pkg, S2)!.root;
    const names = root.children.flatMap((n) => (n.type === 'element' ? [n.local] : []));
    expect(names[names.indexOf('sheetData') + 1]).toBe('sheetCalcPr');
  });

  test('current: every flag cleared, completion recorded, every setting kept', () => {
    const store = createSaveCopyStore(open(typed()));
    expect(write(store, typedResults(true)).ok).toBe(true);
    const pkg = reopen(store.package);
    expect(sheetFlag(pkg)).toBeNull();
    expect(calcPr(pkg)).toEqual({
      calcId: '191029',
      calcMode: 'manual',
      iterate: '1',
      iterateCount: '7',
      forceFullCalc: '1',
      calcCompleted: '1',
    });
  });

  test('the workbook is current only when every sheet that can hold a formula is, read or not', () => {
    const store = createSaveCopyStore(open(twoSheets()));
    expect(
      write(store, results([sheet('S', true, [cached('B1', 'A1+1', num(2))])], true))
    ).toMatchObject({ rejection: { code: 'bad-value', subject: 'T' } });
    const unread = open({
      ...twoSheets(),
      sheets: [twoSheets().sheets[0]!],
      extraParts: [
        [
          'xl/worksheets/other.xml',
          'application/xml',
          new TextEncoder().encode(
            '<?xml version="1.0" encoding="UTF-8"?><o:sheet xmlns:o="urn:other"><o:c><o:f>1</o:f></o:c></o:sheet>'
          ),
          'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet',
        ],
      ],
      extraSheets: '<sheet name="M" sheetId="9" r:id="rIdX1"/>',
    });
    const withUnread = createSaveCopyStore(unread);
    expect(
      write(withUnread, results([sheet('S', true, [cached('B1', 'A1+1', num(2))])], true))
    ).toMatchObject({ rejection: { code: 'bad-value', subject: 'M' } });
    expect(write(withUnread, results([sheet('S', true, [cached('B1', 'A1+1', num(2))])])).ok).toBe(
      true
    );
    expect(calcPr(withUnread.package)).toMatchObject({ fullCalcOnLoad: '1', calcCompleted: '0' });
  });

  test('an incomplete write makes x:calcPr in its place when the workbook has none', () => {
    const pinned = open(twoSheets());
    const main = xmlPartOf(pinned, '/xl/workbook.xml')!;
    const root = {
      ...main.root,
      children: main.root.children.filter((n) => !(n.type === 'element' && n.local === 'calcPr')),
    };
    const parts = new Map(pinned.parts);
    parts.set(main.partName, { kind: 'xml', partName: main.partName, xml: { ...main, root } });
    const store = createSaveCopyStore({ parts });
    expect(write(store, results([sheet('T', false, [])])).ok).toBe(true);
    const pkg = reopen(store.package);
    expect(calcPr(pkg)).toEqual({ fullCalcOnLoad: '1', calcCompleted: '0' });
  });

  test('a cache write sets no stale flag and keeps the calculation chain (18.6)', () => {
    const pinned = open({
      sheets: [{ name: 'S', rows: row(1, [c('A1', 1), c('B1', 0, { f: 'A1*2' })]) }],
      calcPr: 'calcId="191029"',
      extraParts: [
        [
          'xl/calcChain.xml',
          CHAIN_TYPE,
          new TextEncoder().encode(
            '<?xml version="1.0" encoding="UTF-8"?><calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="B1" i="1"/></calcChain>'
          ),
          CHAIN_REL,
        ],
      ],
    });
    const store = createSaveCopyStore(pinned);
    expect(write(store, results([sheet('S', true, [cached('B1', 'A1*2', num(2))])], true)).ok).toBe(
      true
    );
    const pkg = reopen(store.package);
    expect(calcPr(pkg)).toEqual({ calcId: '191029' });
    expect({
      part: pkg.parts.has('/xl/calcChain.xml'),
      rel: relationshipsOf(pkg, '/xl/workbook.xml').some((r) => r.type === CHAIN_REL),
      type: contentTypeOf(pkg, '/xl/calcChain.xml') === CHAIN_TYPE,
    }).toEqual({ part: true, rel: true, type: true });
    // Only the cells' sheet changed; every other part is the pinned object.
    for (const [name, part] of store.package.parts)
      if (name !== S1) expect([name, part === pinned.parts.get(name)]).toEqual([name, true]);
  });
});

describe('the save copy and the live store', () => {
  test('a pending save with supplied results; the live store keeps its revision and history', () => {
    const live = new WorkbookDocumentStore(
      open({
        sheets: [{ name: 'S', rows: row(1, [c('A1', 1), c('B1', 2, { f: 'A1*2' })]) }],
        calcPr: 'calcId="191029"',
        extraParts: [
          [
            'xl/calcChain.xml',
            CHAIN_TYPE,
            new TextEncoder().encode(
              '<?xml version="1.0" encoding="UTF-8"?><calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="B1" i="1"/></calcChain>'
            ),
            CHAIN_REL,
          ],
        ],
      })
    );
    // An input edit makes the results stale; a formula edit drops the chain.
    const edit: WorkbookOp[] = [
      { op: 'setCellValue', sheet: 'S', ref: 'A1', value: { type: 'number', value: 5 } },
      { op: 'setCellValue', sheet: 'S', ref: 'C1', value: { type: 'formula', text: 'B1+A1' } },
    ];
    expect(live.transact(edit).ok).toBe(true);
    const revision = live.revision;
    const pinned = live.saveCopy();
    expect(calcPr(pinned)).toMatchObject({ fullCalcOnLoad: '1' });
    expect(pinned.parts.has('/xl/calcChain.xml')).toBe(false);
    const store = createSaveCopyStore(pinned);
    const r = write(
      store,
      results(
        [sheet('S', true, [cached('B1', 'A1*2', num(10)), cached('C1', 'B1+A1', num(15))])],
        true
      )
    );
    expect(r.ok).toBe(true);
    const pkg = reopen(store.package);
    expect([readCell(pkg, 'B1').v, readCell(pkg, 'C1').v]).toEqual(['10', '15']);
    expect(calcPr(pkg)).toEqual({ calcId: '191029' });
    expect(relationshipsOf(pkg, '/xl/workbook.xml').some((x) => x.type === CHAIN_REL)).toBe(false);
    // The live store did not change: the package, the revision, the stale flag, and its undo.
    expect(live.package).toBe(pinned);
    expect(live.revision).toBe(revision);
    expect(calcPr(live.package)).toMatchObject({ fullCalcOnLoad: '1' });
    expect(readCell(live.package, 'B1').v).toBe('2');
    expect(live.undo().ok).toBe(true);
    expect(readCell(live.package, 'A1').v).toBe('1');
  });

  test('a failed write publishes nothing: one refused sheet refuses the whole write', () => {
    const pinned = open(typed());
    const store = createSaveCopyStore(pinned);
    const r = write(
      store,
      results([sheet('S', false, [cached('B1', 'A1*2', num(8))]), sheet('T', false, [])])
    );
    expect(r).toMatchObject({ ok: false, rejection: { code: 'unknown-sheet' } });
    expect([store.package === pinned, store.revision, store.saveCopy() === pinned]).toEqual([
      true,
      0,
      true,
    ]);
  });

  test('a write that changes no cache and no flag commits nothing', () => {
    const store = createSaveCopyStore(
      open({
        sheets: [{ name: 'S', rows: row(1, [c('B1', 2, { f: '1+1' })]) }],
        calcPr: 'calcId="1"',
      })
    );
    expect(write(store, results([sheet('S', true, [cached('B1', '1+1', num(2))])], true))).toEqual({
      ok: true,
      revision: 0,
    });
  });
});

describe('guards: an internal write, outside every client batch', () => {
  const r = typedResults(false);

  test('a live store refuses the write and stays as it was', () => {
    const pinned = open(typed());
    const live = new WorkbookDocumentStore(pinned);
    const made = cachedResultsWrite(r);
    // @ts-expect-error The write is not a WorkbookOp.
    expect(live.transact([made])).toMatchObject({ ok: false, rejection: { code: 'bad-value' } });
    // @ts-expect-error The write is not a WorkbookOp.
    expect(live.dryRun([made])).toMatchObject({ ok: false, rejection: { code: 'bad-value' } });
    expect([live.package === pinned, live.revision]).toEqual([true, 0]);
  });

  test('an object of the same shape that cachedResultsWrite did not make is refused', () => {
    const forged = { op: CACHED_RESULTS_OP, results: r };
    const store = createSaveCopyStore(open(typed()));
    expect(store.transact([forged as never])).toMatchObject({ rejection: { code: 'bad-value' } });
    expect(store.transact([{ ...cachedResultsWrite(r) } as never])).toMatchObject({
      rejection: { code: 'bad-value' },
    });
    const live = new WorkbookDocumentStore(open(typed()));
    expect(live.transact([forged as never])).toMatchObject({ rejection: { code: 'bad-value' } });
    expect(store.revision).toBe(0);
  });

  test('the save-copy store takes no client op, no second op, and no history', () => {
    const store = createSaveCopyStore(open(typed()));
    const set: WorkbookOp = {
      op: 'setCellValue',
      sheet: 'S',
      ref: 'A1',
      value: { type: 'number', value: 1 },
    };
    expect(store.transact([set as never])).toMatchObject({ rejection: { code: 'bad-value' } });
    expect(store.transact([cachedResultsWrite(r), set] as never)).toMatchObject({
      rejection: { code: 'bad-value' },
    });
    expect(
      store.transact([cachedResultsWrite(r)], { recordsHistory: true } as never)
    ).toMatchObject({
      rejection: { code: 'bad-value' },
    });
    expect(store.transact([cachedResultsWrite(r)], { baseRevision: 3 })).toMatchObject({
      rejection: { code: 'stale-revision' },
    });
    expect(store.transact([cachedResultsWrite(r)]).ok).toBe(true);
    const asStore = store as unknown as WorkbookDocumentStore;
    expect([asStore.canUndo, asStore.canRedo]).toEqual([false, false]);
  });

  test('the write is a frozen copy: a later change of the input changes nothing', () => {
    const input = {
      sheets: [{ sheet: 'S', current: false, cells: [cached('B1', 'A1*2', num(8))] }],
      workbookCurrent: false,
    };
    const made = cachedResultsWrite(input);
    input.sheets[0]!.cells[0] = cached('B1', 'A1*2', num(99));
    expect(Object.isFrozen(made.results.sheets[0]!.cells[0]!.result)).toBe(true);
    const store = createSaveCopyStore(open(typed()));
    expect(store.transact([made]).ok).toBe(true);
    expect(readCell(store.package, 'B1').v).toBe('8');
  });
});
