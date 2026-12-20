// The cached results write of a save copy (server task 2.4): what it refuses so that no content
// is lost and no result is certified for a formula that it cannot read, and what it costs.
// - An element child of `x:v` (`ST_Xstring`, ECMA-376 Part 1, 18.3.1.96) or of `x:f`
//   (`CT_CellFormula`, 18.3.1.40) that a reader can ignore or unwrap (Part 3, 7.2, 7.3 and 9.2
//   to 9.4): the cell keeps its markup and stays unresolved.
// - A shared child (18.3.1.40, `ST_CellFormulaType` 18.18.6): its own text is ignored and the
//   master overrides; group indexes (`@si`, `xsd:unsignedInt`) compare as numbers; the child must
//   be inside the master range (`@ref`, `ST_Ref` 18.18.62).
// - A current sheet (`x:sheetCalcPr`, 18.3.1.79) holds no `x:f` that is not the direct formula
//   of a cell with a result.
// - A sheet that is not current takes earlier results and keeps its flag; the workbook flags
//   (`x:calcPr`, 18.2.2) record an incomplete calculation.
// - One committed write for each save-copy store, and one workbook index for each write.
// Each workbook is a small synthetic fixture; each result is supplied by the test.

import { describe, expect, test } from 'bun:test';
import {
  buildXlsx,
  c,
  row,
  type FixtureWorkbook,
} from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx, xmlPartOf, type XlsxPackage } from '../package/package.ts';
import type { Element } from '../package/tree.ts';
import { attr, child, textOf } from '../package/query.ts';
import { saveXlsx } from '../package-write/save.ts';
import { workbookIndex } from '../workbook/workbook-index.ts';
import { cellKey, sheetIndex } from '../workbook/sheet-index.ts';
import { parseCellRef } from '../cell-ref.ts';
import { createSaveCopyStore, type SaveCopyStore } from '../store/document-store.ts';
import {
  cachedResultsWrite,
  type CachedCell,
  type CachedResult,
  type CachedResults,
  type CachedSheet,
} from '../store/cached-results.ts';

const S1 = '/xl/worksheets/sheet1.xml';
const WORKSHEET_REL =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const U = 'urn:synthetic:test';
const DECL = `xmlns:mc="${MC}" xmlns:u="${U}" mc:Ignorable="u"`;
/** An ignorable element that a reader ignores, with its content (Part 3, 9.2). */
const note = (body: string) => `<u:note ${DECL}>${body}</u:note>`;
/** An ignorable element that a reader unwraps: its content stays (Part 3, 7.3 and 9.2). */
const unwrap = (body: string) => `<u:keep ${DECL} mc:ProcessContent="u:keep">${body}</u:keep>`;
const INCOMPLETE = 'fullCalcOnLoad="1" calcCompleted="0"';

function open(wb: FixtureWorkbook): XlsxPackage {
  const read = readXlsx(buildXlsx(wb));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

function reopen(pkg: XlsxPackage): XlsxPackage {
  const read = readXlsx(saveXlsx(pkg));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

function cellOf(pkg: XlsxPackage, ref: string): Element {
  const a = parseCellRef(ref)!;
  return sheetIndex(xmlPartOf(pkg, S1)!).cells.get(cellKey(a.row, a.col))!.el;
}

const valueOf = (pkg: XlsxPackage, ref: string) => {
  const v = child(cellOf(pkg, ref), 'x:v');
  return v ? textOf(v) : null;
};
const noteOf = (pkg: XlsxPackage, ref: string) =>
  textOf(child(child(cellOf(pkg, ref), 'x:v'), { ns: U, local: 'note' }));
const calcPr = (pkg: XlsxPackage) => {
  const el = child(xmlPartOf(pkg, workbookIndex(pkg)!.mainPart)!.root, 'x:calcPr');
  return el ? Object.fromEntries(el.attrs.map((a) => [a.local, a.value])) : null;
};
const sheetFlag = (pkg: XlsxPackage) =>
  attr(child(xmlPartOf(pkg, S1)!.root, 'x:sheetCalcPr'), 'fullCalcOnLoad') ?? null;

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
const write = (store: SaveCopyStore, r: CachedResults, baseRevision?: number) =>
  store.transact([cachedResultsWrite(r)], baseRevision === undefined ? {} : { baseRevision });

describe('markup that a reader can ignore or unwrap', () => {
  const withNote = () =>
    open({
      sheets: [
        {
          name: 'S',
          rows: row(1, [c('A1', 2), `<c r="B1"><f>A1+1</f><v>2${note('sentinel')}</v></c>`]),
        },
      ],
      calcPr: 'calcId="1"',
    });

  test('a result never replaces a cached value with an element child', () => {
    const pinned = withNote();
    const store = createSaveCopyStore(pinned);
    expect(write(store, results([sheet('S', true, [cached('B1', 'A1+1', num(3))])], true))).toEqual(
      {
        ok: false,
        rejection: {
          code: 'cell-alternate-content',
          detail: 'the cached value holds markup',
          subject: 'S!B1',
        },
      }
    );
    expect(store.package).toBe(pinned);
    expect(store.revision).toBe(0);
  });

  test('the cell stays unresolved with its markup, and the flags record it', () => {
    const store = createSaveCopyStore(withNote());
    expect(write(store, results([sheet('S', false, [cached('B1', 'A1+1', null)])])).ok).toBe(true);
    const saved = reopen(store.package);
    expect([valueOf(saved, 'B1'), noteOf(saved, 'B1'), sheetFlag(saved)]).toEqual([
      '2sentinel',
      'sentinel',
      '1',
    ]);
    expect(calcPr(saved)).toMatchObject({ fullCalcOnLoad: '1', calcCompleted: '0' });
  });

  test('a formula with an element child has no identity', () => {
    const pinned = open({
      sheets: [{ name: 'S', rows: row(1, [`<c r="A1"><f>1+2${note('3')}</f><v>9</v></c>`]) }],
      calcPr: INCOMPLETE,
    });
    for (const text of ['1+2', '1+23']) {
      const r = write(
        createSaveCopyStore(pinned),
        results([sheet('S', true, [cached('A1', text, num(24))])], true)
      );
      expect(r).toMatchObject({
        ok: false,
        rejection: { code: 'cell-alternate-content', subject: 'S!A1' },
      });
    }
  });

  test('a formula that a reader unwraps keeps its sheet incomplete', () => {
    const pinned = open({
      sheets: [
        {
          name: 'S',
          calcPr: 'fullCalcOnLoad="1"',
          rows: row(1, [`<c r="A1">${unwrap('<f>1+2</f>')}<v>9</v></c>`, c('B1', 4, { f: '2*2' })]),
        },
      ],
      calcPr: INCOMPLETE,
    });
    const current = results([sheet('S', true, [cached('B1', '2*2', num(4))])], true);
    expect(write(createSaveCopyStore(pinned), current)).toEqual({
      ok: false,
      rejection: {
        code: 'bad-value',
        detail: 'the sheet is not current: a formula is outside its cells',
        subject: 'S',
      },
    });
    const store = createSaveCopyStore(pinned);
    expect(write(store, results([sheet('S', false, [cached('B1', '2*2', num(4))])])).ok).toBe(true);
    const saved = reopen(store.package);
    expect([valueOf(saved, 'A1'), sheetFlag(saved), calcPr(saved)]).toEqual([
      '9',
      '1',
      { fullCalcOnLoad: '1', calcCompleted: '0' },
    ]);
  });

  test('a formula in a row that the index does not read keeps its sheet incomplete', () => {
    const wrappedRow =
      `<mc:AlternateContent xmlns:mc="${MC}"><mc:Fallback>` +
      row(2, [c('A2', 5, { f: '2+3' })]) +
      '</mc:Fallback></mc:AlternateContent>';
    const pinned = open({
      sheets: [{ name: 'S', rows: row(1, [c('B1', 4, { f: '2*2' })]) + wrappedRow }],
    });
    const r = write(
      createSaveCopyStore(pinned),
      results([sheet('S', true, [cached('B1', '2*2', num(4))])], true)
    );
    expect(r.ok).toBe(false);
  });
});

describe('shared formula identity', () => {
  /** B1 is the master over `ref`. B2 has its own text and can spell the same group differently. */
  function shared(
    o: { childText?: string; si?: string; masterSi?: string; ref?: string; master?: string } = {}
  ) {
    const { childText = '', si = '7', masterSi = '7', ref = 'B1:B2', master = 'A1*2' } = o;
    return open({
      sheets: [
        {
          name: 'S',
          rows:
            row(1, [
              c('A1', 2),
              `<c r="B1"><f t="shared" ref="${ref}" si="${masterSi}">${master}</f><v>0</v></c>`,
            ]) +
            row(2, [c('A2', 3), `<c r="B2"><f t="shared" si="${si}">${childText}</f><v>0</v></c>`]),
        },
      ],
      calcPr: INCOMPLETE,
    });
  }
  const both = (child: string, value = 6, master = 'A1*2') =>
    results(
      [
        sheet('S', true, [
          cached('B1', master, num(4), 'shared'),
          cached('B2', child, num(value), 'shared'),
        ]),
      ],
      true
    );

  test('the master overrides the text of a child', () => {
    const pinned = shared({ childText: '99' });
    const store = createSaveCopyStore(pinned);
    expect(write(store, both('A2*2'))).toEqual({ ok: true, revision: 1 });
    expect(valueOf(reopen(store.package), 'B2')).toBe('6');
    expect(write(createSaveCopyStore(pinned), both('99', 99))).toMatchObject({
      ok: false,
      rejection: { code: 'stale-revision', subject: 'S!B2' },
    });
  });

  // CT_CellFormula/@si is an xsd:unsignedInt (ECMA-376 Part 1, 18.3.1.40).
  // XML whitespace, signs and leading zeros do not change the group number.
  test.each([
    ['7', '007'],
    ['07', '7'],
    ['7', '+7'],
    [' +007 ', ' 7 '],
    ['-0', '+000'],
    ['4294967295', '+04294967295'],
  ])('the save keeps the group spellings %s and %s', (masterSi, si) => {
    const pinned = shared({ masterSi, si, childText: '99', master: '_x0041_1*2' });
    const store = createSaveCopyStore(pinned);
    expect(write(store, both('A2*2'))).toEqual({ ok: true, revision: 1 });
    const saved = reopen(store.package);
    const master = child(cellOf(saved, 'B1'), 'x:f');
    const member = child(cellOf(saved, 'B2'), 'x:f');
    expect([attr(master, 'si'), attr(member, 'si')]).toEqual([masterSi, si]);
    expect([textOf(master), textOf(member)]).toEqual(['_x0041_1*2', '99']);
    expect([valueOf(saved, 'B1'), valueOf(saved, 'B2')]).toEqual(['4', '6']);
    expect(valueOf(pinned, 'B2')).toBe('0');
  });

  test('an invalid group leaves the save copy unchanged', () => {
    for (const si of ['-7', '4294967296', '7.0', '7e0', '+', '', '7 0', '\u00a07']) {
      const pinned = shared({ si, childText: 'A2*2' });
      const store = createSaveCopyStore(pinned);
      expect(write(store, both('A2*2'))).toMatchObject({
        ok: false,
        rejection: { code: 'shared-formula', subject: 'S!B2' },
      });
      expect(store.package).toBe(pinned);
      expect(store.revision).toBe(0);
    }
  });

  test('a formula with t shared and no si uses only its own decoded text', () => {
    const rows = row(1, [c('A1', 2), '<c r="B1"><f t="shared">_x0041_1*2</f><v>9</v></c>']);
    const pinned = open({ sheets: [{ name: 'S', rows }], calcPr: INCOMPLETE });
    const store = createSaveCopyStore(pinned);
    const claim = (text: string) =>
      results([sheet('S', true, [cached('B1', text, num(4), 'shared')])], true);
    expect(write(store, claim('A1*3'))).toMatchObject({
      ok: false,
      rejection: { code: 'stale-revision' },
    });
    expect(store.package).toBe(pinned);
    expect(write(store, claim('A1*2'))).toEqual({ ok: true, revision: 1 });
    const saved = reopen(store.package);
    expect(attr(child(cellOf(saved, 'B1'), 'x:f'), 'si')).toBeUndefined();
    expect(valueOf(saved, 'B1')).toBe('4');
  });

  test('a child outside the master range has no identity', () => {
    expect(write(createSaveCopyStore(shared({ ref: 'B1:B1' })), both('A2*2'))).toEqual({
      ok: false,
      rejection: {
        code: 'shared-formula',
        detail: 'no master range of the shared group holds the cell',
        subject: 'S!B2',
      },
    });
  });

  test('a partial write cannot use a master outside its range or without text', () => {
    for (const pinned of [shared({ ref: 'B2' }), shared({ master: '' })]) {
      const store = createSaveCopyStore(pinned);
      const onlyChild = results([sheet('S', false, [cached('B2', 'A2*2', num(6), 'shared')])]);
      expect(write(store, onlyChild)).toMatchObject({ ok: false, rejection: { subject: 'S!B2' } });
      expect(store.package).toBe(pinned);
    }
  });

  test.each(['B2:B3', 'invalid'])('a second master with range %s gives no identity', (ref) => {
    const pinned = open({
      sheets: [
        {
          name: 'S',
          rows:
            row(1, [
              c('A1', 2),
              '<c r="B1"><f t="shared" ref="B1:B3" si="7">A1*2</f><v>0</v></c>',
            ]) +
            row(2, [`<c r="B2"><f t="shared" ref="${ref}" si=" +07 ">A1*3</f><v>0</v></c>`]) +
            row(3, ['<c r="B3"><f t="shared" si="7"/><v>0</v></c>']),
        },
      ],
    });
    const r = write(
      createSaveCopyStore(pinned),
      results([sheet('S', false, [cached('B3', 'A3*2', num(0), 'shared')])])
    );
    expect(r).toMatchObject({ ok: false, rejection: { code: 'shared-formula', subject: 'S!B3' } });
  });

  test('the identity is the decoded master text, moved', () => {
    // `_x0041_` is `A` in an `ST_Xstring` (22.9.2.19): the child moves the decoded reference.
    const store = createSaveCopyStore(shared({ master: '_x0041_1*2' }));
    expect(write(store, both('A2*2', 6, 'A1*2'))).toEqual({ ok: true, revision: 1 });
  });

  test('a master with an element child gives its children no identity', () => {
    const r = write(createSaveCopyStore(shared({ master: `A1*2${note('0')}` })), both('A2*2'));
    expect(r).toMatchObject({
      ok: false,
      rejection: { code: 'cell-alternate-content', subject: 'S!B1' },
    });
    const child = write(
      createSaveCopyStore(shared({ master: `A1*2${note('0')}` })),
      results([sheet('S', false, [cached('B2', 'A2*2', num(6), 'shared')])])
    );
    expect(child).toMatchObject({
      ok: false,
      rejection: { code: 'cell-alternate-content', subject: 'S!B2' },
    });
  });
});

describe('an incomplete sheet', () => {
  test('takes results from an earlier calculation and keeps its flags', () => {
    const pinned = open({
      sheets: [
        {
          name: 'S',
          rows: row(1, [c('A1', 3), c('B1', 999, { f: 'A1*4' }), c('C1', 1, { f: 'A1+1' })]),
        },
      ],
      calcPr: 'calcId="1"',
    });
    const store = createSaveCopyStore(pinned);
    // B1 holds a value that an earlier calculation derived for the same formula; C1 has none.
    const earlier = results([
      sheet('S', false, [cached('B1', 'A1*4', num(8)), cached('C1', 'A1+1', null)]),
    ]);
    expect(write(store, earlier)).toEqual({ ok: true, revision: 1 });
    const saved = reopen(store.package);
    expect([valueOf(saved, 'B1'), valueOf(saved, 'C1'), sheetFlag(saved)]).toEqual(['8', '1', '1']);
    expect(calcPr(saved)).toEqual({ calcId: '1', fullCalcOnLoad: '1', calcCompleted: '0' });
    // The same results cannot certify the sheet or the workbook.
    const claim = results([sheet('S', true, earlier.sheets[0]!.cells.slice())], true);
    expect(write(createSaveCopyStore(pinned), claim)).toMatchObject({
      ok: false,
      rejection: { code: 'bad-value', subject: 'S!C1' },
    });
  });
});

describe('a save-copy store', () => {
  const pinned = () =>
    open({
      sheets: [{ name: 'S', rows: row(1, [c('A1', 2), c('B1', 0, { f: 'A1*2' })]) }],
      calcPr: INCOMPLETE,
    });
  const first = results([sheet('S', true, [cached('B1', 'A1*2', num(4))])], true);
  const later = results([sheet('S', false, [cached('B1', 'A1*2', null)])]);

  test('commits one write, with or without a base revision', () => {
    const store = createSaveCopyStore(pinned());
    expect(write(store, first)).toEqual({ ok: true, revision: 1 });
    const committed = store.package;
    for (const base of [undefined, 1]) {
      expect(write(store, later, base)).toMatchObject({
        ok: false,
        rejection: { code: 'stale-revision' },
      });
      expect([store.package, store.revision]).toEqual([committed, 1]);
    }
  });

  test('a write that changes nothing commits nothing', () => {
    const store = createSaveCopyStore(pinned());
    expect(write(store, results([]))).toEqual({ ok: true, revision: 0 });
    expect(write(store, first)).toEqual({ ok: true, revision: 1 });
  });
});

describe('work', () => {
  /** Relationship entries that a write visits: `Array.prototype.map` over worksheet relationships. */
  function relationshipVisits(size: number): number {
    const pkg = open({
      sheets: Array.from({ length: size }, (_, i) => ({
        name: `S${i}`,
        rows: row(1, [c('A1', 0, { f: '1+1' })]),
      })),
    });
    const store = createSaveCopyStore(pkg);
    const w = cachedResultsWrite(
      results(
        Array.from({ length: size }, (_, i) => sheet(`S${i}`, true, [cached('A1', '1+1', num(2))])),
        true
      )
    );
    const map = Array.prototype.map;
    let visits = 0;
    try {
      Array.prototype.map = function (this: unknown[], ...args: Parameters<typeof map>) {
        if ((this[0] as { type?: unknown } | undefined)?.type === WORKSHEET_REL)
          visits += this.length;
        return map.apply(this, args);
      } as typeof map;
      expect(store.transact([w]).ok).toBe(true);
    } finally {
      Array.prototype.map = map;
    }
    return visits;
  }

  test('one workbook index of each package: the relationship visits grow linearly', () => {
    // One index of the pinned package, one of the output (the touched part check), and the
    // relationships that the completion check reads: each one pass over the n worksheet
    // relationships and two others.
    for (const size of [4, 8, 16, 32]) expect(relationshipVisits(size)).toBe(3 * (size + 2));
  });
});
