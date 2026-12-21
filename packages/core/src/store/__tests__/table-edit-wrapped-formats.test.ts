// A format change of a header cell when the table list of the sheet depends on Markup
// Compatibility (change `workbook-table-editing`, task 2.1). The header cell shows the name of its
// column (`x:tableColumn/@name`, `CT_TableColumn`, ECMA-376 Part 1, 18.5.1.3), and the number
// format of its `@s` (`x:xf` of `x:cellXfs`, 18.8.10; `x:numFmt`, 18.8.30) can hide or decorate
// that text. With a plain `x:tableParts` (18.3.1.95) the guard compares the shown caption with
// the column name. With a list inside `mc:AlternateContent` (Part 3, 7.5) or `mc:ProcessContent`
// (Part 3, 7.3) it cannot read the names, so a change of the number format refuses, and a change
// of the font passes, as it does with a plain list. Each workbook is a small synthetic fixture.

import { describe, expect, test } from 'bun:test';
import { strFromU8, unzipSync } from 'fflate';
import { saveXlsx } from '../package-write/save.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import type { WorkbookOp } from '../store/ops.ts';
import { fruitWorkbook, open, tablesOn } from './table-edit-helpers.ts';

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const alternate = (body: string) =>
  `<mc:AlternateContent xmlns:mc="${MC}" xmlns:foo="urn:example:opt">` +
  `<mc:Choice Requires="foo">${body}</mc:Choice><mc:Fallback>${body}</mc:Fallback></mc:AlternateContent>`;
const processed = (body: string) =>
  `<foo:carry xmlns:mc="${MC}" xmlns:foo="urn:example:opt" mc:Ignorable="foo" ` +
  `mc:ProcessContent="foo:carry">${body}</foo:carry>`;
const xf = (id: number, fontId = 0) =>
  `<xf numFmtId="${id}" fontId="${fontId}" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`;
const list = '<tableParts count="1"><tablePart r:id="rIdT1"/></tableParts>';

const LISTS = [
  ['plain', (s: string) => s],
  ['alternate', alternate],
  ['processed', processed],
] as const;

/** Cell formats after the default at index 0: 1 hides text, 2 decorates it, 3 is General. */
const CELL_XFS = [xf(164), xf(165), xf(0)];
const NUM_FMTS = [
  '<numFmt numFmtId="164" formatCode="0;0;0;"/>',
  '<numFmt numFmtId="165" formatCode="0;0;0;&quot;prefix &quot;@"/>',
];

function store(wrap: (s: string) => string) {
  const wb = fruitWorkbook({ tableParts: wrap(list) });
  const pkg = open({ ...wb, styles: { numFmts: NUM_FMTS, cellXfs: CELL_XFS } });
  return { pkg, store: new WorkbookDocumentStore(pkg) };
}

const formatIndex = (index: number, ref = 'B1'): WorkbookOp => ({
  op: 'setCellFormatIndex',
  sheet: 'S',
  ref,
  index,
});

describe('a number format that hides or decorates a header refuses', () => {
  for (const [kind, wrap] of LISTS)
    for (const [mode, index] of [
      ['hide', 1],
      ['decorate', 2],
    ] as const)
      test(`${kind} list: ${mode}`, () => {
        const { pkg, store: s } = store(wrap);
        const r = s.transact([formatIndex(index)]);
        expect(r.ok ? 'accepted' : r.rejection.code).toBe(
          kind === 'plain' ? 'table-header' : 'table-unverified'
        );
        expect(s.package).toBe(pkg);
        expect(s.revision).toBe(0);
      });
});

describe('a header that already has a cell format', () => {
  for (const [kind, wrap] of LISTS)
    test(`${kind} list: General, then a format that hides the text`, () => {
      const { store: s } = store(wrap);
      expect(s.transact([formatIndex(3)]).ok).toBe(true);
      const kept = s.package;
      const r = s.transact([formatIndex(1)]);
      expect(r.ok ? 'accepted' : r.rejection.code).toBe(
        kind === 'plain' ? 'table-header' : 'table-unverified'
      );
      expect(s.package).toBe(kept);
    });
});

describe('a format change that keeps the number format passes', () => {
  for (const [kind, wrap] of LISTS) {
    test(`${kind} list: bold`, () => {
      const { store: s } = store(wrap);
      const r = s.transact([{ op: 'applyFormat', sheet: 'S', ref: 'B1', patch: { bold: true } }]);
      expect(r.ok).toBe(true);
      for (const step of ['edited', 'undone', 'redone'] as const) {
        if (step === 'undone') expect(s.undo().ok).toBe(true);
        if (step === 'redone') expect(s.redo().ok).toBe(true);
        const saved = unzipSync(saveXlsx(s.package));
        expect(strFromU8(saved['xl/tables/table1.xml']!)).toContain('name="Qty"');
      }
    });

    test(`${kind} list: another cell format with General`, () => {
      const { store: s } = store(wrap);
      expect(s.transact([formatIndex(3)]).ok).toBe(true);
    });
  }

  test('control: a record cell of a wrapped list takes any number format', () => {
    const { store: s } = store(alternate);
    expect(s.transact([formatIndex(1, 'B2')]).ok).toBe(true);
    expect(tablesOn(s.package, 'S')).toEqual([]);
  });
});
