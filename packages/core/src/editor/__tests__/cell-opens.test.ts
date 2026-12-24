// Whether the active cell can open an editor (`CellEditing.opens`), which the formula help asks
// before a key or a press acts. The answer is the one of `begin`, and reading it changes nothing: no
// editor opens, no refusal is kept, replaced or announced, and nothing is painted or scrolled.
//
// A locked cell (`x:protection/@locked`, `CT_CellProtection`, ECMA-376 Part 1, 18.8.33) of a
// protected sheet (18.3.1.85), a cell in a hidden row (`x:row/@hidden`, `CT_Row`, 18.3.1.73), and a
// cell of an array formula (`x:f`, `CT_CellFormula`, 18.3.1.40) open no editor.

import { describe, expect, test } from 'bun:test';
import { Window } from 'happy-dom';
import { buildXlsx, c, row, type FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import { EN_US } from '../../cascade/index.ts';
import {
  parseCellRef,
  readXlsx,
  WorkbookDocumentStore,
  workbookIndex,
  type WorkbookOp,
} from '../../store/index.ts';
import { CellEditing, type EditingHost, type EditTarget } from '../cell-editing.ts';
import type { EditRefusal } from '../cell-input.ts';
import { selectCell } from '../selection.ts';

const OTHER =
  '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ' +
  'xmlns:x="urn:example:x"><mc:Choice Requires="x"><e:x xmlns:e="urn:example:e">keep</e:x>' +
  '</mc:Choice></mc:AlternateContent>';
/** A cell in the format that unlocks it, with `content`. */
const free = (ref: string, content: string) => `<c r="${ref}" s="1">${content}</c>`;
const ARRAY = '<f t="array" ref="A3:A4">B1:B2</f><v>1</v>';
const PLAIN: FixtureSheet = {
  name: 'S',
  rows:
    row(1, [c('A1', 1), c('B1', 2)]) +
    row(2, [`<c r="A2"><v>2</v>${OTHER}</c>`]) +
    row(3, [`<c r="A3">${ARRAY}</c>`]) +
    row(4, [c('A4', 2)]) +
    row(5, [`<c r="A5"><v>2</v>${OTHER}</c>`], 'hidden="1"'),
};
const PROTECTED: FixtureSheet = {
  name: 'S',
  beforeMerges: '<sheetProtection sheet="1"/>',
  rows:
    row(1, [c('A1', 1), free('B1', '<v>2</v>')]) +
    row(2, [`<c r="A2"><v>2</v>${OTHER}</c>`, free('B2', `<v>2</v>${OTHER}`)]) +
    row(5, [c('A5', 1)], 'hidden="1"'),
};

function targetOf(sheet: FixtureSheet, ref: string): EditTarget {
  const base = 'numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"';
  const unlocked = `<xf ${base} applyProtection="1"><protection locked="0"/></xf>`;
  const read = readXlsx(buildXlsx({ sheets: [sheet], styles: { cellXfs: [unlocked] } }));
  if (!read.ok) throw new Error('the workbook did not open');
  const { pkg } = read;
  const index = workbookIndex(pkg)!;
  const { row: r, col } = parseCellRef(ref)!;
  const cell = { row: r, col };
  const store = new WorkbookDocumentStore(pkg);
  const selection = selectCell(0, cell, []);
  return {
    store,
    pkg,
    index,
    sheet: 0,
    entry: index.sheets[0]!,
    selection,
    focus: cell,
    revision: 0,
  };
}

/** The commands over one target, with each call that shows, says or moves something. */
function mount(target: EditTarget | null, { viewing = false, attached = true } = {}) {
  const now = { target, viewing };
  const calls: string[] = [];
  const note = (name: string) => () => void calls.push(name);
  const host: EditingHost = {
    target: () => now.target,
    viewing: () => now.viewing,
    loading: () => false,
    locale: () => EN_US,
    t: (key) => key,
    surface: () => null,
    say: note('say'),
    holds: () => true,
    silence: note('silence'),
    merges: () => [],
    cellFont: () => ({ family: 'Carlito', sizePt: 11 }),
    publish: note('publish'),
    publishDraft: note('publishDraft'),
    schedule: note('schedule'),
    render: note('render'),
    reveal: note('reveal'),
    showSheet: note('showSheet'),
    moveFrom: note('moveFrom'),
    restore: note('restore'),
  };
  const edits = new CellEditing(host);
  const stage = new Window().document.createElement('div') as unknown as HTMLElement;
  if (attached) edits.attach(stage);
  const state = () => ({
    editing: edits.editing,
    draft: edits.draft,
    opened: edits.opened,
    changed: edits.changed,
    refusal: edits.refusal,
    held: edits.held,
    refusedBy: edits.refusedBy,
    open: edits.field !== null,
    revision: now.target?.store.revision,
    stage: stage.outerHTML,
  });
  /** Read `opens`, and require that it changed and called nothing. */
  const opens = (): boolean => {
    const before = state();
    calls.length = 0;
    const answer = edits.opens;
    expect(state()).toEqual(before);
    // The same object: a refusal that is kept again would be another event for the host.
    expect(edits.refusal).toBe(before.refusal);
    expect(calls).toEqual([]);
    return answer;
  };
  return { edits, now, calls, opens };
}

describe('the answer before an edit opens', () => {
  const cases: readonly (readonly [string, FixtureSheet, string, EditRefusal['code'] | null])[] = [
    ['a cell with a value', PLAIN, 'A1', null],
    ['a cell that the sheet does not hold', PLAIN, 'D9', null],
    ['an unlocked cell of a protected sheet', PROTECTED, 'B1', null],
    ['a cell in a hidden row', PLAIN, 'A5', 'hidden-entry'],
    ['a locked cell', PROTECTED, 'A1', 'locked'],
    ['a locked cell that the sheet does not hold', PROTECTED, 'D9', 'locked'],
    ['content that no edit can keep', PLAIN, 'A2', 'cell-alternate-content'],
    ['such content in an unlocked cell', PROTECTED, 'B2', 'cell-alternate-content'],
    ['a cell of an array formula', PLAIN, 'A4', 'shared-formula'],
    // The first reason of several: a hidden cell, then a locked one, then its content.
    ['a hidden cell that is locked', PROTECTED, 'A5', 'hidden-entry'],
    ['a locked cell with such content', PROTECTED, 'A2', 'locked'],
  ];
  test.each(cases)('%s', (_, sheet, ref, code) => {
    const { edits, calls, opens } = mount(targetOf(sheet, ref));
    expect(opens()).toBe(code === null);
    // `begin` gives the same answer, and does act on it.
    const begun = edits.begin(undefined, 'edit', false);
    expect(begun.ok ? null : begun.refusal.code).toBe(code);
    expect(edits.editing).toBe(code === null);
    expect(edits.refusal?.code ?? null).toBe(code);
    expect(calls).toEqual(code ? ['say', 'publish'] : ['reveal', 'publish', 'render']);
  });

  test('checking the formula cue leaves a refused entry in the locked cell', () => {
    const { edits, opens } = mount(targetOf(PROTECTED, 'A1'));
    expect(edits.begin('8').ok).toBe(false);
    const held = edits.held;
    expect(held).toMatchObject({ code: 'locked', subject: 'A1' });
    expect(opens()).toBe(false);
    expect(edits.held).toBe(held);
    expect(edits.commitMoving('down')).toMatchObject({ ok: false, refusal: { code: 'locked' } });
  });

  test('view mode, no workbook, and no mounted grid open none', () => {
    const target = targetOf(PLAIN, 'A1');
    for (const [m, code] of [
      [mount(target, { viewing: true }), 'view-mode'],
      [mount(null), 'not-editable'],
      [mount(target, { attached: false }), 'not-editable'],
    ] as const) {
      expect(m.opens()).toBe(false);
      const begun = m.edits.begin();
      expect(begun.ok ? null : begun.refusal.code).toBe(code);
    }
  });
});

describe('what stays as it is', () => {
  test('an earlier refusal, also when the next cell can open an edit', () => {
    const m = mount(targetOf(PROTECTED, 'A1'));
    expect(m.edits.begin().ok).toBe(false);
    expect(m.opens()).toBe(false);
    m.now.target = targetOf(PLAIN, 'A1');
    expect(m.opens()).toBe(true);
    expect([m.edits.refusal?.code, m.edits.refusedBy]).toEqual(['locked', 'open']);
  });

  test('an open edit and its draft, with or without a change', () => {
    const m = mount(targetOf(PLAIN, 'A1'));
    expect(m.edits.begin(undefined, 'edit', false).ok).toBe(true);
    expect(m.opens()).toBe(true);
    expect([m.edits.draft, m.edits.changed]).toEqual(['1', false]);
    expect(m.edits.typeInBar('=B1', false).ok).toBe(true);
    expect(m.opens()).toBe(true);
    // The open edit answers, not the cell under it.
    m.now.target = targetOf(PLAIN, 'A5');
    expect(m.opens()).toBe(true);
    expect([m.edits.draft, m.edits.changed]).toEqual(['=B1', true]);
  });

  test('the text and the next commit, after the answer', () => {
    const m = mount(targetOf(PLAIN, 'B1'));
    expect(m.opens()).toBe(true);
    expect(m.edits.begin('7', 'enter', false).ok).toBe(true);
    expect(m.opens()).toBe(true);
    const sent: WorkbookOp[] = [];
    const { store } = m.now.target!;
    const transact = store.transact.bind(store);
    store.transact = (ops, ...rest) => (sent.push(...ops), transact(ops, ...rest));
    expect(m.edits.commit().ok).toBe(true);
    expect(sent).toMatchObject([
      { op: 'setCellValue', ref: 'B1', value: { type: 'number', value: 7 } },
    ]);
    expect(store.revision).toBe(1);
  });
});
