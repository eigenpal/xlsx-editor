// The marks of a stored formula while its cell is selected (`formula-inspection.ts`). The formula
// (`CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40) names cells of its sheet (18.17.2.3). The bar and
// the grid show each reference in one color. The standard does not say how an editor shows this,
// so these tests hold the rules: only one selected cell, no edit, no write, and no moved selection.

import { afterEach, describe, expect, test } from 'bun:test';
import { buildXlsx, c, row, type FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import { connectEditor } from '../index.ts';
import { GEN, ManualScheduler, opened } from '../connection/__tests__/harness.ts';
import { flushEditor } from './flush-editor.ts';
import {
  destroyEditors,
  hover,
  hovers,
  key,
  mount,
  outlines,
  press,
  release,
  drag,
  revision,
  type,
  win,
  type Mounted,
  type Options,
} from './formula-draft-mount.ts';

afterEach(destroyEditors);

const F4 = { row: 3, col: 5 };
const amounts = (f4: string, extra: Partial<FixtureSheet> = {}): FixtureSheet => ({
  name: 'Costs',
  headings: true,
  rows: [
    row(1, [c('B1', 1), c('D1', 5)]),
    row(2, [c('B2', 2), c('D2', 10)]),
    row(3, [c('B3', 3), c('D3', 20)]),
    row(4, [c('D4', '=D2', { t: 'str' }), c('F4', 30, { f: f4 })]),
    row(5, [c('F5', 7)]),
  ].join(''),
  ...extra,
});
const OTHER: FixtureSheet = {
  name: 'Other',
  headings: true,
  rows: row(4, [c('A4', 1), c('F4', 1)]),
};

async function selected(f4 = 'SUM(D2:D3)', extra: Partial<FixtureSheet> = {}, more: Options = {}) {
  const m = await mount({ sheets: [amounts(f4, extra), OTHER], ...more });
  m.editor.select(F4);
  flushEditor(m.editor);
  return m;
}

const marks = (m: Mounted) => [...m.doc.querySelectorAll<HTMLElement>('.xlsx-formula-ink-mark')];
const lines = (m: Mounted) => [...m.host.querySelectorAll<HTMLElement>('.xlsx-formula-outline')];
const counts = (m: Mounted) => [marks(m).length, outlines(m)];
const color = (el: Element) => /xlsx-formula-color-\d/.exec(el.className)?.[0];
const strong = (m: Mounted) =>
  [...m.host.querySelectorAll('.xlsx-formula-outline--active')].map(color);
/** What an inspection must leave as it is. */
const state = (m: Mounted) => {
  const s = m.editor.snapshot();
  return [s.selectionRef, s.editing, s.editText, s.canUndo, s.refusal, revision(m), m.bar.value];
};

const box = (left: number, width: number) =>
  ({ left, top: 0, width, height: 20, right: left + width, bottom: 20 }) as DOMRect;
/** Give each mark a box 100 px wide, and put a pointer over the mark at `index` (-1: over none). */
async function point(m: Mounted, index: number, init: PointerEventInit = {}): Promise<void> {
  const view = m.doc.querySelector('.xlsx-formula-ink-view') as HTMLElement;
  view.getBoundingClientRect = () => box(0, 1000);
  marks(m).forEach((el, i) => {
    el.getClientRects = () => [box(i * 100, 100)] as unknown as DOMRectList;
  });
  const at = { clientX: index < 0 ? 900 : index * 100 + 50, clientY: 10, pointerType: 'mouse' };
  m.bar.dispatchEvent(new (win(m.bar).PointerEvent)('pointermove', { ...at, buttons: 0, ...init }));
  await new Promise((done) => win(m.bar).requestAnimationFrame(done));
  await new Promise((done) => win(m.bar).requestAnimationFrame(done));
}

describe('a selected stored formula', () => {
  test('marks its range in the bar and on the grid in one color, and opens no edit', async () => {
    const m = await selected();
    expect(m.doc.activeElement).not.toBe(m.bar);
    expect(marks(m).map((el) => el.textContent)).toEqual(['D2:D3']);
    expect(lines(m)).toHaveLength(1);
    expect(color(lines(m)[0]!)).toBe(color(marks(m)[0]!));
    expect(strong(m)).toEqual([]);
    expect(state(m)).toEqual(['F4', false, null, false, null, 0, '=SUM(D2:D3)']);
    expect(m.doc.querySelector('.xlsx-formula-menu')).toBeNull();
  });

  test('gives each reference its own color, and a repeated range one outline', async () => {
    const m = await selected('SUM(D2:D3)+B1*D2:D3');
    expect(marks(m).map((el) => el.textContent)).toEqual(['D2:D3', 'B1', 'D2:D3']);
    expect(new Set(lines(m).map(color))).toEqual(new Set(marks(m).map(color)));
    expect(outlines(m)).toBe(2);
  });

  test('the outlines are under the selection, so the dashes of a copy stay complete', async () => {
    const m = await selected();
    expect(m.editor.copy().ok).toBe(true);
    flushEditor(m.editor);
    const layer = m.host.querySelector('.xlsx-formula-outlines--stored')!;
    const overlay = m.host.querySelector('.xlsx-overlay')!;
    expect(overlay.querySelectorAll('.xlsx-pending-edge').length).toBeGreaterThan(0);
    expect(layer.nextElementSibling).toBe(overlay);
    expect(layer.getAttribute('aria-hidden')).toBe('true');
  });

  test('a cell with no formula, a text that looks like one, and a constant formula show none', async () => {
    const m = await selected();
    for (const at of [
      { row: 4, col: 5 },
      { row: 3, col: 3 },
      { row: 9, col: 9 },
    ]) {
      m.editor.select(at);
      expect(counts(m)).toEqual([0, 0]);
      m.editor.select(F4);
      flushEditor(m.editor);
      expect(counts(m)).toEqual([1, 1]);
    }
    expect(m.host.querySelectorAll('.xlsx-formula-outlines')).toHaveLength(1);
    const constant = await selected('SUM(1,2)');
    expect(counts(constant)).toEqual([0, 0]);
  });

  test('a larger selection shows none, and a merged cell counts as one cell', async () => {
    const m = await selected('SUM(D2:D3)', { merges: ['F4:G4'] });
    expect([m.editor.snapshot().selectionRef, ...counts(m)]).toEqual(['F4:G4', 1, 1]);
    m.editor.select(F4, { row: 5, col: 6 });
    expect(counts(m)).toEqual([0, 0]);
    m.editor.selectReference('F4,B1');
    expect(counts(m)).toEqual([0, 0]);
  });

  test('two cells with the same formula text keep the marks', async () => {
    const m = await selected();
    m.editor.enterValue('=SUM(D2:D3)', { row: 6, col: 0 });
    m.editor.select({ row: 6, col: 0 });
    flushEditor(m.editor);
    expect(counts(m)).toEqual([1, 1]);
    m.editor.undo();
    m.editor.select({ row: 6, col: 0 });
    flushEditor(m.editor);
    expect(counts(m)).toEqual([0, 0]);
  });
});

describe('a pointer over a reference in the bar', () => {
  test('emphasizes its outline, and changes no selection and no text', async () => {
    const m = await selected('SUM(D2:D3)+B1');
    const before = state(m);
    const focus = m.doc.activeElement;
    await point(m, 1);
    expect(strong(m)).toEqual([color(marks(m)[1]!)]);
    await point(m, 0);
    expect(strong(m)).toEqual([color(marks(m)[0]!)]);
    // A paint, such as after a scroll, keeps it.
    m.scroller.dispatchEvent(new (win(m.bar).Event)('scroll'));
    flushEditor(m.editor);
    expect(strong(m)).toHaveLength(1);
    await point(m, -1);
    expect(strong(m)).toEqual([]);
    expect(state(m)).toEqual(before);
    expect(m.doc.activeElement).toBe(focus);
  });

  test('ends with the pointer, a touch, a pressed button, and another cell', async () => {
    const m = await selected();
    for (const end of [
      () => m.bar.dispatchEvent(new (win(m.bar).PointerEvent)('pointerleave')),
      () => point(m, 0, { pointerType: 'touch' }),
      () => point(m, 0, { buttons: 1 }),
    ]) {
      await point(m, 0);
      expect(strong(m)).toHaveLength(1);
      await end();
      expect(strong(m)).toEqual([]);
    }
    await point(m, 0);
    m.editor.select({ row: 0, col: 0 });
    m.editor.select(F4);
    flushEditor(m.editor);
    expect([...counts(m), strong(m).length]).toEqual([1, 1, 0]);
  });
});

describe('an edit and the gestures of the grid go first', () => {
  test('a formula field with the keyboard shows its own marks, and the stored ones go', async () => {
    const m = await selected();
    m.bar.focus();
    expect([
      ...counts(m),
      m.host.querySelectorAll('.xlsx-formula-outlines--stored').length,
    ]).toEqual([1, 1, 0]);
    m.bar.blur();
    expect([
      ...counts(m),
      m.host.querySelectorAll('.xlsx-formula-outlines--stored').length,
    ]).toEqual([1, 1, 1]);
  });

  test('an edit takes the marks, and cancel or commit gives them back', async () => {
    const m = await selected();
    m.editor.beginEdit('', 'enter');
    flushEditor(m.editor);
    expect(counts(m)).toEqual([0, 0]);
    type(m.input, '=B1');
    flushEditor(m.editor);
    expect([
      ...counts(m),
      m.host.querySelectorAll('.xlsx-formula-outlines--stored').length,
    ]).toEqual([2, 1, 0]);
    key(m.input, 'Escape');
    flushEditor(m.editor);
    expect(marks(m).map((el) => el.textContent)).toEqual(['D2:D3']);
    expect([m.editor.snapshot().editing, outlines(m)]).toEqual([false, 1]);
    m.editor.enterValue('=SUM(B1:B3)', F4);
    m.editor.select(F4);
    flushEditor(m.editor);
    expect(marks(m).map((el) => el.textContent)).toEqual(['B1:B3']);
  });

  test('a press selects a cell, a drag selects a range, and no dashed outline shows', async () => {
    const m = await selected();
    hover(m, 'B2');
    expect(hovers(m)).toBe(0);
    press(m, 'B2');
    expect(counts(m)).toEqual([0, 0]);
    drag(m, 'C3');
    release(m, 'C3');
    const s = m.editor.snapshot();
    expect([s.selectionRef, s.editing, s.revision]).toEqual(['B2:C3', false, 0]);
  });
});

describe('the boundaries', () => {
  test('only references to the shown sheet have marks, and another sheet has none', async () => {
    const m = await selected("Other!A4+Costs!D2+SUM('[1]Costs'!B1)");
    expect(marks(m).map((el) => el.textContent)).toEqual(['Costs!D2']);
    expect(outlines(m)).toBe(1);
    m.editor.setActiveSheet(1);
    expect(counts(m)).toEqual([0, 0]);
    flushEditor(m.editor);
    expect(counts(m)).toEqual([0, 0]);
    m.editor.setActiveSheet(0);
    flushEditor(m.editor);
    expect(counts(m)).toEqual([1, 1]);
    const other = await selected('Other!A4');
    expect(counts(other)).toEqual([0, 0]);
  });

  test('view mode shows them in a read-only bar', async () => {
    const m = await selected();
    m.editor.setMode('view');
    m.bar.readOnly = true;
    flushEditor(m.editor);
    expect(counts(m)).toEqual([1, 1]);
    await point(m, 0);
    expect(strong(m)).toHaveLength(1);
    expect(revision(m)).toBe(0);
  });

  test('a protected sheet shows them, but not for a cell that hides its content', async () => {
    const m = await mount();
    const xf = (inner: string) =>
      `<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1">${inner}</xf>`;
    const book = (protects: boolean, s: number) =>
      buildXlsx({
        sheets: [
          {
            ...amounts('SUM(D2:D3)'),
            rows: row(4, [c('F4', 30, { f: 'SUM(D2:D3)', s })]),
            ...(protects ? { beforeMerges: '<sheetProtection sheet="1"/>' } : {}),
          },
        ],
        styles: { cellXfs: [xf('<protection hidden="1"/>')] },
      });
    // `@hidden` has an effect only with protection (18.8.33).
    for (const [protects, s, shown] of [
      [true, 0, 1],
      [true, 1, 0],
      [false, 1, 1],
    ] as const) {
      await m.editor.load(book(protects, s));
      m.editor.select(F4);
      flushEditor(m.editor);
      expect(m.editor.snapshot().protection !== null).toBe(protects);
      expect(counts(m)).toEqual([shown, shown]);
    }
  });

  test('a hidden range has no outline, and keeps its mark in the bar', async () => {
    const m = await selected('SUM(D2:D3)', {
      cols: '<cols><col min="4" max="4" width="9" hidden="1"/></cols>',
    });
    expect(counts(m)).toEqual([1, 0]);
  });

  test('frozen panes: each pane shows its part of a range', async () => {
    const m = await selected('SUM(B1:D3)', {
      viewChildren:
        '<pane xSplit="2" ySplit="1" topLeftCell="C2" activePane="bottomRight" state="frozen"/>',
    });
    expect(counts(m)).toEqual([1, 4]);
  });

  test('a connected workbook shows them and sends nothing for them', async () => {
    const m = await mount({ sheets: [amounts('SUM(D2:D3)'), OTHER] });
    const sent: { kind: string }[] = [];
    const r = connectEditor(m.editor, {
      transport: { send: (message) => sent.push(message as { kind: string }) },
      scheduler: new ManualScheduler(),
    });
    if (!r.ok) throw new Error(r.code);
    r.connection.receive(opened(1));
    r.connection.receive({
      kind: 'calculation',
      generation: GEN,
      revision: 1,
      runId: 1,
      state: 'current',
    });
    m.editor.select(F4);
    flushEditor(m.editor);
    const before = sent.length;
    expect(counts(m)).toEqual([1, 1]);
    await point(m, 0);
    expect([strong(m).length, sent.length]).toEqual([1, before]);
  });

  test('a long formula marks 64 references, and a text past the formula limit marks none', async () => {
    const many = await selected(Array.from({ length: 90 }, (_, i) => `B${i + 1}`).join('+'));
    expect(marks(many)).toHaveLength(64);
    expect(outlines(many)).toBeLessThanOrEqual(64);
    const long = await selected(`B1+${'1+'.repeat(4200)}1`);
    expect(counts(long)).toEqual([0, 0]);
  });
});

describe('the field and the surface', () => {
  test('a bar that renders the text later gets its marks at the next paint', async () => {
    const m = await selected();
    // A framework that renders after the notice: the field holds the old text until then.
    m.editor.subscribe(() => {
      m.bar.value = 'old text';
    });
    m.editor.select({ row: 0, col: 0 });
    m.editor.select(F4);
    expect(counts(m)).toEqual([0, 1]);
    m.bar.value = '=SUM(D2:D3)';
    flushEditor(m.editor);
    expect(counts(m)).toEqual([1, 1]);
  });

  test('without a bar the grid still shows the outlines, and nothing stays after the surface', async () => {
    const m = await selected();
    m.bar.remove();
    m.editor.select({ row: 0, col: 0 });
    m.editor.select(F4);
    flushEditor(m.editor);
    expect(counts(m)).toEqual([0, 1]);
    m.editor.detach();
    expect(m.doc.querySelectorAll('.xlsx-formula-outlines, .xlsx-formula-ink')).toHaveLength(0);
  });

  test('a change of the selection adds no listener that stays', async () => {
    const m = await selected();
    let live = 0;
    const [add, remove] = [m.bar.addEventListener, m.bar.removeEventListener];
    m.bar.addEventListener = function (this: HTMLElement, ...args: Parameters<typeof add>) {
      live += 1;
      return add.apply(this, args);
    } as typeof add;
    m.bar.removeEventListener = function (this: HTMLElement, ...args: Parameters<typeof remove>) {
      live -= 1;
      return remove.apply(this, args);
    } as typeof remove;
    m.editor.select({ row: 0, col: 0 });
    const none = live;
    for (let i = 0; i < 5; i += 1) {
      m.editor.select(F4);
      flushEditor(m.editor);
      expect(live).toBeGreaterThan(none);
      m.editor.select({ row: 0, col: 0 });
      expect(live).toBe(none);
    }
  });
});
