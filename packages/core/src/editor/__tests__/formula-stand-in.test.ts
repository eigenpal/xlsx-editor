// An edit that starts in the grid keeps the keyboard in the cell editor. While its formula shows
// another sheet, that editor is not seen, and the formula bar stands in for it
// (`formula-stand-in.ts`): it shows the text, the caret, the colors of the references, the function
// list and the argument help. Each reference there names its sheet (`work-sheet-prefix`, ECMA-376
// Part 1, 18.17.2.3). The keys, the undo list and the composition stay in the cell editor.
//
// The standard does not say where an editor shows such a formula: these tests hold the rules.

import { afterEach, describe, expect, test } from 'bun:test';
import { c, row } from '../../../../../scripts/fixtures/builder.ts';
import { formulaSlice } from '../chrome-status.ts';
import { bindFormulaField } from '../index.ts';
import { flushEditor } from './flush-editor.ts';
import {
  caret,
  chosen,
  click,
  content,
  destroyEditors,
  drag,
  draft,
  key,
  mount,
  open,
  options,
  press,
  release,
  revision,
  SHEET,
  type,
  win,
  type Mounted,
} from './formula-draft-mount.ts';

afterEach(destroyEditors);

const cells = Array.from({ length: 9 }, (_, i) => row(i + 1, [c(`B${i + 1}`, i + 1)])).join('');
const sheets = [SHEET, { name: "Bob's costs", headings: true, rows: cells }];

/** What a sheet tab of the adapters runs on a press: the sheet, then the keyboard. */
function pressTab(m: Mounted, sheet: number): void {
  expect(m.editor.setActiveSheet(sheet)).toBe(true);
  m.editor.focus();
  flushEditor(m.editor);
}
function typeText(m: Mounted, text: string): void {
  type(m.input, text);
  flushEditor(m.editor);
}
function pressKey(m: Mounted, k: string, init: KeyboardEventInit = {}): KeyboardEvent {
  const e = key(m.input, k, init);
  flushEditor(m.editor);
  return e;
}

const shownSheet = (m: Mounted) => m.editor.snapshot().activeSheet;
const menu = (m: Mounted) => m.doc.querySelector<HTMLElement>('.xlsx-formula-menu');
/** The layer of the marks, when it is on the formula bar. */
const layer = (m: Mounted) =>
  m.bar.nextElementSibling?.classList.contains('xlsx-formula-ink')
    ? (m.bar.nextElementSibling as HTMLElement)
    : null;
/** The text of the bar with `|` at the caret, or with the selected text in brackets, or null. */
function shownCaret(m: Mounted): string | null {
  const over = layer(m)?.querySelector('.xlsx-formula-ink-over');
  const [before, at, after] = over?.childNodes ?? [];
  if (!before || !at || !after) return null;
  const mark = at.textContent === '' ? '|' : `[${at.textContent}]`;
  return `${before.textContent}${mark}${after.textContent!.slice(0, -1)}`;
}
const marks = (m: Mounted) =>
  [...(layer(m)?.querySelectorAll('.xlsx-formula-ink-mark') ?? [])].map((el) => el.textContent);
const description = (m: Mounted) =>
  (m.input.getAttribute('aria-describedby') ?? '')
    .split(' ')
    .map((id) => m.doc.getElementById(id)?.textContent ?? '')
    .join(' ');
const standsIn = (m: Mounted) => m.bar.hasAttribute('data-stands-in');

/** `=SUM(` in D1 from the grid, then a pick of B2 on the other sheet. */
async function picked(text = '=SUM(') {
  const m = await open('cell', text, { sheets });
  pressTab(m, 1);
  click(m, 'B2');
  flushEditor(m.editor);
  return m;
}

describe('the function list of a grid edit that shows another sheet', () => {
  test('Tab and the arrow keys take a nested function, and more picks follow', async () => {
    const m = await open('cell', '=su', { sheets });
    pressKey(m, 'Tab');
    expect(draft(m)).toBe('=SUM(');
    pressTab(m, 1);
    click(m, 'B2');
    typeText(m, ',rou');
    expect(draft(m)).toBe("=SUM('Bob''s costs'!B2,rou");
    expect(menu(m)?.hasAttribute('data-away')).toBe(false);
    expect(options(m).length).toBeGreaterThan(1);
    // The field with the keyboard owns the list, not the bar that it stands at.
    const list = m.doc.querySelector('[role="listbox"]')!;
    expect(m.input.getAttribute('aria-controls')).toBe(list.id);
    expect(m.input.getAttribute('aria-activedescendant')).toBe(options(m)[0]!.id);
    expect(m.bar.hasAttribute('aria-controls')).toBe(false);
    const first = chosen(m);
    expect(pressKey(m, 'ArrowDown').defaultPrevented).toBe(true);
    expect(chosen(m)).not.toBe(first);
    expect(m.input.getAttribute('aria-activedescendant')).toBe(options(m)[1]!.id);
    pressKey(m, 'ArrowUp');
    pressKey(m, 'Tab');
    expect([draft(m), shownSheet(m), revision(m)]).toEqual(["=SUM('Bob''s costs'!B2,ROUND(", 1, 0]);
    expect(m.editor.snapshot().refusal).toBeNull();
    expect(m.doc.activeElement).toBe(m.input);
    expect(m.bar.value).toBe(draft(m)!);
    // The argument help takes the place of the list.
    expect(menu(m)?.querySelector('.xlsx-formula-menu-argument')?.textContent).toBe('number');
    expect(m.input.hasAttribute('aria-controls')).toBe(false);
    click(m, 'B3');
    typeText(m, ',2)');
    typeText(m, ')');
    pressKey(m, 'Enter');
    expect([shownSheet(m), revision(m)]).toEqual([0, 1]);
    expect(content(m, 'D1')).toBe("=SUM('Bob''s costs'!B2,ROUND('Bob''s costs'!B3,2))");
  });

  test('a press on a row takes it, and one Undo removes the name alone', async () => {
    const m = await picked();
    typeText(m, ',rou');
    options(m)[0]!.dispatchEvent(new (win(m.input).MouseEvent)('click', { bubbles: true }));
    flushEditor(m.editor);
    expect(draft(m)).toBe("=SUM('Bob''s costs'!B2,ROUND(");
    pressKey(m, 'z', { ctrlKey: true });
    expect([draft(m), m.bar.value, shownSheet(m)]).toEqual([
      "=SUM('Bob''s costs'!B2,rou",
      "=SUM('Bob''s costs'!B2,rou",
      1,
    ]);
    pressKey(m, 'y', { ctrlKey: true });
    expect(draft(m)).toBe("=SUM('Bob''s costs'!B2,ROUND(");
  });

  test('Escape closes the list first, and then cancels the edit', async () => {
    const m = await picked();
    typeText(m, ',rou');
    pressKey(m, 'Escape');
    expect([options(m).length, shownSheet(m), draft(m)]).toEqual([
      0,
      1,
      "=SUM('Bob''s costs'!B2,rou",
    ]);
    pressKey(m, 'Escape');
    expect([shownSheet(m), m.editor.snapshot().editing, revision(m)]).toEqual([0, false, 0]);
    expect([standsIn(m), layer(m), menu(m), m.bar.value]).toEqual([false, null, null, '']);
  });

  test('no key takes a row when the formula bar goes, because nothing shows the list', async () => {
    const m = await picked();
    typeText(m, ',rou');
    bindFormulaField(m.editor, m.bar, null);
    flushEditor(m.editor);
    expect([standsIn(m), menu(m)?.hasAttribute('data-away') ?? true]).toEqual([false, true]);
    pressKey(m, 'Tab');
    expect(draft(m)).toBe("=SUM('Bob''s costs'!B2,rou");
  });
});

describe('the caret and the colors in the formula bar', () => {
  for (const where of ['cell', 'bar'] as const) {
    test('both fields mark the references typed in the ' + where, async () => {
      const m = await open(where, '=B1+B2*B1', { sheets });
      const entries = (field: HTMLTextAreaElement) =>
        [...(field.nextElementSibling?.querySelectorAll('.xlsx-formula-ink-mark') ?? [])].map(
          (el) => [el.textContent, el.className]
        );
      expect(marks(m)).toEqual(['B1', 'B2', 'B1']);
      expect(entries(m.input)).toEqual(entries(m.bar));
      expect(shownCaret(m)).toBeNull();
      expect(m.doc.activeElement).toBe(where === 'cell' ? m.input : m.bar);
      expect(revision(m)).toBe(0);
      m.editor.cancelEdit();
      flushEditor(m.editor);
      expect(m.doc.querySelector('.xlsx-formula-ink')).toBeNull();
      expect(revision(m)).toBe(0);
    });
  }

  test('each copy follows only its own scroll', async () => {
    const m = await open('cell', '=B1+B2', { sheets });
    const positions = () =>
      [m.input, m.bar].map(
        (el) =>
          el.nextElementSibling?.querySelector<HTMLElement>('.xlsx-formula-ink-text')?.style
            .transform
      );
    const scroll = (el: HTMLTextAreaElement, left: number) => {
      el.scrollLeft = left;
      el.dispatchEvent(new (win(el).Event)('scroll'));
    };
    scroll(m.input, 8);
    expect(positions()).toEqual(['translate(-8px, 0px)', 'translate(0px, 0px)']);
    scroll(m.bar, 13);
    expect(positions()).toEqual(['translate(-8px, 0px)', 'translate(-13px, 0px)']);
    m.editor.cancelEdit();
    flushEditor(m.editor);
    scroll(m.input, 12);
    scroll(m.bar, 7);
    expect(positions()).toEqual([undefined, undefined]);
  });

  test('an unmounted bar loses only its own marks', async () => {
    const m = await open('cell', '=B1+B2', { sheets });
    expect(marks(m)).toEqual(['B1', 'B2']);
    bindFormulaField(m.editor, m.bar, null);
    flushEditor(m.editor);
    expect(layer(m)).toBeNull();
    expect(m.host.querySelectorAll('.xlsx-formula-ink-mark')).toHaveLength(2);
    bindFormulaField(m.editor, null, m.bar);
    flushEditor(m.editor);
    expect(marks(m)).toEqual(['B1', 'B2']);
    expect(m.doc.activeElement).toBe(m.input);
  });

  test('follow the typing, the picks, and the caret of the cell editor', async () => {
    const m = await open('cell', '=SUM(C2,', { sheets });
    expect([standsIn(m), marks(m), shownCaret(m)]).toEqual([false, ['C2'], null]);
    pressTab(m, 1);
    expect([standsIn(m), shownCaret(m)]).toEqual([true, '=SUM(C2,|']);
    press(m, 'B1');
    drag(m, 'B4');
    flushEditor(m.editor);
    expect(shownCaret(m)).toBe("=SUM(C2,'Bob''s costs'!B1:B4|");
    release(m, 'B4');
    flushEditor(m.editor);
    // As in the grid, only a reference to the shown sheet has a color.
    expect(marks(m)).toEqual(["'Bob''s costs'!B1:B4"]);
    // The text and the outline of the same cells have one color.
    const color = (el: Element | null | undefined) =>
      /xlsx-formula-color-\d/.exec(el?.className ?? '')?.[0];
    const outline = m.host.querySelector('.xlsx-formula-outline:not(.xlsx-formula-outline--hover)');
    expect(color(outline)).toBeDefined();
    expect(color(layer(m)!.querySelector('.xlsx-formula-ink-mark'))).toBe(color(outline));
    m.input.setSelectionRange(5, 7);
    key(m.input, 'Shift');
    m.input.dispatchEvent(new (win(m.input).Event)('select'));
    expect(shownCaret(m)).toBe("=SUM([C2],'Bob''s costs'!B1:B4");
    expect(m.doc.activeElement).toBe(m.input);
  });

  test('a caret move and a key keep the layer, and mark only what changed', async () => {
    const m = await picked();
    const was = layer(m);
    const mark = was!.querySelector('.xlsx-formula-ink-mark');
    m.input.setSelectionRange(3, 3);
    m.input.dispatchEvent(new (win(m.input).Event)('select'));
    expect(shownCaret(m)).toBe("=SU|M('Bob''s costs'!B2");
    m.input.setSelectionRange(m.input.value.length, m.input.value.length);
    typeText(m, ',7');
    expect(shownCaret(m)).toBe("=SUM('Bob''s costs'!B2,7|");
    expect(layer(m)).toBe(was);
    expect(layer(m)!.querySelector('.xlsx-formula-ink-mark')).toBe(mark);
    expect(layer(m)!.querySelectorAll('.xlsx-formula-ink-over').length).toBe(1);
  });

  test('text that is no formula any more keeps its caret, and has no list', async () => {
    const m = await picked();
    m.input.setSelectionRange(0, m.input.value.length);
    typeText(m, '5');
    expect([shownCaret(m), marks(m), menu(m)]).toEqual(['5|', [], null]);
  });

  test('composed text shows with its caret, and no key commits it', async () => {
    const m = await picked();
    const compose = (kind: string) =>
      m.input.dispatchEvent(new (win(m.input).Event)(kind, { bubbles: true }));
    typeText(m, ',');
    compose('compositionstart');
    typeText(m, 'か');
    expect([shownCaret(m), marks(m)]).toEqual(["=SUM('Bob''s costs'!B2,か|", []]);
    pressKey(m, 'Enter', { isComposing: true });
    expect([shownSheet(m), revision(m)]).toEqual([1, 0]);
    compose('compositionend');
    flushEditor(m.editor);
    expect(marks(m)).toEqual(["'Bob''s costs'!B2"]);
  });

  test('a press in the bar takes the keyboard, and the bar then has its own caret', async () => {
    const m = await picked();
    typeText(m, ',rou');
    m.bar.focus();
    m.bar.setSelectionRange(m.bar.value.length, m.bar.value.length);
    m.bar.dispatchEvent(new (win(m.bar).Event)('select'));
    expect([standsIn(m), shownCaret(m)]).toEqual([false, null]);
    expect(marks(m)).toEqual(["'Bob''s costs'!B2"]);
    expect(m.input.hasAttribute('aria-controls')).toBe(false);
    key(m.bar, 'Tab');
    flushEditor(m.editor);
    expect([draft(m), shownSheet(m)]).toEqual(["=SUM('Bob''s costs'!B2,ROUND(", 1]);
  });

  test('the first sheet gives the marks and the list back to the cell editor', async () => {
    const m = await picked();
    typeText(m, ',rou');
    pressTab(m, 0);
    expect([standsIn(m), layer(m), description(m)]).toEqual([false, null, '']);
    expect(m.input.hasAttribute('data-offscreen')).toBe(false);
    expect(m.host.querySelectorAll('.xlsx-formula-ink-over').length).toBe(0);
    // The popup follows the place of the field through an observer.
    await Bun.sleep(5);
    expect(menu(m)?.hasAttribute('data-away')).toBe(false);
    pressKey(m, 'Tab');
    expect(draft(m)).toBe("=SUM('Bob''s costs'!B2,ROUND(");
  });
});

describe('the edited cell', () => {
  test('its sheet and its reference show until the edit is on the shown sheet', async () => {
    for (const end of ['tab', 'commit', 'cancel'] as const) {
      const m = await open('cell', '=SUM(C1,C2)', { sheets });
      const shown = () => {
        const { ref, editedSheet } = formulaSlice(m.editor.snapshot());
        return [ref, editedSheet];
      };
      m.input.setSelectionRange(5, 7);
      expect([shown(), m.editor.snapshot().editRef]).toEqual([['D1', null], 'D1']);
      pressTab(m, 0);
      click(m, 'C3');
      pressTab(m, 1);
      expect(shown()).toEqual(['D1', 'Costs']);
      expect(m.editor.snapshot().selectionRef).not.toBe('D1');
      expect(description(m)).toStartWith('Editing D1 on Costs');
      if (end === 'tab') pressTab(m, 0);
      else pressKey(m, end === 'commit' ? 'Enter' : 'Escape');
      expect(shown()[1]).toBeNull();
      expect(m.editor.snapshot().editRef).toBe(end === 'tab' ? 'D1' : null);
      expect(description(m)).not.toContain('Editing');
    }
  });

  test('a refused press keeps the words of the edited cell with its reason', async () => {
    const m = await picked();
    typeText(m, ')');
    click(m, 'A1');
    flushEditor(m.editor);
    expect(m.editor.snapshot().refusal?.code).toBe('edit-pending');
    expect(m.input.getAttribute('aria-invalid')).toBe('true');
    expect(description(m)).toContain('Editing D1 on Costs');
    expect(description(m).length).toBeGreaterThan('Editing D1 on Costs'.length);
  });

  test('frozen rows cover the cell, so the bar keeps its caret and the function list', async () => {
    const viewChildren =
      '<pane ySplit="2" topLeftCell="A3" activePane="bottomLeft" state="frozen"/>';
    const m = await mount({ sheets: [{ ...SHEET, viewChildren }] });
    m.editor.select({ row: 4, col: 3 });
    flushEditor(m.editor);
    const before = revision(m);
    const resize = (height: number) => {
      Object.defineProperty(m.scroller, 'clientHeight', { value: height, configurable: true });
      flushEditor(m.editor);
    };
    resize(32);
    m.editor.beginEdit('', 'enter');
    typeText(m, '=su');
    expect(m.input.hasAttribute('data-offscreen')).toBe(true);
    expect(m.doc.activeElement).toBe(m.input);
    expect(standsIn(m)).toBe(true);
    expect(shownCaret(m)).toBe('=su|');
    expect(menu(m)?.hasAttribute('data-away')).toBe(false);
    expect(chosen(m)).toBe('SUM');
    pressKey(m, 'ArrowDown');
    expect(chosen(m)).toBe('SUMIF');
    pressKey(m, 'Tab');
    expect(draft(m)).toBe('=SUMIF(');
    expect(revision(m)).toBe(before);
    resize(400);
    expect(standsIn(m)).toBe(false);
    expect(m.input.hasAttribute('data-offscreen')).toBe(false);
    expect(caret(m.input)).toEqual([7, 7]);
    resize(32);
    expect(shownCaret(m)).toBe('=SUMIF(|');
    expect(menu(m)?.hasAttribute('data-hint')).toBe(true);
    pressKey(m, 'Escape');
    expect([standsIn(m), shownCaret(m), menu(m), revision(m)]).toEqual([
      true,
      '=SUMIF(|',
      null,
      before,
    ]);
    pressKey(m, 'Escape');
    expect([standsIn(m), draft(m), revision(m)]).toEqual([false, null, before]);
  });

  test('frozen columns cover the edit only while they take all the width', async () => {
    const viewChildren = '<pane xSplit="2" topLeftCell="C1" activePane="topRight" state="frozen"/>';
    const m = await open('cell', '=su', { sheets: [{ ...SHEET, viewChildren }] });
    const before = revision(m);
    expect(standsIn(m)).toBe(false);
    // A resize that leaves no body must show the same open list at the bar.
    Object.defineProperty(m.scroller, 'clientWidth', { value: 95, configurable: true });
    flushEditor(m.editor);
    expect(standsIn(m)).toBe(true);
    expect(menu(m)?.hasAttribute('data-away')).toBe(false);
    expect(m.input.getAttribute('aria-activedescendant')).toBe(options(m)[0]!.id);
    pressKey(m, 'Tab');
    expect(draft(m)).toBe('=SUM(');
    pressKey(m, 'z', { ctrlKey: true });
    expect(draft(m)).toBe('=su');
    Object.defineProperty(m.scroller, 'clientWidth', { value: 900, configurable: true });
    flushEditor(m.editor);
    expect(standsIn(m)).toBe(false);
    expect(m.doc.activeElement).toBe(m.input);
    expect([draft(m), revision(m)]).toEqual(['=su', before]);
  });

  // A scroll cannot reveal a cell past the frozen pane (x:pane, CT_Pane, ECMA-376
  // Part 1, 18.3.1.66). The bar shows the draft. An arrow picks a reference (18.17.2.3).
  for (const [axis, viewChildren, size, keyName, first, more] of [
    [
      'rows',
      '<pane ySplit="2" topLeftCell="A3" activePane="bottomLeft" state="frozen"/>',
      'clientHeight',
      'ArrowUp',
      'D4',
      'D3:D4',
    ],
    [
      'columns',
      '<pane xSplit="2" topLeftCell="C1" activePane="topRight" state="frozen"/>',
      'clientWidth',
      'ArrowLeft',
      'C5',
      'B5:C5',
    ],
  ] as const) {
    test('pick and extend a range while frozen ' + axis + ' hide the cell', async () => {
      const m = await mount({ sheets: [{ ...SHEET, viewChildren }] });
      m.editor.select({ row: 4, col: 3 });
      flushEditor(m.editor);
      const before = revision(m);
      m.editor.beginEdit('', 'enter');
      typeText(m, '=SUM(');
      const resize = (value: number) => {
        Object.defineProperty(m.scroller, size, { value, configurable: true });
        flushEditor(m.editor);
      };
      resize(32);
      expect(standsIn(m)).toBe(true);
      pressKey(m, keyName);
      expect(draft(m)).toBe('=SUM(' + first);
      expect(shownCaret(m)).toBe('=SUM(' + first + '|');
      pressKey(m, keyName, { shiftKey: true });
      expect(shownCaret(m)).toBe('=SUM(' + more + '|');
      expect(revision(m)).toBe(before);
      resize(900);
      expect(standsIn(m)).toBe(false);
      expect(m.doc.activeElement).toBe(m.input);
      expect(draft(m)).toBe('=SUM(' + more);
      pressKey(m, 'z', { ctrlKey: true });
      expect([draft(m), revision(m)]).toEqual(['=SUM(', before]);
    });
  }

  test('a scroll that hides the edited cell is no other sheet: the bar does not stand in', async () => {
    const m = await open('cell', '=su', {
      sheets: [{ ...SHEET, rows: SHEET.rows + row(300, [c('A300', 1)]) }, sheets[1]!],
    });
    m.scroller.scrollTop = 3000;
    m.scroller.dispatchEvent(new (win(m.stage).Event)('scroll'));
    flushEditor(m.editor);
    expect(m.input.hasAttribute('data-offscreen')).toBe(true);
    expect([standsIn(m), layer(m), description(m)]).toEqual([false, null, '']);
    expect(formulaSlice(m.editor.snapshot()).editedSheet).toBeNull();
    // The next key brings the cell back and does no more.
    pressKey(m, 'Tab');
    expect([m.input.hasAttribute('data-offscreen'), draft(m)]).toEqual([false, '=su']);
    expect(caret(m.input)).toEqual([3, 3]);
    pressKey(m, 'Tab');
    expect(draft(m)).toBe('=SUM(');
  });
});
