// The popup of a formula field (`FormulaMenu`): it shows the function names or one signature as
// text, keeps the focus and the caret in the field, gives the field its attributes back, follows
// the field, and stops every listener when it closes.

import { afterEach, describe, expect, test } from 'bun:test';
import { Window } from 'happy-dom';
import { FORMULA_MENU_ARGS, FORMULA_MENU_ROWS, FormulaMenu } from '../formula-menu.ts';
import { formulaMenuPlacement, totalWidth } from '../formula-menu-placement.ts';

const menus: FormulaMenu[] = [];
const windows: Window[] = [];
afterEach(async () => {
  for (const menu of menus.splice(0)) menu.clear();
  for (const win of windows.splice(0)) await win.happyDOM.close();
});

const CHOICES = [
  { name: 'SUM', signature: 'SUM(number1, [number2], …)' },
  { name: 'SUMIF', signature: 'SUMIF(range, criteria, [sum_range])' },
  { name: 'SUMIFS', signature: '(sum_range, criteria_range1, criteria1, …)' },
];
const HINT = { name: 'IF', args: ['logical_test', '[value_if_true]'], active: 0 };
const none = () => {};

/** An editor with one formula field, in a window of its own. */
function page(options: { readonly shadow?: boolean; readonly dir?: string } = {}) {
  const win = new Window({ width: 800, height: 600 });
  windows.push(win);
  const doc = win.document as unknown as Document;
  const editor = doc.createElement('div');
  editor.className = 'xlsx-editor';
  const bar = doc.createElement('div');
  if (options.dir) bar.style.direction = options.dir;
  const input = doc.createElement('textarea');
  bar.append(input);
  editor.append(bar);
  let root: Document | ShadowRoot = doc;
  if (options.shadow) {
    const holder = doc.createElement('div');
    doc.body.append(holder);
    root = holder.attachShadow({ mode: 'open' });
    root.append(editor);
  } else doc.body.append(editor);
  const menu = new FormulaMenu();
  menus.push(menu);
  const $ = (selector: string) => root.querySelector<HTMLElement>(selector);
  const all = (selector: string) => [...root.querySelectorAll<HTMLElement>(selector)];
  const frame = () => new Promise<void>((done) => win.requestAnimationFrame(() => done()));
  const send = (target: EventTarget, type: string, init: object = {}): Event => {
    const kind = type.startsWith('pointer') ? win.PointerEvent : win.MouseEvent;
    const event = new kind(type, { bubbles: true, cancelable: true, composed: true, ...init });
    target.dispatchEvent(event as unknown as Event);
    return event as unknown as Event;
  };
  return { win, doc, root, editor, bar, input, menu, $, all, frame, send };
}

const box = (left: number, top: number, width: number, height: number) =>
  ({ left, top, width, height, right: left + width, bottom: top + height }) as DOMRect;

/** Give the field a box, and the popup a size at the origin that its place moves. */
function layOut(p: ReturnType<typeof page>, field: { at: DOMRect }, size: [number, number]) {
  p.input.getBoundingClientRect = () => field.at;
  const panel = p.$('.xlsx-formula-menu')!;
  Object.defineProperty(panel, 'offsetWidth', { value: size[0] });
  Object.defineProperty(panel, 'offsetHeight', { value: size[1] });
  panel.getBoundingClientRect = () =>
    box(parseFloat(panel.style.left) || 0, parseFloat(panel.style.top) || 0, ...size);
  return panel;
}

const attributes = (el: Element) =>
  Object.fromEntries([...el.attributes].map(({ name, value }) => [name, value]));

describe('the list of functions', () => {
  test('is a list box that the field controls, with the first choice active', () => {
    const { input, menu, $, all } = page();
    menu.show(input, CHOICES, HINT, 'Functions', none);
    const list = $('[role="listbox"]')!;
    const rows = all('[role="option"]');
    expect(list.getAttribute('aria-label')).toBe('Functions');
    expect(rows.map((row) => row.textContent)).toEqual([
      'SUM(number1, [number2], …)',
      'SUMIF(range, criteria, [sum_range])',
      'SUMIFS (sum_range, criteria_range1, criteria1, …)',
    ]);
    expect(rows.map((row) => row.getAttribute('aria-selected'))).toEqual([
      'true',
      'false',
      'false',
    ]);
    expect(input.getAttribute('aria-controls')).toBe(list.id);
    expect(input.getAttribute('aria-activedescendant')).toBe(rows[0]!.id);
    expect(menu.active()).toBe(0);
    // The list hides the signature, and the status tells no choice.
    expect($('.xlsx-formula-menu-signature')).toBeNull();
    expect($('[role="status"]')!.textContent).toBe('');
  });

  test('steps past each end, and does nothing without a list', () => {
    const { input, menu, all } = page();
    expect(menu.step(1)).toBe(false);
    expect(menu.active()).toBeNull();
    menu.show(input, CHOICES, null, 'Functions', none);
    expect(menu.step(-1)).toBe(true);
    expect(menu.active()).toBe(2);
    expect(input.getAttribute('aria-activedescendant')).toBe(all('[role="option"]')[2]!.id);
    menu.step(1);
    expect(menu.active()).toBe(0);
    menu.show(input, [], HINT, 'Arguments', none);
    expect(menu.step(1)).toBe(false);
    expect(menu.active()).toBeNull();
  });

  test('page keys keep one visible choice across wrapped rows and stop at the ends', () => {
    const { input, menu, all, $ } = page();
    expect(menu.step('PageDown')).toBe(false);
    const choices = Array.from({ length: 9 }, (_, i) => ({ name: 'F' + i, signature: '(a)' }));
    menu.show(input, choices, null, 'Functions', none);
    const list = $('[role="listbox"]')!;
    const rows = all('[role="option"]');
    const heights = [20, 40, 20, 20, 40, 40, 20, 20, 20];
    Object.defineProperty(list, 'clientHeight', { value: 80 });
    let top = 0;
    rows.forEach((row, i) => {
      Object.defineProperty(row, 'offsetTop', { value: top });
      Object.defineProperty(row, 'offsetHeight', { value: heights[i] });
      top += heights[i]!;
    });
    const down = () => (menu.step('PageDown'), menu.active());
    const up = () => (menu.step('PageUp'), menu.active());
    expect([up(), down(), down(), down()]).toEqual([0, 2, 4, 5]);
    expect([down(), down(), down()]).toEqual([7, 8, 8]);
    expect([up(), up(), up(), up(), up()]).toEqual([6, 5, 4, 2, 0]);
    expect(rows[2]!.getAttribute('aria-posinset')).toBe('3');
    expect(rows[2]!.getAttribute('aria-setsize')).toBe('9');
    expect(input.getAttribute('aria-activedescendant')).toBe(rows[0]!.id);
  });

  test('rows with advice stand under it, and none is active before a step', async () => {
    const { input, menu, $, all, frame } = page();
    const advice = 'Did you mean?';
    const guesses = [
      { name: 'RATE', signature: 'RATE(number)', advice },
      { name: 'RANK', signature: 'RANK(number)', advice },
    ];
    input.value = '=RANE';
    const show = (choices: Parameters<FormulaMenu['show']>[1] = guesses) =>
      menu.show(input, choices, null, 'Functions', none);
    show();
    const group = $('[role="listbox"] > [role="group"]')!;
    const title = $(`#${group.getAttribute('aria-labelledby')}`)!;
    expect(title.textContent).toBe(advice);
    expect(group.firstElementChild).toBe(title);
    expect(group.querySelectorAll('[role="option"]')).toHaveLength(2);
    const selected = () => all('[role="option"]').map((row) => row.getAttribute('aria-selected'));
    expect([menu.active(), selected()]).toEqual([-1, ['false', 'false']]);
    expect(input.hasAttribute('aria-activedescendant')).toBe(false);
    expect(input.getAttribute('aria-controls')).toBe($('[role="listbox"]')!.id);
    await frame();
    expect($('[role="status"]')!.textContent).toBe('Did you mean? RATE, RANK');

    menu.step(-1);
    expect(menu.active()).toBe(1);
    expect(input.getAttribute('aria-activedescendant')).toBe(all('[role="option"]')[1]!.id);
    // The same text keeps the move and says nothing again. New text ends the move.
    show();
    expect(menu.active()).toBe(1);
    expect($('[role="status"]')!.textContent).toBe('Did you mean? RATE, RANK');
    input.value = '=RAME';
    show();
    expect(menu.active()).toBe(-1);
    expect(input.hasAttribute('aria-activedescendant')).toBe(false);
    menu.step(1);
    expect(menu.active()).toBe(0);

    // After a row that completes the text, that row is active, and the status is silent.
    show([{ name: 'Rates', signature: 'Worksheet' }, ...guesses]);
    expect(menu.active()).toBe(0);
    expect($('[role="listbox"]')!.firstElementChild!.getAttribute('role')).toBe('option');
    expect($('[role="group"]')!.querySelectorAll('[role="option"]')).toHaveLength(2);
    await frame();
    expect($('[role="status"]')!.textContent).toBe('');
    show(CHOICES);
    expect($('[role="group"]')).toBeNull();
    expect(menu.active()).toBe(0);
  });

  test('keeps its elements and the active row for equal content, and resets for new names', () => {
    const { input, menu, all } = page();
    menu.show(input, CHOICES, null, 'Functions', none);
    menu.step(1);
    const rows = all('[role="option"]');
    menu.show(input, structuredClone(CHOICES), null, 'Functions', none);
    expect(all('[role="option"]').every((row, i) => row === rows[i])).toBe(true);
    expect(menu.active()).toBe(1);
    const other = CHOICES.map(({ name }) => ({ name, signature: `${name}(value)` }));
    menu.show(input, other, null, 'Functions', none);
    expect(all('[role="option"]')[1]!.textContent).toBe('SUMIF(value)');
    expect(all('[role="option"]')[1]!.getAttribute('aria-selected')).toBe('true');
    expect(menu.active()).toBe(1);
    menu.show(input, CHOICES.slice(1), null, 'Functions', none);
    expect(menu.active()).toBe(0);
  });

  test('makes the first row active when new text is its whole name', () => {
    const { input, menu, all } = page();
    const names = ['Levy', 'Levy_2025'].map((name) => ({ name, signature: 'Workbook name' }));
    const show = (text: string, caret = text.length) => {
      input.value = text;
      input.setSelectionRange(caret, caret);
      menu.show(input, names, null, 'Names', none);
      return menu.active();
    };
    show('=B2*Lev');
    menu.step(1);
    // An incomplete name keeps the row.
    expect([show('=B2*Le'), show('=B2*Lev')]).toEqual([1, 1]);
    expect(show('=B2*levy')).toBe(0);
    expect(all('[role="option"]')[0]!.getAttribute('aria-selected')).toBe('true');
    // A move after the whole name stays for the same text, also with the caret inside the name.
    menu.step(1);
    expect([show('=B2*levy'), show('=B2*levy', 6)]).toEqual([1, 1]);
    show('=B2*lvy');
    menu.step(1);
    expect(show('=B2*levy', 6)).toBe(0);
  });

  test('limits its rows, and writes names as text only', () => {
    const { input, menu, $, all } = page();
    const name = `<img src=x onerror=alert(1)>${'N'.repeat(5000)}`;
    const many = Array.from({ length: 500 }, (_, i) => ({ name: `${name}${i}`, signature: '<b>' }));
    menu.show(input, many, null, '<i>', none);
    expect(all('[role="option"]')).toHaveLength(FORMULA_MENU_ROWS);
    expect($('.xlsx-formula-menu-name')!.textContent).toBe(`${name}0`);
    expect(all('img, b, i')).toHaveLength(0);
    menu.step(-1);
    expect(menu.active()).toBe(FORMULA_MENU_ROWS - 1);
  });

  test('takes a press with the focus and the caret left in the field', () => {
    const { doc, editor, input, menu, all, send } = page();
    const chosen: number[] = [];
    const outside: string[] = [];
    for (const type of ['pointerdown', 'mousedown', 'click'])
      editor.addEventListener(type, () => outside.push(type));
    input.value = '=SU';
    input.focus();
    input.setSelectionRange(3, 3);
    menu.show(input, CHOICES, null, 'Functions', () => chosen.push(-1));
    menu.show(input, CHOICES, null, 'Functions', (index) => chosen.push(index));
    const name = all('.xlsx-formula-menu-name')[1]!;
    send(name, 'pointerdown', { pointerType: 'touch' });
    expect(send(name, 'mousedown').defaultPrevented).toBe(true);
    send(name, 'click', { button: 0 });
    // The last callback gets the press, and the chrome around the popup does not.
    expect(chosen).toEqual([1]);
    expect(outside).toEqual([]);
    expect(doc.activeElement).toBe(input);
    expect(input.selectionStart).toBe(3);
  });

  test('the pointer marks a row and leaves the active one, and a touch marks none', () => {
    const { input, menu, $, all, send } = page();
    menu.show(input, CHOICES, null, 'Functions', none);
    const marks = () => all('[role="option"]').map((row) => row.hasAttribute('data-hover'));
    const move = (i: number, pointerType = 'mouse') =>
      send(all('[role="option"]')[i]!, 'pointermove', { pointerType });
    const first = input.getAttribute('aria-activedescendant');
    move(2, 'touch');
    expect(marks()).toEqual([false, false, false]);
    move(2);
    expect(marks()).toEqual([false, false, true]);
    expect([menu.active(), input.getAttribute('aria-activedescendant')]).toEqual([0, first]);
    // The active row keeps its own look under the pointer, and gives the mark back after a step.
    menu.step(-1);
    expect([menu.active(), marks()]).toEqual([2, [false, false, false]]);
    menu.step(-1);
    expect([menu.active(), marks()]).toEqual([1, [false, false, true]]);
    move(0);
    expect([menu.active(), marks()]).toEqual([1, [true, false, false]]);
    send($('.xlsx-formula-menu')!, 'pointerleave', { pointerType: 'mouse' });
    expect([menu.active(), marks()]).toEqual([1, [false, false, false]]);
    // New rows start with no mark.
    move(0);
    menu.show(input, CHOICES.slice(1), null, 'Functions', none);
    expect(marks()).toEqual([false, false]);
  });
});

describe('the signature', () => {
  test('marks the active argument, describes the field, and tells the argument once', async () => {
    const { input, menu, $, frame } = page();
    menu.show(input, [], HINT, 'Arguments', none);
    const line = $('.xlsx-formula-menu-signature')!;
    const status = $('[role="status"]')!;
    expect(line.textContent).toBe('IF(logical_test, [value_if_true])');
    expect($('.xlsx-formula-menu-argument')!.textContent).toBe('logical_test');
    expect(input.getAttribute('aria-describedby')).toBe(line.id);
    expect(input.hasAttribute('aria-controls')).toBe(false);
    expect(status.getAttribute('aria-label')).toBe('Arguments');
    // The status shows empty first, so its text is a change that a screen reader speaks.
    expect(status.textContent).toBe('');
    await frame();
    expect(status.textContent).toBe('IF: logical_test');
    const strong = $('.xlsx-formula-menu-argument');
    menu.show(input, [], structuredClone(HINT), 'Arguments', none);
    expect($('.xlsx-formula-menu-argument')).toBe(strong);
    menu.show(input, [], { ...HINT, active: 1 }, 'Arguments', none);
    await frame();
    expect(status.textContent).toBe('IF: [value_if_true]');
    menu.show(input, CHOICES, null, 'Functions', none);
    expect(status.textContent).toBe('');
    expect(input.hasAttribute('aria-describedby')).toBe(false);
  });

  test('has no active argument past the last one or in a function with none', () => {
    const { input, menu, $ } = page();
    menu.show(input, [], { ...HINT, active: 7 }, 'Arguments', none);
    expect($('.xlsx-formula-menu-argument')).toBeNull();
    menu.show(input, [], { name: 'NOW', args: [], active: 0 }, 'Arguments', none);
    expect($('.xlsx-formula-menu-signature')!.textContent).toBe('NOW()');
  });

  test('shows a limited part of a long signature around the active argument', () => {
    const { input, menu, $ } = page();
    const args = Array.from({ length: 255 }, (_, i) => `n${i + 1}`);
    const show = (active: number) => {
      menu.show(input, [], { name: 'SUM', args, active }, 'Arguments', none);
      return $('.xlsx-formula-menu-signature')!.textContent!;
    };
    expect(show(0)).toStartWith('SUM(n1, n2');
    expect(show(0)).toEndWith(', n12, …)');
    expect(show(100)).toStartWith('SUM(…, ');
    expect(show(100).split(', ')).toHaveLength(FORMULA_MENU_ARGS + 2);
    expect($('.xlsx-formula-menu-argument')!.textContent).toBe('n101');
    expect(show(254)).toEndWith('n254, n255)');
  });
});

describe('the field', () => {
  test('only the argument hint lets a press reach a cell below it', () => {
    const { input, menu, $ } = page();
    menu.show(input, [], HINT, 'Arguments', none);
    expect($('.xlsx-formula-menu')!.hasAttribute('data-hint')).toBe(true);
    menu.show(input, CHOICES, null, 'Functions', none);
    expect($('.xlsx-formula-menu')!.hasAttribute('data-hint')).toBe(false);
  });

  test('gets its attributes back when the menu closes', () => {
    const { input, menu, $ } = page();
    input.setAttribute('aria-describedby', 'hint reason');
    input.setAttribute('aria-controls', 'grid');
    input.setAttribute('aria-autocomplete', 'none');
    const before = attributes(input);
    menu.show(input, CHOICES, null, 'Functions', none);
    menu.show(input, [], HINT, 'Arguments', none);
    expect(input.getAttribute('aria-controls')).toBe('grid');
    expect(input.getAttribute('aria-describedby')).toStartWith('hint reason ');
    menu.show(input, CHOICES, null, 'Functions', none);
    menu.clear();
    expect(attributes(input)).toEqual(before);
    expect($('.xlsx-formula-menu')).toBeNull();
    menu.clear();
  });

  test('keeps a value that its owner sets while the menu is open', () => {
    const { input, menu } = page();
    input.setAttribute('aria-describedby', 'hint');
    menu.show(input, [], HINT, 'Arguments', none);
    // A new refusal: the owner writes the complete attribute, and the next call adds the line.
    input.setAttribute('aria-describedby', 'reason hint');
    menu.show(input, [], HINT, 'Arguments', none);
    expect(input.getAttribute('aria-describedby')).toMatch(/^reason hint \S+$/);
    menu.clear();
    expect(input.getAttribute('aria-describedby')).toBe('reason hint');
    menu.show(input, CHOICES, null, 'Functions', none);
    input.setAttribute('aria-controls', 'other');
    menu.clear();
    expect(input.getAttribute('aria-controls')).toBe('other');
  });

  test('can change, and leaves nothing on the first one', () => {
    const { doc, bar, input, menu, all } = page();
    const cell = doc.createElement('textarea');
    bar.append(cell);
    const before = attributes(input);
    menu.show(input, CHOICES, null, 'Functions', none);
    menu.step(1);
    menu.show(cell, CHOICES, null, 'Functions', none);
    expect(attributes(input)).toEqual(before);
    expect(all('.xlsx-formula-menu')).toHaveLength(1);
    expect(cell.getAttribute('aria-activedescendant')).toBe(all('[role="option"]')[0]!.id);
    expect(menu.active()).toBe(0);
  });

  test('can stand in a shadow root, and its popup stays in the editor of that root', () => {
    const { input, menu, root, editor, all, send } = page({ shadow: true });
    const chosen: number[] = [];
    menu.show(input, CHOICES, null, 'Functions', (index) => chosen.push(index));
    const panel = root.querySelector('.xlsx-formula-menu')!;
    expect(panel.parentElement).toBe(editor);
    expect(root.querySelector(`#${input.getAttribute('aria-controls')}`)).not.toBeNull();
    send(all('[role="option"]')[2]!, 'click', { button: 0 });
    expect(chosen).toEqual([2]);
  });
});

describe('the place', () => {
  const area = box(0, 0, 800, 600);

  // An offer for SUM(E5:E14) must leave both ends available for a pointer drag.
  test('a suggestion in the bar moves beside the offered amount column', () => {
    const place = (left: number, rtl: boolean) =>
      formulaMenuPlacement({
        anchor: box(rtl ? 41 : 129, 111, 220, 24),
        area: box(0, 0, 390, 641),
        width: 295,
        height: 174,
        rtl,
        position: 'bar-hint',
        clear: box(left, 242, 64, 171),
      });
    const left = place(307, false);
    expect(left.left + 295).toBeLessThan(307);
    expect(left.top).toBe(139);
    const right = place(19, true);
    expect(right.left).toBeGreaterThan(83);
    expect(right.top).toBe(139);
  });

  test('where neither side fits, put help below the numbers if there is room', () => {
    const place = (height: number) =>
      formulaMenuPlacement({
        anchor: box(129, 111, 190, 24),
        area: box(0, 0, 360, height),
        width: 336,
        height: 146,
        rtl: false,
        position: 'bar-hint',
        clear: box(150, 242, 64, 171),
      });
    const at = place(641);
    expect(at.top).toBe(417);
    expect(at.maxHeight).toBe(216);
    const short = place(320);
    expect(short.top).toBe(139);
    expect(short.maxHeight).toBe(173);
    // With more room above the field, keep the original position above it.
    expect(place(227).top).toBe(8);
  });

  test('a short window leaves the column of the formula open for a drag', () => {
    const at = (left: number, rtl = false, width = 220) =>
      formulaMenuPlacement({
        anchor: box(left, 500, 80, 20),
        area,
        width,
        height: 200,
        rtl,
        position: 'cell',
      });
    expect(at(300)).toEqual({ left: 384, top: 392, maxHeight: 584 });
    expect(at(300, true).left).toBe(76);
    expect(at(680).left).toBe(456);
    expect(at(10, true).left).toBe(94);
    expect(at(300, false, 620)).toEqual({ left: 172, top: 296, maxHeight: 488 });
  });

  test('a total leaves the last numbers visible beside a narrow cell', () => {
    const area = { left: 0, right: 390, top: 0, bottom: 660 };
    const cell = { left: 308, right: 376, top: 638, bottom: 660 };
    const width = totalWidth(cell, area, 1);
    expect(width).toBe(296);
    expect(totalWidth(cell, area, 1.5)).toBe(197);
    const menu = (anchor: typeof cell, room: number) =>
      formulaMenuPlacement({
        anchor,
        area,
        width: room,
        height: 58,
        position: 'cell',
        rtl: false,
        clear: { ...anchor, top: 143 },
      });
    const at = menu(cell, width);
    expect(at.side).toBe('left');
    expect(at.left + width).toBeLessThan(cell.left);
    const middle = { ...cell, left: 156, right: 234 };
    expect(totalWidth(middle, area, 1)).toBe(Infinity);
    expect(menu(middle, 318).side).toBe('over');
  });

  test('the hint leaves the cells of an arrow key pick free, and keeps its side while it can', () => {
    const around = {
      anchor: { left: 760, top: 340, right: 820, bottom: 360 },
      area: { left: 0, top: 0, right: 900, bottom: 560 },
      width: 270,
      height: 34,
      rtl: false,
      position: 'cell',
    } as const;
    /** A picked cell `col` columns and `line` rows from the edited cell. */
    const cell = (col: number, line: number) => ({
      left: 760 + col * 60,
      top: 340 + line * 20,
      right: 820 + col * 60,
      bottom: 360 + line * 20,
    });
    const placed = (clear: ReturnType<typeof cell>, side?: 'left' | 'below' | 'above') =>
      formulaMenuPlacement({ ...around, clear, side });
    // With no pick, the hint is beside the cell, over its neighbor.
    expect(formulaMenuPlacement(around)).toMatchObject({ left: 486, top: 340 });
    expect(placed(cell(-1, 0))).toMatchObject({ side: 'below', left: 622, top: 364 });
    expect(placed(cell(-1, -1), 'below').side).toBe('below');
    expect(placed(cell(-1, 1), 'below')).toMatchObject({ side: 'above', top: 302 });
    expect(placed(cell(-1, 2), 'above').side).toBe('above');
    expect(placed(cell(-1, 2)).side).toBe('left');
    // No place is free: the hint stays where it is with no pick.
    const all = { left: 0, top: 0, right: 900, bottom: 560 };
    expect(placed(all, 'above')).toEqual(formulaMenuPlacement(around));
  });

  test('a popup as wide as the window goes past the picked cells next to the edited cell', () => {
    const cell = (top: number, bottom: number) => ({ left: 100, top, right: 160, bottom });
    const placed = (anchor: ReturnType<typeof cell>, clear: ReturnType<typeof cell>) =>
      formulaMenuPlacement({
        anchor,
        area: { left: 0, top: 0, right: 390, bottom: 560 },
        width: 374,
        height: 58,
        rtl: false,
        position: 'cell',
        clear,
      });
    // The edited cell is in the last row of the window, and the picked cells are above it.
    expect(placed(cell(530, 550), cell(470, 530))).toMatchObject({ side: 'over', top: 408 });
    expect(placed(cell(530, 550), cell(450, 530))).toMatchObject({ side: 'over', top: 388 });
    // The edited cell is in the first row, and the picked cells are below it.
    expect(placed(cell(10, 30), cell(30, 90))).toMatchObject({ side: 'under', top: 94 });
  });

  test('argument help of the bar stands in the free end of the field', () => {
    const at = (used?: number, rtl = false, width = 200) =>
      formulaMenuPlacement({
        anchor: box(50, 110, 700, 24),
        area,
        width,
        height: 20,
        rtl,
        position: 'bar-hint',
        used,
      });
    expect(at(90)).toEqual({ left: 546, top: 112, maxHeight: 24 });
    // A formula that starts at the right leaves its free end at the left.
    expect(at(90, true)).toEqual({ left: 54, top: 112, maxHeight: 24 });
    // The next characters of the formula keep their room.
    expect(at(472).top).toBe(112);
    // Else it is below the end of the field: never over the commands above, which have room.
    expect(at(473)).toEqual({ left: 550, top: 138, maxHeight: 454 });
    expect(at(473, true).left).toBe(50);
    expect(at().top).toBe(138);
    expect(at(90, false, 690)).toEqual({ left: 60, top: 138, maxHeight: 454 });
  });

  test('is below the field, or above it when only the space above holds the popup', () => {
    const at = (top: number, height: number) =>
      formulaMenuPlacement({ anchor: box(100, top, 80, 20), area, width: 300, height, rtl: false });
    expect(at(50, 200)).toEqual({ left: 100, top: 74, maxHeight: 518 });
    expect(at(500, 200)).toEqual({ left: 100, top: 296, maxHeight: 488 });
    // Neither side holds it: the larger one, with a limit.
    expect(at(200, 900)).toEqual({ left: 100, top: 224, maxHeight: 368 });
    expect(at(400, 900)).toEqual({ left: 100, top: 8, maxHeight: 388 });
  });

  test('starts at the start edge of the field and stays inside the area', () => {
    const at = (left: number, rtl = false, width = 300) =>
      formulaMenuPlacement({ anchor: box(left, 50, 80, 20), area, width, height: 100, rtl }).left;
    expect(at(100)).toBe(100);
    expect(at(700)).toBe(492);
    expect(at(-40)).toBe(8);
    expect(at(600, true)).toBe(380);
    expect(at(100, true)).toBe(8);
    expect(at(100, false, 900)).toBe(8);
  });

  test('follows the field after a scroll, a resize, and a new style', async () => {
    const p = page({ shadow: true });
    p.menu.show(p.input, CHOICES, null, 'Functions', none);
    const field = { at: box(100, 50, 80, 20) };
    const panel = layOut(p, field, [300, 100]);
    // A scroll inside the shadow root does not reach the document.
    p.bar.dispatchEvent(new p.win.Event('scroll') as unknown as Event);
    await p.frame();
    expect([panel.style.left, panel.style.top]).toEqual(['100px', '74px']);
    field.at = box(120, 560, 80, 20);
    p.win.dispatchEvent(new p.win.Event('resize'));
    await p.frame();
    expect([panel.style.left, panel.style.top]).toEqual(['120px', '456px']);
    field.at = box(140, 50, 80, 20);
    p.input.style.left = '140px';
    await p.frame();
    expect([panel.style.left, panel.style.top]).toEqual(['140px', '74px']);
  });

  test('a long formula leaves the headings clear and gives the strip back to messages', async () => {
    const p = page();
    const canvas = p.doc.createElement('div');
    canvas.className = 'xlsx-canvas';
    const grid = p.doc.createElement('div');
    canvas.append(grid);
    const strip = p.doc.createElement('div');
    strip.className = 'xlsx-status-strip';
    const message = p.doc.createElement('div');
    message.className = 'xlsx-notice';
    strip.append(message);
    p.editor.append(canvas, strip);
    grid.getBoundingClientRect = () => box(12, 145, 376, 310);
    strip.getBoundingClientRect = () => box(12, 455, 376, 30);
    p.input.className = 'xlsx-cell-content';
    const show = () => p.menu.show(p.input, [], HINT, 'Functions', none, grid);
    show();
    const field = { at: box(16, 115, 210, 24) };
    const panel = layOut(p, field, [260, 20]);
    show();
    expect([panel.style.left, panel.style.top]).toEqual(['70px', '460px']);
    message.textContent = 'Check this entry';
    await p.frame();
    expect(panel.style.top).toBe('143px');
    message.textContent = '';
    await p.frame();
    expect(panel.style.top).toBe('460px');
    field.at = box(16, 115, 320, 24);
    show();
    expect(panel.style.top).toBe('117px');
    field.at = box(16, 115, 210, 24);
    strip.getBoundingClientRect = () => box(12, 590, 376, 30);
    show();
    expect(panel.style.top).toBe('143px');
    p.menu.clear();
    message.textContent = 'Saved';
    await p.frame();
    expect(p.$('.xlsx-formula-menu')).toBeNull();
  });

  test('keeps the sheet tabs clear for the cell and the formula bar', () => {
    const p = page();
    const grid = p.doc.createElement('div');
    p.editor.append(grid);
    grid.getBoundingClientRect = () => box(12, 145, 776, 319);
    p.input.className = 'xlsx-cell-editor';
    const show = () => p.menu.show(p.input, CHOICES, null, 'Functions', none, grid);
    show();
    const field = { at: box(650, 441, 138, 23) };
    const panel = layOut(p, field, [403, 213]);
    show();
    expect(panel.style.top).toBe('243px');
    expect(parseFloat(panel.style.left) + 403).toBeLessThan(field.at.left);
    // The list can scroll when the space below the bar only holds a few choices.
    p.input.className = 'xlsx-cell-content';
    field.at = box(130, 115, 658, 24);
    grid.getBoundingClientRect = () => box(12, 145, 776, 126);
    show();
    expect([panel.style.top, panel.style.maxHeight]).toEqual(['143px', '120px']);
    // A collapsed grid must still let the bar show suggestions.
    grid.getBoundingClientRect = () => box(12, 145, 776, 0);
    show();
    expect(panel.style.maxHeight).toBe('449px');
  });

  test('follows the direction of the chrome, and the scale of the host', () => {
    const p = page({ dir: 'rtl' });
    p.menu.show(p.input, CHOICES, null, 'Functions', none);
    const panel = layOut(p, { at: box(400, 50, 200, 20) }, [300, 100]);
    p.menu.show(p.input, CHOICES, null, 'Functions', none);
    expect(panel.dir).toBe('rtl');
    expect(panel.style.left).toBe('300px');
    // A zoom of 2: the window shows twice the lengths of the style.
    panel.getBoundingClientRect = () => box(0, 0, 600, 200);
    p.menu.show(p.input, CHOICES, null, 'Functions', none);
    expect([panel.style.left, panel.style.top]).toEqual(['4px', '37px']);
    expect(panel.style.maxWidth).toBe('392px');
  });

  test('the help of the bar measures the formula, and moves out when the formula grows', () => {
    const p = page();
    const show = (text: string) => {
      p.input.value = text;
      p.menu.show(p.input, [], HINT, 'Arguments', none);
    };
    show('=IF(');
    const panel = layOut(p, { at: box(100, 50, 600, 24) }, [200, 20]);
    const ruler = p.$('.xlsx-formula-menu-ruler')!;
    ruler.getBoundingClientRect = () => box(0, 0, ruler.textContent!.length * 10, 18);
    show('=IF(A1');
    expect(panel.hasAttribute('data-bar')).toBe(true);
    expect([panel.style.left, panel.style.top]).toEqual(['496px', '52px']);
    show(`=IF(${'A'.repeat(40)}`);
    expect([panel.style.left, panel.style.top]).toEqual(['500px', '78px']);
    show('=IF(A1');
    expect(panel.style.top).toBe('52px');
    // The list, and the help of a cell editor, keep their own form.
    p.menu.show(p.input, CHOICES, null, 'Functions', none);
    expect(panel.hasAttribute('data-bar')).toBe(false);
    p.input.className = 'xlsx-cell-editor';
    show('=IF(');
    expect(panel.hasAttribute('data-bar')).toBe(false);
  });

  test('hides the popup of a field that is out of the window, and gives its keys back', async () => {
    const p = page();
    p.menu.show(p.input, CHOICES, null, 'Functions', none);
    const panel = p.$('.xlsx-formula-menu')!;
    p.input.toggleAttribute('data-offscreen', true);
    await p.frame();
    expect(panel.hasAttribute('data-away')).toBe(true);
    expect(p.menu.active()).toBeNull();
    expect(p.menu.step(1)).toBe(false);
    p.input.toggleAttribute('data-offscreen', false);
    await p.frame();
    expect(panel.hasAttribute('data-away')).toBe(false);
    expect(p.menu.active()).toBe(0);
  });
});

test('every listener and observer stops when the menu closes', () => {
  const { win, doc, input, menu } = page();
  const live = new Map<string, number>();
  const count = (key: string, by: number) => live.set(key, (live.get(key) ?? 0) + by);
  for (const [name, target] of [
    ['window', win],
    ['document', doc],
    ['field', input],
  ] as [string, EventTarget][]) {
    const { addEventListener: add, removeEventListener: remove } = target;
    target.addEventListener = (...args: Parameters<typeof add>) => {
      count(`${name} ${args[0]}`, 1);
      add.apply(target, args);
    };
    target.removeEventListener = (...args: Parameters<typeof remove>) => {
      count(`${name} ${args[0]}`, -1);
      remove.apply(target, args);
    };
  }
  for (const name of ['ResizeObserver', 'MutationObserver'] as const) {
    const Base = win[name] as unknown as typeof MutationObserver;
    Object.assign(win, {
      [name]: class extends Base {
        constructor(run: MutationCallback) {
          super(run);
          count(name, 1);
        }
        override disconnect() {
          count(name, -1);
          super.disconnect();
        }
      },
    });
  }
  for (let round = 0; round < 3; round += 1) {
    menu.show(input, CHOICES, null, 'Functions', none);
    menu.show(input, [], HINT, 'Arguments', none);
    expect(live.get('document scroll')).toBe(1);
    expect(live.get('window resize')).toBe(1);
    expect(live.get('ResizeObserver')).toBe(1);
    expect(live.get('MutationObserver')).toBe(1);
    // No choice and no signature closes the menu.
    menu.show(input, [], null, 'Functions', none);
    expect([...live.values()].every((n) => n === 0)).toBe(true);
  }
});

test('a field that leaves the page closes the menu', async () => {
  const { win, input, menu, $, frame } = page();
  menu.show(input, CHOICES, null, 'Functions', none);
  input.remove();
  win.dispatchEvent(new win.Event('resize'));
  await frame();
  expect($('.xlsx-formula-menu')).toBeNull();
  expect(input.hasAttribute('aria-controls')).toBe(false);
  menu.show(input, CHOICES, null, 'Functions', none);
  expect(menu.active()).toBeNull();
});
