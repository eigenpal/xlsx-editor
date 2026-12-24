// The help in the popup of an open formula (`formula-menu-help.ts`): the words of the active row or
// argument, a popup that keeps its rows while the user steps, the quiet form while the user picks
// cells, the choice to hide the words, and the short form with little space.

import { afterEach, describe, expect, test } from 'bun:test';
import { Window } from 'happy-dom';
import type { FormulaHelp } from '../formula-help.ts';
import { FormulaMenu } from '../formula-menu.ts';
import type { FormulaMenuHelp } from '../formula-menu-help.ts';

const menus: FormulaMenu[] = [];
const windows: Window[] = [];
afterEach(async () => {
  for (const menu of menus.splice(0)) menu.clear();
  for (const win of windows.splice(0)) await win.happyDOM.close();
});

const CHOICES = [
  { name: 'SUM', signature: 'SUM(number)' },
  { name: 'SUMIF', signature: 'SUMIF(range, condition)' },
];
const HINT = { name: 'SUMIF', args: ['range', 'condition'], active: 1 };
const ROWS: FormulaHelp[] = [
  { about: 'Adds numbers.', example: ['=SUM(D2:D20)', '', ''], use: 'Total cost', note: '' },
  { about: 'No description.', example: null, use: '', note: '' },
];
const CALL: FormulaHelp = {
  about: 'Adds the cells that match.',
  example: ['=SUMIF(B2:B20,', '"<b>Travel</b>"', ',D2:D20)'],
  use: 'Travel cost',
  note: 'What to match.',
};
const WORDS = {
  example: 'Sample',
  choose: 'choose',
  insert: 'insert',
  close: 'close',
  hide: 'hide help',
  show: 'show help',
  hidden: 'Help is hidden.',
  shown: 'Help is shown.',
};
const none = () => {};

function page(root: 'document' | 'shadow' = 'document') {
  const win = new Window({ width: 800, height: 600 });
  windows.push(win);
  const doc = win.document as unknown as Document;
  const editor = doc.createElement('div');
  editor.className = 'xlsx-editor';
  const input = doc.createElement('textarea');
  editor.append(input);
  let at: Document | ShadowRoot = doc;
  if (root === 'shadow') {
    const holder = doc.createElement('div');
    doc.body.append(holder);
    at = holder.attachShadow({ mode: 'open' });
    at.append(editor);
  } else doc.body.append(editor);
  const menu = new FormulaMenu();
  menus.push(menu);
  const $ = (selector: string) => at.querySelector<HTMLElement>(selector);
  const all = (selector: string) => [...at.querySelectorAll<HTMLElement>(selector)];
  const help = (over: Partial<FormulaMenuHelp> = {}): FormulaMenuHelp => ({
    of: (index) => ROWS[index]!,
    whole: () => false,
    picking: false,
    words: WORDS,
    ...over,
  });
  const list = (over: Partial<FormulaMenuHelp> = {}) =>
    menu.show(input, CHOICES, null, 'Functions', none, undefined, undefined, input, help(over));
  const call = (over: Partial<FormulaMenuHelp> = {}) =>
    menu.show(
      ...([input, [], HINT, 'Functions', none, undefined, undefined, input] as const),
      help({ of: () => CALL, ...over })
    );
  const send = (target: EventTarget, type: string, init: object = {}): Event => {
    const kind = type.startsWith('pointer') ? win.PointerEvent : win.MouseEvent;
    const event = new kind(type, { bubbles: true, cancelable: true, composed: true, ...init });
    target.dispatchEvent(event as unknown as Event);
    return event as unknown as Event;
  };
  const text = (selector: string) => all(selector).map((el) => el.textContent);
  const frames = async () => {
    for (let i = 0; i < 3; i += 1)
      await new Promise<void>((done) => win.requestAnimationFrame(() => done()));
  };
  return { win, doc, editor, input, menu, $, all, list, call, send, text, frames };
}

describe('the help of the list', () => {
  test('a shorter list reveals the keyboard choice without undoing a manual scroll', () => {
    const p = page();
    p.list();
    const list = p.$('[role="listbox"]')!;
    const row = p.all('[role="option"]')[1]!;
    let height = 88;
    let top = 44;
    Object.defineProperties(list, {
      clientHeight: { get: () => height },
      clientWidth: { get: () => (top === 44 ? 300 : 240) },
    });
    Object.defineProperties(row, {
      offsetTop: { get: () => top },
      offsetHeight: { get: () => 44 },
    });
    p.list();
    p.menu.step(1);
    expect(list.scrollTop).toBe(0);
    height = 64;
    p.list();
    expect(list.scrollTop).toBe(24);
    list.scrollTop = 0;
    p.list();
    expect(list.scrollTop).toBe(0);
    top = 56;
    p.menu.toggleHelp();
    expect(list.scrollTop).toBe(36);
    expect(p.menu.active()).toBe(1);
  });

  test('moving the popup to the bar for the same cell keeps the function', () => {
    const p = page();
    const bar = p.doc.createElement('textarea');
    p.editor.append(bar);
    p.input.value = '=SU';
    p.list();
    p.menu.step(1);
    const show = () =>
      p.menu.show(bar, CHOICES, null, 'Functions', none, undefined, undefined, p.input);
    show();
    expect(p.menu.active()).toBe(1);
    expect(p.input.getAttribute('aria-activedescendant')).toBe(p.all('[role="option"]')[1]!.id);
    p.list();
    expect(p.menu.active()).toBe(1);
    p.input.value = '=SUM';
    show();
    expect(p.menu.active()).toBe(0);
    p.menu.step(1);
    p.menu.show(bar, CHOICES, null, 'Functions', none);
    expect(p.menu.active()).toBe(0);
  });

  test('has the words of each row, and shows those of the active one', () => {
    const p = page();
    p.list();
    expect(p.text('.xlsx-formula-help-about')).toEqual(['Adds numbers.', 'No description.']);
    // A function with no example has no empty line.
    expect(p.text('.xlsx-formula-help-example')).toEqual(['Sample =SUM(D2:D20) Total cost']);
    const [first, second] = p.all('.xlsx-formula-help-detail');
    const [sum, sumif] = p.all('[role="option"]');
    expect(first!.hasAttribute('data-active')).toBe(true);
    expect(sum!.getAttribute('aria-describedby')).toBe(first!.id);
    p.menu.step(1);
    expect(second!.hasAttribute('data-active')).toBe(true);
    expect(first!.hasAttribute('data-active')).toBe(false);
    expect(sumif!.getAttribute('aria-describedby')).toBe(second!.id);
    expect(sum!.hasAttribute('aria-describedby')).toBe(false);
  });

  test('pointing compares functions without moving the caret, counter or keyboard choice', () => {
    const p = page('shadow');
    p.input.value = '=SU';
    p.input.setSelectionRange(2, 3);
    p.list({ of: (i) => (i ? CALL : ROWS[0]!) });
    const [sum, sumif] = p.all('[role="option"]');
    const [first, second] = p.all('.xlsx-formula-help-detail');
    const shown = () => p.$('.xlsx-formula-help-detail[data-active]');
    const compare = () =>
      p.send(sumif!.firstElementChild!, 'pointermove', { pointerType: 'mouse' });
    expect(shown()).toBe(first!);
    compare();
    expect(shown()).toBe(second!);
    expect(p.input.getAttribute('aria-activedescendant')).toBe(sum!.id);
    expect(p.$('[data-insert]')).toBe(sum!);
    expect(sum!.querySelector('svg')?.getAttribute('aria-hidden')).toBe('true');
    expect(sum!.getAttribute('aria-describedby')).toBe(first!.id);
    expect(sumif!.hasAttribute('aria-describedby')).toBe(false);
    expect(p.text('.xlsx-formula-help-position')).toEqual(['1 / 2']);
    expect([p.menu.active(), p.input.value, p.input.selectionStart, p.input.selectionEnd]).toEqual([
      0,
      '=SU',
      2,
      3,
    ]);
    p.send(p.$('.xlsx-formula-menu')!, 'pointerleave');
    expect(shown()).toBe(first!);
    compare();
    p.menu.step(1);
    p.menu.step(1);
    expect(shown()).toBe(first!);
    // The pointer is still on the second row.
    compare();
    expect(shown()).toBe(second!);
    p.send(p.$('[role="listbox"]')!, 'scroll');
    expect(shown()).toBe(first!);
  });

  test('scrolling only the list does not measure and scroll it again', async () => {
    const p = page();
    p.list();
    await p.frames();
    let visits = 0;
    const box = p.input.getBoundingClientRect.bind(p.input);
    p.input.getBoundingClientRect = () => {
      visits += 1;
      return box();
    };
    p.send(p.$('[role="listbox"]')!, 'scroll', { bubbles: false });
    await p.frames();
    expect(visits).toBe(0);
    p.send(p.editor, 'scroll', { bubbles: false });
    await p.frames();
    expect(visits).toBeGreaterThan(0);
  });

  test('a touch and a new edit leave no preview on the old row', () => {
    const p = page();
    p.list();
    const next = p.all('[role="option"]')[1]!;
    const shown = () => p.text('.xlsx-formula-help-detail[data-active] .xlsx-formula-help-about');
    p.send(next, 'pointermove', { pointerType: 'touch' });
    expect(shown()).toEqual(['Adds numbers.']);
    p.send(next, 'pointermove', { pointerType: 'pen' });
    expect(shown()).toEqual(['No description.']);
    p.send(next, 'pointermove', { pointerType: 'touch' });
    expect(shown()).toEqual(['Adds numbers.']);
    p.send(next, 'pointermove', { pointerType: 'mouse' });
    p.input.value = '=SUM';
    p.list();
    expect(shown()).toEqual(['Adds numbers.']);
    p.menu.toggleHelp();
    p.send(next, 'pointermove', { pointerType: 'mouse' });
    expect(shown()).toEqual([]);
    p.menu.toggleHelp();
    expect(shown()).toEqual(['Adds numbers.']);
  });

  test('a step makes no element, so no row moves', () => {
    const p = page();
    p.list();
    const before = p.all('.xlsx-formula-menu *');
    p.menu.step(1);
    p.list();
    expect(p.all('.xlsx-formula-menu *')).toEqual(before);
    expect(p.menu.active()).toBe(1);
  });

  test('names the keys, and not Tab for a name that is whole', () => {
    const p = page();
    p.list({ whole: (index) => index === 0 });
    expect(p.text('.xlsx-formula-help-key')).toEqual(['choose', 'insert', 'close']);
    const insert = p.all('.xlsx-formula-help-key')[1]!;
    expect(insert.hasAttribute('data-off')).toBe(true);
    expect(p.$('[data-insert]')).toBeNull();
    const position = p.all('.xlsx-formula-help-position')[0]!;
    expect(position.textContent).toBe('1 / 2');
    expect(position.getAttribute('aria-hidden')).toBe('true');
    p.menu.step(1);
    expect(insert.hasAttribute('data-off')).toBe(false);
    expect(p.$('[data-insert]')).toBe(p.all('[role="option"]')[1]!);
    expect(position.textContent).toBe('2 / 2');
  });

  test('asks for the words of the rows that it shows, and for none when they are hidden', () => {
    const p = page();
    const asked: number[] = [];
    const many = Array.from({ length: 40 }, (_, i) => ({ name: `F${i}`, signature: `F${i}()` }));
    const of = (index: number) => (asked.push(index), ROWS[0]!);
    const show = () =>
      p.menu.show(p.input, many, null, 'Functions', none, undefined, undefined, p.input, {
        of,
        whole: () => false,
        picking: false,
        words: WORDS,
      });
    show();
    expect(asked).toEqual(p.all('[role="option"]').map((_, i) => i));
    asked.length = 0;
    p.menu.toggleHelp();
    show();
    expect(asked).toEqual([]);
  });
});

describe('the help of a call', () => {
  test('has the note, the description, and the example with its argument marked', async () => {
    const p = page();
    p.call();
    expect(p.text('.xlsx-formula-help-note')).toEqual(['What to match.']);
    expect(p.text('.xlsx-formula-help-about')).toEqual(['Adds the cells that match.']);
    // The words are text only.
    expect(p.text('.xlsx-formula-help-argument')).toEqual(['"<b>Travel</b>"']);
    expect(p.$('.xlsx-formula-help b')).toBeNull();
    const formula = p.$('.xlsx-formula-help-formula')!;
    expect(formula.textContent).toBe('=SUMIF(B2:B20,"<b>Travel</b>",D2:D20)');
    expect(formula.dir).toBe('ltr');
    expect(formula.parentElement?.textContent).toStartWith('Sample =SUMIF(');
    expect(p.text('.xlsx-formula-help-key')).toEqual([]);
    await p.frames();
    expect(p.$('[role="status"]')!.textContent).toBe('SUMIF: condition. What to match.');
    // The status tells the note, so a reader does not read it two times.
    expect(p.$('.xlsx-formula-help')!.getAttribute('aria-hidden')).toBe('true');
  });

  test('a pick keeps only the note, with no key and no button', () => {
    const p = page();
    p.call({ picking: true });
    expect(p.text('.xlsx-formula-help-detail')).toEqual(['What to match.']);
    expect(p.$('.xlsx-formula-help-keys')!.hidden).toBe(true);
    p.call();
    expect(p.$('.xlsx-formula-help-keys')!.hidden).toBe(false);
    expect(p.text('.xlsx-formula-help-about')).toEqual(['Adds the cells that match.']);
  });

  test('no help gives the signature alone, and F1 to the browser', () => {
    const p = page();
    p.menu.show(p.input, [], HINT, 'Functions', none);
    expect(p.$('.xlsx-formula-help')).toBeNull();
    expect(p.$('.xlsx-formula-help-toggle')).toBeNull();
    expect(p.menu.toggleHelp()).toBe(false);
    p.call();
    p.menu.show(p.input, [], HINT, 'Functions', none);
    expect(p.$('.xlsx-formula-help')).toBeNull();
  });
});

describe('the choice to hide the help', () => {
  test('keeps the signature and the key that shows the help again', async () => {
    const p = page();
    p.call();
    expect(p.menu.toggleHelp()).toBe(true);
    expect(p.$('.xlsx-formula-menu-signature')!.textContent).toBe('SUMIF(range, condition)');
    expect(p.$('.xlsx-formula-help')!.hidden).toBe(true);
    expect(p.text('.xlsx-formula-help-toggle')).toEqual(['show help']);
    await p.frames();
    expect(p.$('[role="status"]')!.textContent).toBe('Help is hidden.');
    p.menu.toggleHelp();
    expect(p.text('.xlsx-formula-help-toggle')).toEqual(['hide help']);
    expect(p.text('.xlsx-formula-help-note')).toEqual(['What to match.']);
    await p.frames();
    expect(p.$('[role="status"]')!.textContent).toBe(
      'Help is shown. SUMIF: condition. What to match.'
    );
  });

  test('stays for the next popup of the editor, and keeps the active row', () => {
    const p = page();
    p.list();
    p.menu.step(1);
    p.menu.toggleHelp();
    expect(p.menu.active()).toBe(1);
    // Hidden words leave no description of a row that is not there.
    expect(p.all('[aria-describedby]').filter((el) => el.role === 'option')).toEqual([]);
    p.menu.clear();
    expect(p.menu.toggleHelp()).toBe(false);
    p.call();
    expect(p.text('.xlsx-formula-help-toggle')).toEqual(['show help']);
  });

  test('a held key changes the help one time', () => {
    const p = page();
    p.call();
    p.menu.toggleHelp();
    expect(p.menu.toggleHelp(true)).toBe(true);
    expect(p.text('.xlsx-formula-help-toggle')).toEqual(['show help']);
  });

  test.each(['document', 'shadow'] as const)('a press on the button in a %s', (root) => {
    const p = page(root);
    p.list();
    p.input.focus();
    const button = p.$('.xlsx-formula-help-toggle')!;
    expect(button.tabIndex).toBe(-1);
    expect(button.getAttribute('aria-keyshortcuts')).toBe('F1');
    // The press keeps the keyboard in the text area, and no row and no cell gets it.
    expect(p.send(button, 'mousedown').defaultPrevented).toBe(true);
    let outside = 0;
    p.doc.addEventListener('click', () => (outside += 1));
    p.send(button, 'click', { button: 2 });
    expect(p.text('.xlsx-formula-help-toggle')).toEqual(['hide help']);
    p.send(button, 'click');
    expect(p.text('.xlsx-formula-help-toggle')).toEqual(['show help']);
    expect(p.menu.active()).toBe(0);
    expect(outside).toBe(0);
  });
});

describe('the place of the help', () => {
  const box = (left: number, top: number, width: number, height: number) =>
    ({ left, top, width, height, right: left + width, bottom: top + height }) as DOMRect;

  test('little space leaves out the example, then the description, and more space gives them back', () => {
    const p = page();
    p.call();
    const panel = p.$('.xlsx-formula-menu')!;
    let top = 290;
    p.input.getBoundingClientRect = () => box(100, top, 80, 20);
    const withExample = 400;
    let withAbout = 330;
    const height = () => {
      const short = panel.getAttribute('data-short');
      return short === null ? withExample : short === 'example' ? withAbout : 60;
    };
    Object.defineProperty(panel, 'offsetWidth', { get: () => 200 });
    Object.defineProperty(panel, 'offsetHeight', { get: height });
    panel.getBoundingClientRect = () =>
      box(parseFloat(panel.style.left) || 0, parseFloat(panel.style.top) || 0, 200, height());
    p.call({ words: { ...WORDS } });
    expect(panel.getAttribute('data-short')).toBe('all');
    withAbout = 200;
    p.call();
    expect(panel.getAttribute('data-short')).toBe('example');
    top = 40;
    p.call();
    expect(panel.hasAttribute('data-short')).toBe(false);
  });

  test.each(['cell', 'bar'])('a wide hint on a short grid in the %s', (kind) => {
    const p = page();
    if (kind === 'cell') p.input.classList.add('xlsx-cell-editor');
    const grid = p.doc.createElement('div');
    p.editor.append(grid);
    p.input.getBoundingClientRect = () =>
      kind === 'cell' ? box(350, 185, 80, 20) : box(130, 100, 520, 26);
    let bottom = 420;
    grid.getBoundingClientRect = () => box(10, 130, 780, bottom - 130);
    const show = () =>
      p.menu.show(p.input, [], HINT, 'Functions', none, grid, undefined, p.input, {
        of: () => CALL,
        whole: () => false,
        words: WORDS,
        picking: false,
      });
    show();
    const panel = p.$('.xlsx-formula-menu')!;
    const height = () => {
      if (panel.hasAttribute('data-low')) return 52;
      switch (panel.getAttribute('data-short')) {
        case 'example':
          return 110;
        case 'all':
          return 96;
        case 'signature':
          return 56;
        default:
          return 136;
      }
    };
    Object.defineProperty(panel, 'offsetWidth', { get: () => 410 });
    Object.defineProperty(panel, 'offsetHeight', { get: height });
    panel.getBoundingClientRect = () =>
      box(parseFloat(panel.style.left) || 0, parseFloat(panel.style.top) || 0, 410, height());
    show();
    expect(panel.getBoundingClientRect().top).toBeGreaterThan(350);
    expect(panel.getBoundingClientRect().bottom).toBeLessThanOrEqual(bottom);
    expect(p.text('.xlsx-formula-menu-argument')).toEqual(['condition']);
    expect(p.text('.xlsx-formula-help-toggle')).toEqual(['show help']);
    bottom = 586;
    show();
    expect(p.text('.xlsx-formula-help-toggle')).toEqual(['hide help']);
    bottom = 420;
    show();
    expect(p.text('.xlsx-formula-help-toggle')).toEqual(['show help']);
    p.menu.toggleHelp();
    expect(panel.hasAttribute('data-short')).toBe(false);
    expect(p.text('.xlsx-formula-help-toggle')).toEqual(['hide help']);
    p.menu.toggleHelp();
    expect(panel.hasAttribute('data-low')).toBe(true);
    p.menu.toggleHelp();
    expect(panel.hasAttribute('data-short')).toBe(false);
    expect(panel.hasAttribute('data-low')).toBe(false);
  });

  test('a long list can scroll and still describe the active function', () => {
    const p = page();
    p.list();
    const panel = p.$('.xlsx-formula-menu')!;
    p.input.getBoundingClientRect = () => box(100, 290, 620, 20);
    const height = () => (panel.hasAttribute('data-short') ? 308 : 380);
    Object.defineProperty(panel, 'offsetWidth', { get: () => 360 });
    Object.defineProperty(panel, 'offsetHeight', { get: height });
    panel.getBoundingClientRect = () => box(0, 0, 360, height());
    p.list();
    expect(panel.getAttribute('data-short')).toBe('example');
    expect(panel.hasAttribute('data-columns')).toBe(false);
    expect(parseFloat(panel.style.maxHeight)).toBeLessThan(height());
    p.menu.step(1);
    expect(p.text('.xlsx-formula-help-detail[data-active]')).toEqual(['No description.']);
  });

  test('a short, wide space puts the description beside the list and keeps the tabs clear', () => {
    const p = page();
    const grid = p.doc.createElement('div');
    p.editor.append(grid);
    p.input.getBoundingClientRect = () => box(130, 100, 520, 26);
    let bottom = 252;
    grid.getBoundingClientRect = () => box(10, 130, 650, bottom - 130);
    const show = () =>
      p.menu.show(p.input, CHOICES, null, 'Functions', none, grid, undefined, p.input, {
        of: (index) => ROWS[index]!,
        whole: () => false,
        words: WORDS,
        picking: false,
      });
    show();
    const panel = p.$('.xlsx-formula-menu')!;
    const side = () => panel.hasAttribute('data-columns');
    const height = () => (side() ? 98 : panel.hasAttribute('data-short') ? 142 : 205);
    const width = () => (side() ? 560 : 360);
    Object.defineProperty(panel, 'offsetWidth', { get: width });
    Object.defineProperty(panel, 'offsetHeight', { get: height });
    panel.getBoundingClientRect = () =>
      box(parseFloat(panel.style.left) || 0, parseFloat(panel.style.top) || 0, width(), height());
    const help = p.$('.xlsx-formula-help')!;
    let content = 101;
    Object.defineProperties(help, {
      clientHeight: { get: () => 100 },
      scrollHeight: { get: () => content },
    });
    show();
    expect(side()).toBe(true);
    expect(panel.getAttribute('data-short')).toBe('example');
    // A wider column lets every example fit. Keep the keyboard choice when space changes.
    content = 100;
    show();
    expect(side()).toBe(true);
    expect(panel.hasAttribute('data-short')).toBe(false);
    expect(panel.getBoundingClientRect().bottom).toBeLessThanOrEqual(bottom);
    p.menu.step(1);
    expect(p.menu.active()).toBe(1);
    content = 121;
    show();
    expect(panel.getAttribute('data-short')).toBe('example');
    expect(p.menu.active()).toBe(1);
    p.menu.toggleHelp();
    expect(side()).toBe(false);
    p.menu.toggleHelp();
    expect(side()).toBe(true);
    expect(p.menu.active()).toBe(1);
    bottom = 530;
    show();
    expect(side()).toBe(false);
    expect(panel.hasAttribute('data-short')).toBe(false);
    expect(p.menu.active()).toBe(1);
  });

  test('the help of a call is low without its words', () => {
    const p = page();
    p.call();
    const panel = p.$('.xlsx-formula-menu')!;
    expect(panel.hasAttribute('data-low')).toBe(false);
    p.call({ picking: true });
    expect(panel.hasAttribute('data-low')).toBe(true);
    p.call();
    p.menu.toggleHelp();
    expect(panel.hasAttribute('data-low')).toBe(true);
    p.list();
    expect(panel.hasAttribute('data-low')).toBe(false);
  });
});
