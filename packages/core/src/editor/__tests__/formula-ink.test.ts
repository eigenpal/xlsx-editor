// The marks under the references of a formula field (`FormulaInk`): they are a copy of the text
// that nobody can edit, focus, or read twice, they follow the field, they are unseen when their
// place is not sure, and they stop every listener when they go. happy-dom has no layout, so the
// tests give the field, the layer, and the marked text their sizes, and run the frames.

import { afterEach, describe, expect, test } from 'bun:test';
import { Window } from 'happy-dom';
import { FormulaInk } from '../formula-ink.ts';

const inks: FormulaInk[] = [];
const windows: Window[] = [];
afterEach(async () => {
  for (const ink of inks.splice(0)) ink.clear();
  for (const win of windows.splice(0)) await win.happyDOM.close();
});

const TEXT = '=SUM(A1,B2:C3)+A1';
const REFS = [
  { start: 5, end: 7, color: 0 },
  { start: 8, end: 13, color: 1 },
  { start: 15, end: 17, color: 0 },
];

type Size = Partial<Record<'left' | 'top' | 'width' | 'height', number>>;
const rect = ({ left = 0, top = 0, width = 0, height = 0 }: Size) =>
  ({ left, top, width, height, right: left + width, bottom: top + height }) as DOMRect;
const sizes = (el: Element, values: Record<string, number>): void => {
  for (const [name, value] of Object.entries(values))
    Object.defineProperty(el, name, { value, configurable: true });
};

/** An editor with one formula field, in a window of its own with observers that the test runs. */
function page(text = TEXT) {
  const win = new Window({ width: 800, height: 600 });
  windows.push(win);
  const observers = new Map<string, Set<() => void>>([
    ['resize', new Set()],
    ['mutation', new Set()],
  ]);
  const fake = (kind: string) =>
    class {
      readonly #run: () => void;
      constructor(run: () => void) {
        this.#run = run;
      }
      observe() {
        observers.get(kind)!.add(this.#run);
      }
      disconnect() {
        observers.get(kind)!.delete(this.#run);
      }
    };
  Object.assign(win, { ResizeObserver: fake('resize'), MutationObserver: fake('mutation') });
  const doc = win.document as unknown as Document;
  const editor = doc.createElement('div');
  editor.className = 'xlsx-editor';
  const bar = doc.createElement('div');
  const input = doc.createElement('textarea');
  const note = doc.createElement('span');
  input.value = text;
  bar.append(input, note);
  editor.append(bar);
  doc.body.append(editor);
  const ink = new FormulaInk();
  inks.push(ink);
  const $ = (name = '') => doc.querySelector<HTMLElement>(`.xlsx-formula-ink${name}`);
  const marks = () => [...doc.querySelectorAll<HTMLElement>('.xlsx-formula-ink-mark')];
  const run = (kind: string) => {
    for (const fire of [...observers.get(kind)!]) fire();
  };
  const send = (type: string) =>
    input.dispatchEvent(new win.Event(type, { bubbles: true }) as unknown as Event);
  const seen = () => $('-view')?.style.visibility !== 'hidden';
  return { win, doc, bar, input, note, ink, $, marks, run, send, seen, observers };
}

test('the bracket stays on the text side at a line end', () => {
  const { ink, input, $, run } = page();
  input.value = '=SUM(\nA1,';
  input.focus();
  for (const i of [5, 6, input.value.length]) {
    input.setSelectionRange(i, i);
    ink.show(input, [], null, input, true);
    expect($('-point')?.classList.contains('xlsx-formula-ink-point--end')).toBe(i !== 6);
  }
  const layer = $('-point')!.parentElement!;
  sizes(input, { clientWidth: 50, scrollWidth: 90 });
  run('resize');
  expect(layer.hasAttribute('data-overflow')).toBe(true);
  sizes(input, { clientWidth: 100, scrollWidth: 100 });
  run('resize');
  expect(layer.hasAttribute('data-overflow')).toBe(false);
  input.setSelectionRange(6, 8);
  ink.show(input, [], null, input, true);
  expect($('-point')).toBeNull();
  expect(input.value).toBe('=SUM(\nA1,');
});

describe('the copy of the text', () => {
  test('marks each reference in its color, and holds the whole text', () => {
    const { ink, input, marks, $, seen } = page();
    ink.show(input, REFS, 1);
    expect(marks().map((el) => el.textContent)).toEqual(['A1', 'B2:C3', 'A1']);
    expect(marks().map((el) => el.className)).toEqual([
      'xlsx-formula-ink-mark xlsx-formula-color-0',
      'xlsx-formula-ink-mark xlsx-formula-ink-mark--active xlsx-formula-color-1',
      'xlsx-formula-ink-mark xlsx-formula-color-0',
    ]);
    expect($('-text')!.textContent).toBe(`${TEXT}\n`);
    expect(seen()).toBe(true);
  });

  test('leaves the field, its caret, and its focus as they are', () => {
    const { ink, input, doc, note, $ } = page();
    input.focus();
    input.setSelectionRange(6, 9);
    const before = input.outerHTML;
    ink.show(input, REFS, 0);
    ink.show(input, REFS, null);
    expect(doc.activeElement).toBe(input);
    expect([input.selectionStart, input.selectionEnd]).toEqual([6, 9]);
    expect(input.outerHTML).toBe(before);
    expect(input.value).toBe(TEXT);
    // The layer is right after the field, and nobody reads, presses, or edits it.
    expect(input.nextElementSibling).toBe($());
    expect($()!.nextElementSibling).toBe(note);
    expect($()!.getAttribute('aria-hidden')).toBe('true');
    expect($()!.hasAttribute('inert')).toBe(true);
    expect($()!.querySelector('textarea, input, [contenteditable], [tabindex]')).toBeNull();
  });

  test('keeps markup in the draft as text', () => {
    const text = `='<img src=x onerror="a()">'!A1&"<b>"`;
    const { ink, input, marks, $ } = page(text);
    const end = text.indexOf('&');
    ink.show(input, [{ start: 1, end, color: 2 }], null);
    expect(marks()[0]!.textContent).toBe(text.slice(1, end));
    expect($()!.querySelector('img, b')).toBeNull();
  });

  test('takes the text style of the field, and no other text in a style value', () => {
    const { ink, input, $ } = page();
    input.style.fontFamily = '"Carlito", sans-serif';
    input.style.fontSize = '15px';
    input.style.whiteSpace = 'pre-wrap';
    input.style.paddingLeft = '8px';
    input.style.zIndex = '3';
    ink.show(input, REFS, null);
    const { style } = $('-text')!;
    expect(style.fontFamily).toContain('Carlito');
    expect([style.fontSize, style.whiteSpace, style.paddingLeft]).toEqual([
      '15px',
      'pre-wrap',
      '8px',
    ]);
    expect($()!.style.zIndex).toBe('3');
  });
});

describe('the references', () => {
  test('one with a bad span or color has no mark, and the others keep theirs', () => {
    const { ink, input, marks } = page();
    const bad = [
      { start: -1, end: 2, color: 0 },
      { start: 5, end: 7, color: 0 },
      { start: 6, end: 9, color: 1 },
      { start: 9, end: 9, color: 1 },
      { start: 9, end: 10, color: 6 },
      { start: 10.5, end: 12, color: 1 },
      { start: 15, end: 17, color: 5 },
      { start: 16, end: 99, color: 1 },
    ];
    ink.show(input, bad, 99);
    expect(marks().map((el) => el.textContent)).toEqual(['A1', 'A1']);
  });

  test('at most 64 have a mark, with the active one always among them', () => {
    const count = 100;
    const { ink, input, marks } = page(`=${'A1+'.repeat(count)}0`);
    const refs = Array.from({ length: count }, (_, i) => ({
      start: 1 + i * 3,
      end: 3 + i * 3,
      color: i % 6,
    }));
    ink.show(input, refs, null);
    expect(marks()).toHaveLength(64);
    ink.show(input, refs, 90);
    expect(marks()).toHaveLength(64);
    expect(marks()[63]!.className).toContain('--active');
    expect(marks()[63]!.className).toContain(`color-${90 % 6}`);
  });

  test('none, a text past the longest formula, and a field with no page leave no layer', () => {
    const { ink, input, $ } = page();
    ink.show(input, REFS, null);
    ink.show(input, [], null);
    expect($()).toBeNull();
    input.value = `=A1+${'1'.repeat(8192)}`;
    ink.show(input, [{ start: 1, end: 3, color: 0 }], null);
    expect($()).toBeNull();
    input.value = TEXT;
    input.remove();
    ink.show(input, REFS, null);
    expect($()).toBeNull();
  });
});

describe('the parentheses at the caret', () => {
  /** The field with the keyboard and its caret at `at`. */
  const caretPage = (at: number, text = TEXT) => {
    const all = page(text);
    const { input, ink, doc } = all;
    input.focus();
    const pairs = () => [...doc.querySelectorAll<HTMLElement>('.xlsx-formula-ink-pair')];
    const show = (caret: number, end = caret) => {
      input.setSelectionRange(caret, end);
      ink.show(input, REFS, null);
    };
    show(at);
    return { ...all, pairs, show };
  };

  test('have marks of their own, and the references keep theirs', () => {
    const { pairs, marks, show, $ } = caretPage(1);
    const [refs, looks] = [marks(), marks().map((el) => el.outerHTML)];
    expect(pairs()).toEqual([]);
    const nodes = [...$('-text')!.childNodes];
    show(14);
    expect(pairs().map((el) => [el.textContent, el.className])).toEqual([
      ['(', 'xlsx-formula-ink-pair'],
      [')', 'xlsx-formula-ink-pair'],
    ]);
    expect($('-text')!.textContent).toBe(`${TEXT}\n`);
    expect(pairs()[0]!.nextElementSibling).toBe(refs[0]!);
    expect(pairs()[1]!.previousElementSibling).toBe(refs[1]!);
    // The same elements with the same content, so the browser paints no reference again.
    expect(marks()).toEqual(refs);
    expect(marks().map((el) => el.outerHTML)).toEqual(looks);
    show(1);
    expect([...$('-text')!.childNodes]).toEqual(nodes);
    expect($('-text')!.textContent).toBe(`${TEXT}\n`);
  });

  test('two in one piece of text, and one that is alone, stand in their places', () => {
    const { input, ink, $ } = page('=PI()+(2))');
    input.focus();
    const at = (caret: number) => {
      input.setSelectionRange(caret, caret);
      ink.show(input, [], null);
      return [...$('-text')!.childNodes].map((node) => node.textContent);
    };
    expect(at(5)).toEqual(['=PI', '(', '', ')', '+(2))\n']);
    expect(at(9)).toEqual(['=PI()+', '(', '2', ')', ')\n']);
    expect(at(10)).toEqual(['=PI()+(2)', ')', '\n']);
    expect($('-text')!.children[0]!.className).toBe(
      'xlsx-formula-ink-pair xlsx-formula-ink-pair--alone'
    );
  });

  test('have none with no caret: a selection, or a field with no keyboard', () => {
    const { pairs, show, input } = caretPage(14);
    expect(pairs()).toHaveLength(2);
    show(5, 14);
    expect(pairs()).toEqual([]);
    show(14);
    input.blur();
    show(14);
    expect(pairs()).toEqual([]);
  });

  test('a call for the same caret writes nothing, and the marks follow a scroll', () => {
    const { pairs, show, input, send, $ } = caretPage(14);
    const [first] = pairs();
    show(14);
    expect(pairs()[0]).toBe(first!);
    input.scrollLeft = 30;
    send('scroll');
    expect($('-text')!.style.transform).toBe('translate(-30px, 0px)');
    expect(pairs()[0]).toBe(first!);
  });

  test('go with the typed text, and with the layer', () => {
    const { ink, input, send, seen, pairs, $ } = caretPage(14);
    input.value = '=SUM(A1';
    send('input');
    expect(seen()).toBe(false);
    ink.show(input, REFS.slice(0, 1), null);
    expect([seen(), pairs().length]).toEqual([true, 0]);
    expect($('-text')!.textContent).toBe('=SUM(A1\n');
    ink.clear();
    expect([$(), pairs().length]).toEqual([null, 0]);
  });

  test('never take a part of the mark of a reference', () => {
    const { ink, input, marks, pairs } = caretPage(14);
    ink.show(input, [{ start: 1, end: 6, color: 0 }], null);
    expect(marks().map((el) => el.textContent)).toEqual(['SUM(A']);
    expect(pairs()).toEqual([]);
  });
});

describe('the cost', () => {
  test('a call with the same content reads no layout and writes nothing', () => {
    const { ink, input, win, $ } = page();
    ink.show(input, REFS, 0);
    let reads = 0;
    const real = win.getComputedStyle.bind(win);
    win.getComputedStyle = (el) => {
      reads += 1;
      return real(el);
    };
    input.getBoundingClientRect = () => {
      reads += 1;
      return rect({});
    };
    const layer = $()!;
    const before = layer.outerHTML;
    for (let i = 0; i < 5; i += 1)
      ink.show(
        input,
        REFS.map((ref) => ({ ...ref })),
        0
      );
    expect(reads).toBe(0);
    expect($()).toBe(layer);
    expect(layer.outerHTML).toBe(before);
  });

  test('a new text keeps the nodes, and a shorter list removes the rest', () => {
    const { ink, input, marks, $ } = page();
    ink.show(input, REFS, null);
    const [first, second] = marks();
    const layer = $();
    input.value = '=SUM(A1,B2)';
    ink.show(
      input,
      [
        { start: 5, end: 7, color: 0 },
        { start: 8, end: 10, color: 1 },
      ],
      1
    );
    expect($()).toBe(layer);
    expect(marks()).toEqual([first!, second!]);
    expect($('-text')!.textContent).toBe('=SUM(A1,B2)\n');
    expect($('-text')!.childNodes).toHaveLength(5);
  });
});

describe('the place', () => {
  test('is the inside of the field, and corrects the fraction of a pixel', () => {
    const { ink, input, $, run } = page();
    sizes(input, { offsetLeft: 40, offsetTop: 10, clientLeft: 2, clientTop: 2 });
    sizes(input, { offsetWidth: 200, offsetHeight: 24, clientWidth: 196, clientHeight: 20 });
    sizes(input, { scrollWidth: 196, scrollHeight: 20 });
    input.getBoundingClientRect = () => rect({ left: 140.4, top: 50, width: 200.4, height: 24 });
    ink.show(input, REFS, null);
    const view = $('-view')!;
    sizes($('-text')!, { scrollWidth: 196, scrollHeight: 20 });
    // The layer shows where its style puts it, from a corner of its box at 100, 40.
    view.getBoundingClientRect = () =>
      rect({ left: 100 + parseFloat(view.style.left), top: 40 + parseFloat(view.style.top) });
    run('resize');
    run('resize');
    expect(100 + parseFloat(view.style.left)).toBeCloseTo(142.4, 2);
    expect(40 + parseFloat(view.style.top)).toBeCloseTo(52, 2);
    expect(view.style.width).toBe('196.4px');
    expect(view.style.height).toBe('20px');
  });

  test('follows a scroll of the text, also to negative offsets', () => {
    const { ink, input, $, send } = page();
    ink.show(input, REFS, null);
    input.scrollLeft = 120.5;
    input.scrollTop = 24;
    send('scroll');
    expect($('-text')!.style.transform).toBe('translate(-120.5px, -24px)');
    sizes(input, { scrollLeft: -30 });
    send('scroll');
    expect($('-text')!.style.transform).toBe('translate(30px, -24px)');
  });

  test('follows a new font size of the field with no new call', () => {
    const { ink, input, $, run } = page();
    ink.show(input, REFS, null);
    input.style.fontSize = '30px';
    run('mutation');
    expect($('-text')!.style.fontSize).toBe('30px');
  });
});

describe('the marks are unseen', () => {
  test('from the typed text to the call for it', () => {
    const { ink, input, send, seen } = page();
    ink.show(input, REFS, null);
    input.value = `=1${TEXT.slice(1)}`;
    send('input');
    expect(seen()).toBe(false);
    ink.show(
      input,
      REFS.map((ref) => ({ ...ref, start: ref.start + 1, end: ref.end + 1 })),
      null
    );
    expect(seen()).toBe(true);
    // The text changes and comes back: the same call shows the marks again.
    const text = input.value;
    input.value = '=2';
    send('input');
    input.value = text;
    expect(seen()).toBe(false);
    ink.show(
      input,
      REFS.map((ref) => ({ ...ref, start: ref.start + 1, end: ref.end + 1 })),
      null
    );
    expect(seen()).toBe(true);
  });

  test('while the field is unseen', () => {
    const { ink, input, run, seen } = page();
    ink.show(input, REFS, null);
    input.style.opacity = '0';
    run('mutation');
    expect(seen()).toBe(false);
    input.style.opacity = '';
    run('mutation');
    expect(seen()).toBe(true);
    input.style.display = 'none';
    run('mutation');
    expect(seen()).toBe(false);
  });

  test('when the copy wraps or measures in another way than the field', () => {
    const { ink, input, $, run, seen } = page();
    ink.show(input, REFS, null);
    const copy = $('-text')!;
    sizes(input, { scrollWidth: 400, scrollHeight: 40 });
    sizes(copy, { scrollWidth: 400, scrollHeight: 60 });
    run('resize');
    expect(seen()).toBe(false);
    sizes(copy, { scrollWidth: 400, scrollHeight: 40 });
    run('resize');
    expect(seen()).toBe(true);
    sizes(copy, { scrollWidth: 390 });
    run('resize');
    expect(seen()).toBe(false);
  });

  test('when the host rotates the editor, and not when it scales it', () => {
    const { ink, input, $, run, seen } = page();
    sizes(input, { offsetWidth: 200, offsetHeight: 24 });
    ink.show(input, REFS, null);
    input.getBoundingClientRect = () => rect({ width: 300, height: 36 });
    run('resize');
    expect(seen()).toBe(true);
    expect($('-view')!.style.width).toBe('0px');
    input.getBoundingClientRect = () => rect({ width: 201, height: 41 });
    run('resize');
    expect(seen()).toBe(false);
  });
});

/**
 * The field of `page` at 100, 50 with 200 by 40 pixels, and an ink that reports the hover. The text
 * has two lines, and `B2:C3` wraps: `B2:` ends the first line, and `C3` starts the second one.
 */
function hoverPage() {
  const all = page();
  const { win, input, marks, $ } = all;
  const heard: (number | null)[] = [];
  const ink = new FormulaInk((index) => heard.push(index));
  inks.push(ink);
  const frames = new Map<number, () => void>();
  let last = 0;
  let reads = 0;
  Object.assign(win, {
    requestAnimationFrame: (run: () => void) => (frames.set((last += 1), run), last),
    cancelAnimationFrame: (id: number) => frames.delete(id),
  });
  const frame = () => {
    const due = [...frames.values()];
    frames.clear();
    for (const run of due) run();
  };
  const boxes = [
    [rect({ left: 140, top: 50, width: 20, height: 20 })],
    [
      rect({ left: 170, top: 50, width: 30, height: 20 }),
      rect({ left: 100, top: 70, width: 20, height: 20 }),
    ],
    // Past the end of the field: the scroll hides this part of the text.
    [rect({ left: 130, top: 95, width: 20, height: 20 })],
  ];
  const lay = () => {
    $('-view')!.getBoundingClientRect = () => {
      reads += 1;
      return rect({ left: 100, top: 50, width: 200, height: 40 });
    };
    marks().forEach((el, i) => {
      el.getClientRects = () => boxes[i]! as unknown as DOMRectList;
    });
  };
  const pointer = (type: string, x = 0, y = 0, init: object = {}) => {
    const at = { clientX: x, clientY: y, pointerType: 'mouse', buttons: 0, ...init };
    const e = new win.PointerEvent(type, { bubbles: true, cancelable: true, ...at });
    input.dispatchEvent(e as unknown as Event);
    return e;
  };
  /** Move the pointer, and run the frame after it. */
  const over = (x: number, y: number, init?: object) => {
    pointer('pointermove', x, y, init);
    frame();
  };
  ink.show(input, REFS, null);
  lay();
  return { ...all, ink, heard, frames, frame, boxes, lay, pointer, over, reads: () => reads };
}

describe('the pointer over the text', () => {
  test('a key clears both the hover and a pending move until the pointer moves again', () => {
    const { ink, over, pointer, heard, frames, frame, input } = hoverPage();
    over(145, 60);
    pointer('pointermove', 180, 60);
    expect(frames.size).toBe(1);
    ink.useCaret();
    ink.show(input, REFS, 1);
    frame();
    expect(heard).toEqual([0, null]);
    expect(frames.size).toBe(0);
    over(180, 60);
    expect(heard).toEqual([0, null, 1]);
  });

  test('reports a reference once, the next one, and null outside the marked text', () => {
    const { over, heard } = hoverPage();
    over(145, 60);
    over(150, 62);
    expect(heard).toEqual([0]);
    over(180, 60);
    expect(heard).toEqual([0, 1]);
    // Between the two marks, and after the last one.
    over(165, 60);
    expect(heard).toEqual([0, 1, null]);
    over(250, 60);
    expect(heard).toEqual([0, 1, null]);
    // The second line of the reference that wraps.
    over(105, 80);
    expect(heard).toEqual([0, 1, null, 1]);
    // Where that line has no mark, and a mark that the scroll hides.
    over(180, 80);
    over(135, 100);
    expect(heard).toEqual([0, 1, null, 1, null]);
  });

  test('gives the same index with marked parentheses, and none over a parenthesis', () => {
    const { ink, input, over, heard, doc } = hoverPage();
    input.focus();
    input.setSelectionRange(14, 14);
    ink.show(input, REFS, null);
    const pairs = [...doc.querySelectorAll<HTMLElement>('.xlsx-formula-ink-pair')];
    expect(pairs).toHaveLength(2);
    pairs.forEach((el, i) => {
      const box = rect({ left: 130 + i * 80, top: 50, width: 8, height: 20 });
      el.getClientRects = () => [box] as unknown as DOMRectList;
    });
    over(145, 60);
    over(180, 60);
    expect(heard).toEqual([0, 1]);
    over(133, 60);
    expect(heard).toEqual([0, 1, null]);
    over(145, 60);
    // The hover stays when the caret, and so the marked pair, moves.
    input.setSelectionRange(1, 1);
    ink.show(input, REFS, null);
    expect(heard).toEqual([0, 1, null, 0]);
  });

  test('gives the index in the list of the caller, not the index of the mark', () => {
    const { ink, input, over, heard, lay } = hoverPage();
    ink.show(input, [{ start: 9, end: 9, color: 0 }, ...REFS], null);
    lay();
    over(145, 60);
    expect(heard).toEqual([1]);
  });

  test('ends when the pointer leaves, when it is canceled, and when the field loses focus', () => {
    const { over, pointer, send, heard, frames } = hoverPage();
    for (const end of [
      () => pointer('pointerleave'),
      () => pointer('pointercancel'),
      () => send('blur'),
    ]) {
      heard.length = 0;
      over(145, 60);
      // A frame that waits for the last move must not bring the hover back.
      pointer('pointermove', 180, 60);
      end();
      expect(heard).toEqual([0, null]);
      expect(frames.size).toBe(0);
    }
  });

  test('ignores a touch, and a pointer with a button down', () => {
    const { over, heard, frames } = hoverPage();
    over(145, 60, { pointerType: 'touch' });
    over(145, 60, { buttons: 1 });
    expect(heard).toEqual([]);
    expect(frames.size).toBe(0);
    over(145, 60, { pointerType: 'pen' });
    over(150, 60, { buttons: 1 });
    expect(heard).toEqual([0, null]);
  });

  test('leaves the event, the selection, the focus, and the text to the field', () => {
    const { over, pointer, input, doc, heard, $ } = hoverPage();
    input.focus();
    input.setSelectionRange(6, 9);
    const before = [input.outerHTML, $()!.outerHTML];
    let bubbled = 0;
    doc.addEventListener('pointermove', () => (bubbled += 1));
    over(145, 60);
    expect(pointer('pointermove', 150, 60).defaultPrevented).toBe(false);
    expect(bubbled).toBe(2);
    expect(heard).toEqual([0]);
    expect(doc.activeElement).toBe(input);
    expect([input.selectionStart, input.selectionEnd]).toEqual([6, 9]);
    expect([input.outerHTML, $()!.outerHTML]).toEqual(before);
    expect(input.value).toBe(TEXT);
  });

  test('reads the layout once in a frame, and not at all with no pointer over the field', () => {
    const { pointer, frame, frames, reads, run, send } = hoverPage();
    run('resize');
    send('scroll');
    expect(frames.size).toBe(0);
    const before = reads();
    for (let x = 140; x < 160; x += 1) pointer('pointermove', x, 60);
    expect([frames.size, reads() - before]).toEqual([1, 0]);
    frame();
    expect([frames.size, reads() - before]).toEqual([0, 1]);
  });

  test('follows a scroll and a new size under a pointer at rest', () => {
    const { over, heard, boxes, frame, send, run } = hoverPage();
    over(145, 60);
    const [first, second] = [boxes[0]!, boxes[1]!];
    [boxes[0], boxes[1]] = [[], first];
    send('scroll');
    frame();
    expect(heard).toEqual([0, 1]);
    [boxes[0], boxes[1]] = [first, second];
    run('resize');
    frame();
    expect(heard).toEqual([0, 1, 0]);
  });

  test('stays when the caret moves, and ends when the text or the reference changes', () => {
    const { ink, input, over, heard, send, frame, lay } = hoverPage();
    over(145, 60);
    ink.show(input, REFS, 0);
    frame();
    expect(heard).toEqual([0]);
    // The same text with other references: index 0 is another one now.
    ink.show(input, REFS.slice(1), null);
    expect(heard).toEqual([0, null]);
    ink.show(input, REFS, null);
    lay();
    frame();
    expect(heard).toEqual([0, null, 0]);
    // The typed text ends it at once, and the new marks wait for a move of the pointer.
    input.value = `${TEXT}+1`;
    send('input');
    expect(heard).toEqual([0, null, 0, null]);
    ink.show(input, REFS, null);
    lay();
    frame();
    expect(heard).toHaveLength(4);
    over(145, 60);
    expect(heard).toEqual([0, null, 0, null, 0]);
    // A text that a script sets has no `input` event.
    input.value = TEXT;
    ink.show(input, REFS, null);
    expect(heard).toEqual([0, null, 0, null, 0, null]);
  });

  test('is null while the marks are unseen', () => {
    const { over, heard, input, run, frame } = hoverPage();
    over(145, 60);
    input.style.opacity = '0';
    run('mutation');
    frame();
    expect(heard).toEqual([0, null]);
    over(150, 60);
    expect(heard).toEqual([0, null]);
  });

  test('clear reports null once, cancels the frame, and removes every listener', () => {
    const { ink, over, pointer, heard, frames, $ } = hoverPage();
    over(145, 60);
    pointer('pointermove', 180, 60);
    ink.clear();
    ink.clear();
    expect(heard).toEqual([0, null]);
    expect(frames.size).toBe(0);
    over(145, 60);
    expect(heard).toEqual([0, null]);
    expect(frames.size).toBe(0);
    expect($()).toBeNull();
  });

  test('a removed field and another field end the hover', () => {
    const { ink, input, bar, doc, over, heard, frame, lay, pointer } = hoverPage();
    over(145, 60);
    pointer('pointermove', 180, 60);
    input.remove();
    frame();
    expect(heard).toEqual([0, null]);
    bar.append(input);
    ink.show(input, REFS, null);
    lay();
    over(145, 60);
    const cell = doc.createElement('textarea');
    cell.value = TEXT;
    bar.append(cell);
    ink.show(cell, REFS, null);
    expect(heard).toEqual([0, null, 0, null]);
    over(145, 60);
    expect(heard).toHaveLength(4);
  });

  test('a call of show or clear from the callback is safe', () => {
    const { ink: other, input, pointer, frame, lay, $ } = hoverPage();
    other.clear();
    const heard: (number | null)[] = [];
    const ink = new FormulaInk((index) => {
      heard.push(index);
      if (index === null) ink.show(input, REFS, null);
      else ink.clear();
    });
    inks.push(ink);
    ink.show(input, REFS, null);
    lay();
    pointer('pointermove', 145, 60);
    frame();
    expect(heard).toEqual([0, null]);
    expect($()).not.toBeNull();
  });

  test('an ink with no callback does not listen to the pointer', () => {
    const { ink, input } = page();
    const types: string[] = [];
    const add = input.addEventListener;
    input.addEventListener = (...args: Parameters<typeof add>) => (
      types.push(args[0]),
      add.apply(input, args)
    );
    ink.show(input, REFS, null);
    expect(types).toEqual(['scroll', 'input']);
  });
});

describe('the end', () => {
  test('clear removes the layer and every listener', () => {
    const { ink, input, win, $, observers } = page();
    const live = new Map<EventTarget, number>();
    for (const target of [input, win] as unknown as EventTarget[]) {
      live.set(target, 0);
      const { addEventListener: add, removeEventListener: remove } = target;
      const count = (by: number) => live.set(target, live.get(target)! + by);
      target.addEventListener = (...args) => (count(1), add.apply(target, args));
      target.removeEventListener = (...args) => (count(-1), remove.apply(target, args));
    }
    ink.show(input, REFS, null);
    expect([...live.values()].every((n) => n > 0)).toBe(true);
    ink.clear();
    ink.clear();
    expect([...live.values()]).toEqual([0, 0]);
    expect([...observers.values()].map((set) => set.size)).toEqual([0, 0]);
    expect($()).toBeNull();
  });

  test('another field takes the marks, and a removed field drops them', () => {
    const { ink, input, bar, doc, run, observers, $ } = page();
    ink.show(input, REFS, null);
    const cell = doc.createElement('textarea');
    cell.value = TEXT;
    bar.append(cell);
    ink.show(cell, REFS, null);
    expect(doc.querySelectorAll('.xlsx-formula-ink')).toHaveLength(1);
    expect(cell.nextElementSibling).toBe($());
    cell.remove();
    run('resize');
    expect($()).toBeNull();
    expect([...observers.values()].map((set) => set.size)).toEqual([0, 0]);
  });

  test('a layer that the host removed, or a field in another window, gets a new layer', () => {
    const { ink, input, bar, $, observers } = page();
    ink.show(input, REFS, null);
    bar.replaceChildren(input);
    ink.show(input, REFS, null);
    expect(input.nextElementSibling).toBe($());
    expect($()).not.toBeNull();
    const other = page();
    other.bar.replaceChildren(other.doc.adoptNode(input));
    ink.show(input, REFS, null);
    expect($()).toBeNull();
    expect(other.$()!.ownerDocument).toBe(other.doc);
    expect([...observers.values()].map((set) => set.size)).toEqual([0, 0]);
  });
});
