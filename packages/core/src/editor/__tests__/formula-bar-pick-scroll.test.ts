// The first press on the grid that writes a reference from a formula bar field opens the cell
// edit (`formula-draft.ts`). With the edited cell out of the window, that opening keeps the
// scroll: the pressed cell and each cell of the drag stay under the pointer. Every other way to
// open an edit still shows its cell.
//
// The active cell is `x:selection/@activeCell` (`CT_Selection`, ECMA-376 Part 1, 18.3.1.78). The
// standard does not say how a window scrolls, so these tests hold the rule.

import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { bindFormulaField, createXlsxEditor, type XlsxEditorInstance } from '../index.ts';
import type { FontSource } from '../../layout/index.ts';
import { flushEditor } from './flush-editor.ts';

const fontsDir = join(
  dirname(Bun.resolveSync('@docx-editor.dev/fonts/package.json', import.meta.dir)),
  'assets'
);
const FONTS: FontSource[] = [
  {
    family: 'Carlito',
    bold: false,
    italic: false,
    bytes: new Uint8Array(readFileSync(join(fontsDir, 'Carlito-Regular.ttf'))),
    origin: 'substitute',
  },
];

let editors: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const e of editors) e.destroy();
  editors = [];
});

const FORMULA = '=SUMIF(B5:B24,"North",F5:F24)';
const ROWS = Array.from({ length: 80 }, (_, i) =>
  row(i + 1, [
    c(`B${i + 1}`, i % 2 ? 'North' : 'South'),
    c(`D${i + 1}`, i + 1),
    c(`F${i + 1}`, (i + 1) * 10),
  ])
).join('');
const WORKBOOK = buildXlsx({ sheets: [{ name: 'Hours', headings: true, rows: ROWS }] });
const D29 = { row: 28, col: 3 };

/** `execCommand('insertText')` as a browser runs it on the focused field. */
function typeAsBrowser(doc: Document): void {
  (doc as { execCommand: unknown }).execCommand = (command: string, _ui: boolean, text: string) => {
    const el = doc.activeElement as HTMLTextAreaElement;
    if (command !== 'insertText' || el.tagName !== 'TEXTAREA') return false;
    const { value, selectionStart: from, selectionEnd: to } = el;
    el.value = value.slice(0, from) + text + value.slice(to);
    el.setSelectionRange(from + text.length, from + text.length);
    const { InputEvent } = doc.defaultView as unknown as typeof globalThis;
    el.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText' }));
    return true;
  };
}

/**
 * The formula in D29 with `F5:F24` selected in the bar, and the sheet at its top, where the
 * window ends in row 25: D24 shows and D29 does not.
 */
async function mount(typing = true) {
  const window = new Window();
  const doc = window.document as unknown as Document;
  if (typing) typeAsBrowser(doc);
  const host = doc.createElement('div');
  const bar = doc.createElement('textarea');
  doc.body.append(host, bar);
  const editor = createXlsxEditor({ fonts: FONTS });
  editors.push(editor);
  editor.attach(host);
  const scroller = host.querySelector('.xlsx-scroller') as HTMLElement;
  Object.defineProperty(scroller, 'clientWidth', { get: () => 900 });
  Object.defineProperty(scroller, 'clientHeight', { get: () => 520 });
  await editor.load(WORKBOOK);
  flushEditor(editor);
  const show = () => {
    const s = editor.snapshot();
    const text = s.editText ?? s.activeCell?.content ?? '';
    if (bar.value !== text) bar.value = text;
  };
  editor.subscribe(show);
  bar.addEventListener('input', () => void editor.setEditText(bar.value));
  bindFormulaField(editor, null, bar);
  expect(editor.enterValue(FORMULA, D29).ok).toBe(true);
  editor.select(D29);
  flushEditor(editor);
  bar.focus();
  const from = FORMULA.indexOf('F5');
  bar.setSelectionRange(from, from + 'F5:F24'.length);
  const input = host.querySelector('.xlsx-cell-editor') as HTMLTextAreaElement;
  const stage = host.querySelector('.xlsx-stage') as HTMLElement;
  const m = { window, editor, host, bar, input, stage, scroller };
  scrollTo(m, 0);
  expect([shows(m, 24), shows(m, 29)]).toEqual([true, false]);
  expect(editor.snapshot().editing).toBe(false);
  return m;
}
type Mounted = Awaited<ReturnType<typeof mount>>;

function scrollTo(m: Pick<Mounted, 'window' | 'editor' | 'scroller'>, top: number): void {
  m.scroller.scrollTop = top;
  m.scroller.dispatchEvent(new m.window.Event('scroll') as unknown as Event);
  flushEditor(m.editor);
}

const headOf = (m: Pick<Mounted, 'host'>, line: number) =>
  m.host.querySelector<HTMLElement>(`.xlsx-row-heads [data-row="${line - 1}"]`);
const px = (v: string) => Number.parseFloat(v);

/** Whether the whole row `line` is in the window. */
function shows(m: Pick<Mounted, 'host' | 'scroller'>, line: number): boolean {
  const head = headOf(m, line);
  const heads = m.host.querySelector('.xlsx-row-heads') as HTMLElement;
  if (!head) return false;
  const end = px(heads.style.top) + px(head.style.top) + px(head.style.height);
  return end <= m.scroller.clientHeight;
}

/** The middle of a cell on the screen now. */
function at(m: Mounted, ref: string) {
  const [heads, lines] = ['.xlsx-column-heads', '.xlsx-row-heads'].map(
    (s) => m.host.querySelector(s) as HTMLElement
  );
  const col = heads!.querySelector(`[data-col="${ref.charCodeAt(0) - 65}"]`) as HTMLElement;
  const line = headOf(m, Number(ref.slice(1)))!;
  return {
    clientX: px(heads!.style.left) + px(col.style.left) + px(col.style.width) / 2,
    clientY: px(lines!.style.top) + px(line.style.top) + px(line.style.height) / 2,
  };
}

function pointer(m: Mounted, type: string, point: ReturnType<typeof at>, init = {}): void {
  const e = new m.window.PointerEvent(type, {
    bubbles: true,
    cancelable: true,
    pointerId: 1,
    pointerType: 'mouse',
    button: type === 'pointermove' ? -1 : 0,
    buttons: type === 'pointerup' ? 0 : 1,
    ...point,
    ...init,
  });
  m.stage.dispatchEvent(e as unknown as Event);
  // A frame can paint between two events of the pointer.
  flushEditor(m.editor);
}

const draft = (m: Mounted) => m.editor.snapshot().editText;
const picked = (range: string) => FORMULA.replace('F5:F24', range);

describe('the first pick from the formula bar, with the edited cell out of the window', () => {
  for (const typing of [true, false])
    test(`a drag selects the cells that it was over, ${typing ? 'with' : 'without'} the insert command`, async () => {
      const m = await mount(typing);
      // Both places are read before the press, as the user sees them.
      const [from, to] = [at(m, 'D5'), at(m, 'D24')];
      pointer(m, 'pointerdown', from);
      expect([m.editor.snapshot().editing, draft(m)]).toEqual([true, picked('D5')]);
      expect([m.scroller.scrollTop, at(m, 'D5')]).toEqual([0, from]);
      pointer(m, 'pointermove', to);
      pointer(m, 'pointerup', to);
      expect([draft(m), m.bar.value]).toEqual([picked('D5:D24'), picked('D5:D24')]);
      expect([m.scroller.scrollTop, at(m, 'D24')]).toEqual([0, to]);
      expect(m.editor.snapshot().selection?.active).toEqual(D29);
      // The commit takes the pick, and its move shows the next cell.
      expect(m.editor.commitEdit('down').ok).toBe(true);
      flushEditor(m.editor);
      expect(shows(m, 30)).toBe(true);
      m.editor.select(D29);
      expect(m.editor.snapshot().activeCell?.content).toBe(picked('D5:D24'));
    });

  test('a tap keeps the scroll too', async () => {
    const m = await mount();
    const [touch, place] = [{ pointerType: 'touch' }, at(m, 'D5')];
    pointer(m, 'pointerdown', place, touch);
    pointer(m, 'pointerup', place, touch);
    expect(draft(m)).toBe(picked('D5'));
    expect([m.scroller.scrollTop, at(m, 'D5')]).toEqual([0, place]);
  });

  test('a canceled drag puts the formula back and keeps the scroll', async () => {
    const m = await mount();
    pointer(m, 'pointerdown', at(m, 'D5'));
    pointer(m, 'pointercancel', at(m, 'D5'));
    expect([draft(m), m.scroller.scrollTop]).toEqual([FORMULA, 0]);
  });
});

describe('an edit that no pick opens still shows its cell', () => {
  for (const [name, open] of [
    ['typed text in the bar', (m: Mounted) => void m.editor.setEditText(`${FORMULA}+1`)],
    [
      'F4 in the bar',
      (m: Mounted) => {
        const e = new m.window.KeyboardEvent('keydown', { key: 'F4', bubbles: true });
        m.bar.dispatchEvent(e as unknown as Event);
      },
    ],
    ['beginEdit', (m: Mounted) => void m.editor.beginEdit()],
  ] as const)
    test(name, async () => {
      const m = await mount();
      open(m);
      flushEditor(m.editor);
      expect([m.editor.snapshot().editing, shows(m, 29)]).toEqual([true, true]);
    });
});
