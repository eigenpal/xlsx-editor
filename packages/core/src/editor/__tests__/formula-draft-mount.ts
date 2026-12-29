// The happy-dom window of the formula draft tests (`formula-draft.test.ts` and
// `formula-draft-history.test.ts`): an editor with a formula bar field, and the presses, the keys,
// and the typing on them.

import { expect } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import { buildXlsx, c, row, type FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import { bindFormulaField, createXlsxEditor, type XlsxEditorInstance } from '../index.ts';
import type { FontSource } from '../../layout/index.ts';
import type { EditorTranslate } from '../cell-input.ts';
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

const editors: XlsxEditorInstance[] = [];
/** Each test file calls this after each test: a hook here would belong to one file only. */
export function destroyEditors(): void {
  for (const e of editors.splice(0)) e.destroy();
}

export const SHEET: FixtureSheet = {
  name: 'Costs',
  headings: true,
  rows: Array.from({ length: 6 }, (_, i) =>
    row(i + 1, [c(`B${i + 1}`, i + 1), c(`C${i + 1}`, (i + 1) * 10)])
  ).join(''),
};
export const OTHER: FixtureSheet = { name: 'Other', headings: true, rows: row(1, [c('A1', 1)]) };

/** Put `text` over the selection of `el`, and the caret after it. */
export function insert(el: HTMLTextAreaElement, text: string): void {
  const { value, selectionStart: from, selectionEnd: to } = el;
  el.value = value.slice(0, from) + text + value.slice(to);
  el.setSelectionRange(from + text.length, from + text.length);
}

/** `execCommand('insertText')` as a browser runs it on the focused field. */
export function typeAsBrowser(doc: Document): void {
  (doc as { execCommand: unknown }).execCommand = (command: string, _ui: boolean, text: string) => {
    const el = doc.activeElement as HTMLTextAreaElement;
    if (command !== 'insertText' || el.tagName !== 'TEXTAREA') return false;
    insert(el, text);
    const win = doc.defaultView as unknown as typeof globalThis;
    el.dispatchEvent(new win.InputEvent('input', { bubbles: true, inputType: 'insertText' }));
    return true;
  };
}

export interface Options {
  readonly sheets?: readonly FixtureSheet[];
  readonly definedNames?: string;
  readonly typing?: boolean;
  readonly doc?: Document;
  readonly translate?: EditorTranslate;
  /** The element of the page that holds the grid and the bar, in place of the body. */
  readonly page?: HTMLElement;
}

export async function mount({
  sheets = [SHEET, OTHER],
  definedNames = '',
  typing = true,
  page,
  translate,
  doc: given = page?.ownerDocument,
}: Options = {}) {
  const doc = given ?? (new Window().document as unknown as Document);
  if (typing) typeAsBrowser(doc);
  const host = doc.createElement('div');
  const bar = doc.createElement('textarea');
  (page ?? doc.body).append(host, bar);
  const editor = createXlsxEditor({ fonts: FONTS, ...(translate && { translate }) });
  editors.push(editor);
  editor.attach(host);
  const scroller = host.querySelector('.xlsx-scroller') as HTMLElement;
  Object.defineProperty(scroller, 'clientWidth', { get: () => 900, configurable: true });
  Object.defineProperty(scroller, 'clientHeight', { get: () => 400, configurable: true });
  await editor.load(buildXlsx({ sheets, definedNames }));
  flushEditor(editor);
  // The bar shows the snapshot and types through `setEditText`, as an adapter does.
  const show = () => {
    const s = editor.snapshot();
    const text = s.editText ?? s.activeCell?.content ?? '';
    if (bar.value !== text) bar.value = text;
  };
  show();
  editor.subscribe(show);
  bar.addEventListener('input', () => void editor.setEditText(bar.value));
  bindFormulaField(editor, null, bar);
  const input = host.querySelector('.xlsx-cell-editor') as HTMLTextAreaElement;
  const stage = host.querySelector('.xlsx-stage') as HTMLElement;
  return { editor, doc, host, bar, input, stage, scroller };
}
export type Mounted = Awaited<ReturnType<typeof mount>>;

export const win = (el: Element) => el.ownerDocument.defaultView as unknown as typeof globalThis;

/** The middle of a cell, from the painted headings. */
export function at(m: Mounted, ref: string) {
  const col = ref.charCodeAt(0) - 65;
  const line = Number(ref.slice(1)) - 1;
  const n = (v: string) => Number.parseFloat(v);
  const heads = m.host.querySelector('.xlsx-column-heads') as HTMLElement;
  const lines = m.host.querySelector('.xlsx-row-heads') as HTMLElement;
  const colHead = heads.querySelector(`[data-col="${col}"]`) as HTMLElement;
  const rowHead = lines.querySelector(`[data-row="${line}"]`) as HTMLElement;
  return {
    clientX: n(heads.style.left) + n(colHead.style.left) + n(colHead.style.width) / 2,
    clientY: n(lines.style.top) + n(rowHead.style.top) + n(rowHead.style.height) / 2,
  };
}

export function pointer(
  m: Mounted,
  type: string,
  ref: string,
  init: PointerEventInit = {}
): PointerEvent {
  const e = new (win(m.stage).PointerEvent)(type, {
    bubbles: true,
    cancelable: true,
    pointerId: 1,
    pointerType: 'mouse',
    button: type === 'pointermove' ? -1 : 0,
    ...at(m, ref),
    ...init,
  });
  m.stage.dispatchEvent(e);
  return e;
}
export const press = (m: Mounted, ref: string, init: PointerEventInit = {}) =>
  pointer(m, 'pointerdown', ref, { buttons: 1, ...init });
export const drag = (m: Mounted, ref: string, init: PointerEventInit = {}) =>
  pointer(m, 'pointermove', ref, { buttons: 1, ...init });
export const release = (m: Mounted, ref: string, init: PointerEventInit = {}) =>
  pointer(m, 'pointerup', ref, init);
export const click = (m: Mounted, ref: string, init: PointerEventInit = {}) => {
  press(m, ref, init);
  release(m, ref, init);
};
/** A click on the heading of the column or the row of `ref`, or on the corner of the sheet. */
export const clickHeading = (
  m: Mounted,
  on: 'column' | 'row' | 'corner',
  ref: string,
  init: PointerEventInit = {}
) => {
  const place = {
    ...at(m, ref),
    ...(on === 'row' ? {} : { clientY: 2 }),
    ...(on === 'column' ? {} : { clientX: 2 }),
  };
  click(m, ref, { ...place, ...init });
};
export const hover = (m: Mounted, ref: string) => pointer(m, 'pointermove', ref, { buttons: 0 });

export function key(el: Element, k: string, init: KeyboardEventInit = {}): KeyboardEvent {
  const e = new (win(el).KeyboardEvent)('keydown', {
    key: k,
    bubbles: true,
    cancelable: true,
    ...init,
  });
  el.dispatchEvent(e);
  return e;
}

/** Type `text` at the caret of `field`, one input event for each character. */
export function type(field: HTMLTextAreaElement, text: string, inputType = 'insertText'): void {
  for (const ch of text) {
    insert(field, ch);
    field.dispatchEvent(new (win(field).InputEvent)('input', { bubbles: true, inputType }));
  }
}

export const active = (m: Mounted) => m.editor.snapshot().selection?.active;
export const draft = (m: Mounted) => m.editor.snapshot().editText;
export const caret = (f: HTMLTextAreaElement) => [f.selectionStart, f.selectionEnd];
export const outlines = (m: Mounted) => m.host.querySelectorAll('.xlsx-formula-outline').length;
export const hovers = (m: Mounted) =>
  m.host.querySelectorAll('.xlsx-formula-outline--hover').length;
export const options = (m: Mounted) => [...m.doc.querySelectorAll('[role="option"]')];
export const chosen = (m: Mounted) =>
  m.doc.querySelector('[role="option"][aria-selected="true"] .xlsx-formula-menu-name')?.textContent;
export const revision = (m: Mounted) => m.editor.snapshot().revision;
export const content = (m: Mounted, ref: string) => {
  m.editor.selectReference(ref);
  return m.editor.snapshot().activeCell?.content;
};

export const D1 = { row: 0, col: 3 };

/** Open a draft in the cell editor or in the bar over D1, with the keyboard in that field. */
export async function open(where: 'cell' | 'bar', text: string, options: Options = {}) {
  const m = await mount(options);
  m.editor.select(D1);
  flushEditor(m.editor);
  const field = where === 'cell' ? m.input : m.bar;
  if (where === 'cell') m.editor.beginEdit('', 'enter');
  else {
    m.bar.focus();
    m.bar.setSelectionRange(0, m.bar.value.length);
  }
  type(field, text);
  flushEditor(m.editor);
  expect(m.doc.activeElement).toBe(field);
  return { ...m, field };
}
