// A command that commits an open cell edit first gives the keyboard to the grid. The `focusin`
// listeners of the host page run when the outermost command returns, before the editor
// listeners hear (`command-boundary.ts`, `afterCommand`): a listener that selects another cell
// or shows another sheet acts after the command, which acted on the cells of the call.

import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { createXlsxEditor, type EditResult, type XlsxEditorInstance } from '../index.ts';
import type { FontSource } from '../../layout/index.ts';
import { editorCommand } from '../command-boundary.ts';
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

/** First (A1 = 12345, B1 = 11) and Second (A1 = 2, B1 = 22). */
const workbook = () =>
  buildXlsx({
    sheets: [
      { name: 'First', rows: row(1, [c('A1', 12345), c('B1', 11)]) },
      { name: 'Second', rows: row(1, [c('A1', 2), c('B1', 22)]) },
    ],
  });

let editors: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const e of editors) e.destroy();
  editors = [];
});

/** The first row of each sheet after a save and a reopen: First!A1, First!B1, Second!A1, B1. */
async function saved(editor: XlsxEditorInstance) {
  const bytes = editor.save();
  expect(bytes).not.toBeNull();
  const again = createXlsxEditor({ fonts: FONTS });
  editors.push(again);
  await again.load(bytes!);
  const cells: (string | undefined)[] = [];
  for (const sheet of [0, 1])
    for (const col of [0, 1]) {
      expect(again.setActiveSheet(sheet)).toBe(true);
      expect(again.select({ row: 0, col })).toBe(true);
      cells.push(again.snapshot().activeCell?.content);
    }
  return cells;
}

const COMMANDS: [string, (e: XlsxEditorInstance) => EditResult, (string | undefined)[]][] = [
  ['clearValues', (e) => e.clearValues(), ['', '11', '2', '22']],
  ['clearAll', (e) => e.clearAll(), ['', '11', '2', '22']],
  ['enterValue', (e) => e.enterValue('7'), ['7', '11', '2', '22']],
  ['paste', (e) => e.paste({ text: '7' }), ['7', '11', '2', '22']],
  ['deleteColumns', (e) => e.deleteColumns(), ['11', '', '2', '22']],
  ['undo', (e) => e.undo(), ['12345', '11', '2', '22']],
];

async function mounted() {
  const win = new Window();
  const host = win.document.createElement('div') as unknown as HTMLElement;
  win.document.body.appendChild(host as never);
  const editor = createXlsxEditor({ fonts: FONTS, translate: (k) => k });
  editors.push(editor);
  editor.attach(host);
  await editor.load(workbook());
  return { editor, win, host };
}

describe('the focus that a commit gives to the grid', () => {
  test('a cell edit that the same command opens after the commit keeps the keyboard', async () => {
    const { editor, win } = await mounted();
    expect(editor.beginEdit('41').ok).toBe(true);
    editorCommand(editor, () => {
      expect(editor.commitEdit('right').ok).toBe(true);
      expect(editor.beginEdit('5').ok).toBe(true);
    });
    expect(win.document.activeElement?.className).toContain('xlsx-cell-editor');
    expect(editor.snapshot()).toMatchObject({ editing: true, selectionRef: 'B1' });
  });

  test('a commit that a listener makes gives the grid the keyboard in its own round', async () => {
    const { editor, win, host } = await mounted();
    expect(editor.beginEdit('41').ok).toBe(true);
    const focused: string[] = [];
    host.addEventListener('focusin', (e) => focused.push((e.target as HTMLElement).className));
    let done = false;
    editor.subscribe(() => {
      if (done) return;
      done = true;
      expect(editor.commitEdit().ok).toBe(true);
    });
    expect(editor.setEditText('42').ok).toBe(true);
    expect(done).toBe(true);
    expect(focused.at(-1)).toContain('xlsx-scroller');
    expect(win.document.activeElement?.className).toContain('xlsx-scroller');
  });
});

describe('a focusin listener of the host page during a command that commits a cell edit', () => {
  for (const [name, run, cells] of COMMANDS)
    for (const change of ['another cell', 'another sheet'] as const)
      test(`${name}: acts on the cell of the call, and the listener selects ${change} after it`, async () => {
        const win = new Window();
        const host = win.document.createElement('div') as unknown as HTMLElement;
        win.document.body.appendChild(host as never);
        const editor = createXlsxEditor({ fonts: FONTS, translate: (k) => k });
        editors.push(editor);
        editor.attach(host);
        await editor.load(workbook());
        expect(editor.beginEdit('41').ok).toBe(true);
        const heard: unknown[] = [];
        host.addEventListener('focusin', () => {
          if (heard.length) return;
          const s = editor.snapshot();
          heard.push([s.activeSheet, s.selectionRef, s.editing]);
          if (change === 'another sheet') expect(editor.setActiveSheet(1)).toBe(true);
          expect(editor.select({ row: 0, col: 1 })).toBe(true);
        });
        expect(run(editor)).toMatchObject({ ok: true });
        // The listener ran once, when the command returned, with the grid's keyboard.
        expect(heard).toEqual([[0, 'A1', false]]);
        expect(win.document.activeElement?.className).toContain('xlsx-scroller');
        expect(editor.snapshot()).toMatchObject({
          activeSheet: change === 'another sheet' ? 1 : 0,
          selectionRef: 'B1',
        });
        expect(await saved(editor)).toEqual(cells);
      });
});

describe('the cell editor that a command closes', () => {
  test('hides only when the command returns, and a later edit of the command keeps it', async () => {
    const { editor, win } = await mounted();
    expect(editor.beginEdit('41').ok).toBe(true);
    const input = win.document.querySelector('.xlsx-cell-editor') as unknown as HTMLElement;
    const seen: unknown[] = [];
    editorCommand(editor, () => {
      expect(editor.clearValues().ok).toBe(true);
      // An input with the keyboard that hides fires blur and focusout: not in the command.
      seen.push([input.hidden, win.document.activeElement === (input as never)]);
    });
    expect(seen).toEqual([[false, true]]);
    expect(input.hidden).toBe(true);
    expect(win.document.activeElement?.className).toContain('xlsx-scroller');
    expect(editor.beginEdit('41').ok).toBe(true);
    editorCommand(editor, () => {
      expect(editor.clearValues().ok).toBe(true);
      expect(editor.beginEdit('9').ok).toBe(true);
    });
    expect(input.hidden).toBe(false);
    expect(editor.snapshot()).toMatchObject({ editing: true, editText: '9' });
    expect(win.document.activeElement === (input as never)).toBe(true);
  });

  test('a focusout listener that opens a new edit after the command keeps it shown', async () => {
    const { editor, win, host } = await mounted();
    expect(editor.beginEdit('41').ok).toBe(true);
    const input = win.document.querySelector('.xlsx-cell-editor') as unknown as HTMLElement;
    let done = false;
    host.addEventListener(
      'focusout',
      () => {
        if (done) return;
        done = true;
        expect(editor.select({ row: 0, col: 1 })).toBe(true);
        expect(editor.beginEdit('9').ok).toBe(true);
      },
      true
    );
    expect(editor.clearValues().ok).toBe(true);
    expect(done).toBe(true);
    expect(input.hidden).toBe(false);
    expect(editor.snapshot()).toMatchObject({ editing: true, editText: '9', selectionRef: 'B1' });
    editor.cancelEdit();
    expect(await saved(editor)).toEqual(['', '11', '2', '22']);
  });
});

describe('code of the host page that runs inside the commit of a command', () => {
  /** Code that runs when the commit clears the input, as a DOM listener in the commit would. */
  function inCommit(win: Window, run: () => void) {
    const input = win.document.querySelector('.xlsx-cell-editor') as unknown as HTMLTextAreaElement;
    const own = Object.getOwnPropertyDescriptor(Object.getPrototypeOf(input), 'value')!;
    let done = false;
    Object.defineProperty(input, 'value', {
      configurable: true,
      get: () => own.get!.call(input),
      set: (v: string) => {
        own.set!.call(input, v);
        if (v !== '' || done) return;
        done = true;
        run();
      },
    });
  }
  const CHANGES: [string, (e: XlsxEditorInstance) => void][] = [
    ['selects another cell', (e) => expect(e.select({ row: 0, col: 1 })).toBe(true)],
    ['shows another sheet', (e) => expect(e.setActiveSheet(1)).toBe(true)],
    ['opens a new edit', (e) => expect(e.beginEdit('9').ok).toBe(true)],
  ];
  for (const [name, change] of CHANGES)
    for (const [command, run] of COMMANDS.filter(([n]) => n !== 'undo'))
      test(`${command}: code that ${name} refuses the command, and the commit stays`, async () => {
        const { editor, win } = await mounted();
        expect(editor.beginEdit('41').ok).toBe(true);
        inCommit(win, () => change(editor));
        expect(run(editor)).toEqual({ ok: false, refusal: { code: 'stale-revision' } });
        if (name === 'opens a new edit') {
          expect(editor.snapshot()).toMatchObject({ editing: true, editText: '9' });
          editor.cancelEdit();
        }
        expect(await saved(editor)).toEqual(['41', '11', '2', '22']);
      });
});

describe('a press on the grid while a focus listener of the host page moves the view', () => {
  /** First (A1 = 12345, B1 = 11) and Second (A1 = 2, B1 = 22), with headings, laid out. */
  async function laidOut() {
    const { editor, win, host } = await mounted();
    await editor.load(
      buildXlsx({
        sheets: [
          { name: 'First', headings: true, rows: row(1, [c('A1', 12345), c('B1', 11)]) },
          { name: 'Second', headings: true, rows: row(1, [c('A1', 2), c('B1', 22)]) },
        ],
      })
    );
    const scroller = host.querySelector('.xlsx-scroller') as HTMLElement;
    Object.defineProperty(scroller, 'clientWidth', { get: () => 800 });
    Object.defineProperty(scroller, 'clientHeight', { get: () => 400 });
    flushEditor(editor);
    return { editor, win, host };
  }
  /** The middle of the cell at `row`, `col` of the painted window. */
  function cellPoint(host: HTMLElement, rowIndex: number, col: number) {
    const colHead = host.querySelector(`.xlsx-column-heads [data-col="${col}"]`) as HTMLElement;
    const rowHead = host.querySelector(`.xlsx-row-heads [data-row="${rowIndex}"]`) as HTMLElement;
    const heads = host.querySelector('.xlsx-column-heads') as HTMLElement;
    const rows = host.querySelector('.xlsx-row-heads') as HTMLElement;
    const n = (v: string) => Number.parseFloat(v);
    return {
      x: n(heads.style.left) + n(colHead.style.left) + n(colHead.style.width) / 2,
      y: n(rows.style.top) + n(rowHead.style.top) + n(rowHead.style.height) / 2,
    };
  }
  function press(host: HTMLElement, kind: 'click' | 'add' | 'context') {
    const stage = host.querySelector('.xlsx-stage') as HTMLElement;
    const W = host.ownerDocument.defaultView as unknown as typeof globalThis;
    const at = cellPoint(host, 0, 2);
    const init = { bubbles: true, cancelable: true, clientX: at.x, clientY: at.y };
    if (kind === 'context') {
      stage.dispatchEvent(new W.MouseEvent('contextmenu', { ...init, button: 2 }));
      return;
    }
    const mods = { ctrlKey: kind === 'add' };
    const pointer = { ...init, ...mods, button: 0, pointerId: 1, pointerType: 'mouse' };
    stage.dispatchEvent(new W.PointerEvent('pointerdown', pointer));
    stage.dispatchEvent(new W.PointerEvent('pointerup', pointer));
  }

  const PRESSED = { click: 'C1', add: 'A1 C1', context: 'C1' };
  for (const kind of ['click', 'add', 'context'] as const)
    for (const type of ['focusout', 'blur', 'focusin'] as const)
      test(`a ${kind} selects First!${PRESSED[kind]}, and a ${type} listener acts after it`, async () => {
        const { editor, host } = await laidOut();
        const requests: unknown[] = [];
        editor.on('contextMenu', (r) => requests.push([r.sheetIndex, r.range]));
        expect(editor.beginEdit('41').ok).toBe(true);
        let seen: unknown = null;
        const listen = () => {
          if (seen) return;
          const s = editor.snapshot();
          seen = [s.activeSheet, s.selection?.sheetIndex, s.selectionRef, s.editing];
          expect(editor.setActiveSheet(1)).toBe(true);
          expect(editor.select({ row: 0, col: 1 })).toBe(true);
        };
        host.addEventListener(type, listen, true);
        press(host, kind);
        host.removeEventListener(type, listen, true);
        // The press completed on First, and the listener then showed Second!B1.
        expect(seen).toEqual([0, 0, PRESSED[kind], false]);
        const s = editor.snapshot();
        expect([s.activeSheet, s.selection?.sheetIndex, s.selectionRef]).toEqual([1, 1, 'B1']);
        // The menu would name First!C1 while a command of it acts on Second!B1: none opens
        // (`context-press-reentry.test.ts`).
        if (kind === 'context') expect(requests).toEqual([]);
        expect(await saved(editor)).toEqual(['41', '11', '2', '22']);
      });

  test('with no listener, a press selects on First and gives the grid the keyboard', async () => {
    const { editor, win, host } = await laidOut();
    expect(editor.beginEdit('41').ok).toBe(true);
    press(host, 'add');
    const s = editor.snapshot();
    expect([s.activeSheet, s.selection?.sheetIndex, s.selectionRef]).toEqual([0, 0, 'A1 C1']);
    expect(win.document.activeElement?.className).toContain('xlsx-scroller');
  });
});
