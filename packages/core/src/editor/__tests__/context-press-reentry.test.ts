// A secondary press asks for the grid context menu with the cells that it selected. Code of the
// host page can run inside the press: in the commit of the open cell edit, in a focus listener
// when the grid takes the keyboard, and in a `selectionChange` handler when the press returns.
// When that code shows another sheet or changes the selection, a menu command would act on
// cells other than those of the request: no request fires (`grid-context-menu.ts`).

import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { createXlsxEditor, runToolbarCommand, type XlsxEditorInstance } from '../index.ts';
import type { GridContextMenuRequest } from '../grid-context-menu.ts';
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

/** First (A1 = 1, B1 = 11) and Second (A1 = 3, B1 = 33), with headings, laid out. */
async function laidOut() {
  const win = new Window();
  const host = win.document.createElement('div') as unknown as HTMLElement;
  win.document.body.appendChild(host as never);
  const editor = createXlsxEditor({ fonts: FONTS, translate: (k) => k });
  editors.push(editor);
  editor.attach(host);
  await editor.load(
    buildXlsx({
      sheets: [
        { name: 'First', headings: true, rows: row(1, [c('A1', 1), c('B1', 11)]) },
        { name: 'Second', headings: true, rows: row(1, [c('A1', 3), c('B1', 33)]) },
      ],
    })
  );
  const scroller = host.querySelector('.xlsx-scroller') as HTMLElement;
  Object.defineProperty(scroller, 'clientWidth', { get: () => 800 });
  Object.defineProperty(scroller, 'clientHeight', { get: () => 400 });
  flushEditor(editor);
  const requests: GridContextMenuRequest[] = [];
  editor.on('contextMenu', (r) => requests.push(r));
  return { editor, win, host, scroller, requests };
}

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

/**
 * A secondary press on First!B1. `'menu'` sends only `contextmenu`. `'held'` sends the whole
 * press, and the host page cancels the default action of its `mousedown`, so the focus stays
 * where it was until the editor moves it. `'native'` lets that default action run first: the
 * browser moves the focus to the grid before `contextmenu`, as this test does by hand.
 * Returns whether the `contextmenu` event was cancelled.
 */
function secondaryPress(host: HTMLElement, how: 'menu' | 'held' | 'native'): boolean {
  const stage = host.querySelector('.xlsx-stage') as HTMLElement;
  const W = host.ownerDocument.defaultView as unknown as typeof globalThis;
  const at = cellPoint(host, 0, 1);
  const init = { bubbles: true, cancelable: true, clientX: at.x, clientY: at.y, button: 2 };
  if (how !== 'menu') {
    stage.dispatchEvent(new W.PointerEvent('pointerdown', { ...init, pointerType: 'mouse' }));
    const down = new W.MouseEvent('mousedown', init);
    if (how === 'held') down.preventDefault();
    stage.dispatchEvent(down);
    if (!down.defaultPrevented) (host.querySelector('.xlsx-scroller') as HTMLElement).focus();
  }
  const menu = new W.MouseEvent('contextmenu', init);
  stage.dispatchEvent(menu);
  return menu.defaultPrevented;
}

const B1 = { start: { row: 0, col: 1 }, end: { row: 0, col: 1 } };

/** What a listener does to the view, once. */
const CHANGES = {
  'shows another sheet': (e: XlsxEditorInstance) => expect(e.setActiveSheet(1)).toBe(true),
  'shows another sheet and selects B1 there': (e: XlsxEditorInstance) => {
    expect(e.setActiveSheet(1)).toBe(true);
    expect(e.select({ row: 0, col: 1 })).toBe(true);
  },
  'selects another cell on the same sheet': (e: XlsxEditorInstance) =>
    expect(e.select({ row: 0, col: 2 })).toBe(true),
  'selects another range on the same sheet': (e: XlsxEditorInstance) =>
    expect(e.select({ row: 0, col: 0 }, { row: 0, col: 1 })).toBe(true),
} as const;

describe('a focus listener that changes the view during a secondary press', () => {
  for (const how of ['menu', 'held'] as const)
    for (const type of ['focusout', 'blur', 'focusin', 'focus'] as const)
      for (const [name, change] of Object.entries(CHANGES))
        test(`${how} press, a ${type} listener that ${name}: no menu, and Clear acts on nothing`, async () => {
          const { editor, host, requests } = await laidOut();
          expect(editor.beginEdit('41').ok).toBe(true);
          let ran = 0;
          host.addEventListener(
            type,
            () => {
              if (ran++) return;
              change(editor);
            },
            true
          );
          // The browser's menu is cancelled too: its target would be just as stale.
          expect(secondaryPress(host, how)).toBe(true);
          expect(ran).toBeGreaterThan(0);
          expect(requests).toEqual([]);
          // Each sheet keeps its cells: only the commit of the press landed.
          expect(await saved(editor)).toEqual(['41', '11', '3', '33']);
        });

  for (const type of ['focusout', 'focusin'] as const)
    test(`a ${type} listener that selects the same cell again keeps the menu`, async () => {
      const { editor, host, requests } = await laidOut();
      expect(editor.beginEdit('41').ok).toBe(true);
      let ran = 0;
      host.addEventListener(
        type,
        () => {
          if (ran++) return;
          expect(editor.select({ row: 0, col: 1 })).toBe(true);
        },
        true
      );
      expect(secondaryPress(host, 'held')).toBe(true);
      expect(requests).toMatchObject([{ sheetIndex: 0, range: B1, kind: 'cells' }]);
      expect(runToolbarCommand(editor, 'clear.contents')).toEqual({ ok: true });
      expect(await saved(editor)).toEqual(['41', '', '3', '33']);
    });

  for (const how of ['menu', 'held', 'native'] as const)
    test(`${how} press with no listener: the menu names First!B1, and Clear clears it`, async () => {
      const { editor, win, host, requests } = await laidOut();
      expect(editor.beginEdit('41').ok).toBe(true);
      expect(secondaryPress(host, how)).toBe(true);
      expect(requests).toMatchObject([
        { sheetIndex: 0, range: B1, kind: 'cells', trigger: 'pointer' },
      ]);
      expect(win.document.activeElement?.className).toContain('xlsx-scroller');
      expect(runToolbarCommand(editor, 'clear.contents')).toEqual({ ok: true });
      expect(await saved(editor)).toEqual(['41', '', '3', '33']);
    });

  test('with no open cell edit, a press inside the selection keeps it and asks for the menu', async () => {
    const { editor, host, requests } = await laidOut();
    expect(editor.select({ row: 0, col: 0 }, { row: 0, col: 1 })).toBe(true);
    expect(secondaryPress(host, 'held')).toBe(true);
    expect(requests).toMatchObject([
      { sheetIndex: 0, range: { start: { row: 0, col: 0 }, end: { row: 0, col: 1 } } },
    ]);
  });
});

describe('the default focus action of the browser before contextmenu', () => {
  // The listener runs before the editor hears of the press, with the cell edit still open. The
  // press then acts on what the listener left; any request names the live selection.
  for (const type of ['focusout', 'blur', 'focusin', 'focus'] as const)
    for (const [name, change] of Object.entries(CHANGES))
      test(`a ${type} listener that ${name}: any request names the live selection`, async () => {
        const { editor, host, requests } = await laidOut();
        expect(editor.beginEdit('41').ok).toBe(true);
        let ran = 0;
        host.addEventListener(
          type,
          () => {
            if (ran++) return;
            change(editor);
          },
          true
        );
        secondaryPress(host, 'native');
        expect(ran).toBeGreaterThan(0);
        const s = editor.snapshot().selection!;
        for (const r of requests) expect([r.sheetIndex, r.range]).toEqual([s.sheetIndex, s.range]);
        expect(requests.length).toBeLessThanOrEqual(1);
      });
});

describe('editor handlers and commit code that change the view during a secondary press', () => {
  test('a selectionChange handler that shows another sheet: no menu', async () => {
    const { editor, host, requests } = await laidOut();
    expect(editor.beginEdit('41').ok).toBe(true);
    let ran = 0;
    editor.on('selectionChange', () => {
      if (ran++) return;
      expect(editor.setActiveSheet(1)).toBe(true);
    });
    expect(secondaryPress(host, 'held')).toBe(true);
    expect(ran).toBeGreaterThan(0);
    expect(requests).toEqual([]);
    expect(editor.snapshot()).toMatchObject({ activeSheet: 1, selectionRef: 'A1' });
    expect(await saved(editor)).toEqual(['41', '11', '3', '33']);
  });

  test('a selectionChange handler that selects another cell on the same sheet: no menu', async () => {
    const { editor, host, requests } = await laidOut();
    let ran = 0;
    editor.on('selectionChange', () => {
      if (ran++) return;
      expect(editor.select({ row: 0, col: 0 })).toBe(true);
    });
    expect(secondaryPress(host, 'held')).toBe(true);
    expect(requests).toEqual([]);
    expect(editor.snapshot()).toMatchObject({ activeSheet: 0, selectionRef: 'A1' });
  });

  test('a change handler of the commit that shows another sheet: no menu', async () => {
    const { editor, host, requests } = await laidOut();
    expect(editor.beginEdit('41').ok).toBe(true);
    let ran = 0;
    editor.on('change', () => {
      if (ran++) return;
      expect(editor.setActiveSheet(1)).toBe(true);
    });
    expect(secondaryPress(host, 'held')).toBe(true);
    expect(ran).toBeGreaterThan(0);
    expect(requests).toEqual([]);
    expect(runToolbarCommand(editor, 'clear.contents')).toEqual({ ok: true });
    // Only a command of the host page itself clears the cell that it selected.
    expect(await saved(editor)).toEqual(['41', '11', '', '33']);
  });

  const ENDS: [string, (e: XlsxEditorInstance) => void][] = [
    ['destroys the editor', (e) => e.destroy()],
    ['closes the workbook', (e) => e.close()],
    [
      'opens another workbook',
      (e) => void e.load(buildXlsx({ sheets: [{ name: 'Other', rows: row(1, [c('A1', 5)]) }] })),
    ],
  ];
  for (const [name, end] of ENDS)
    test(`a selectionChange handler that ${name}: no menu, and no error`, async () => {
      const { editor, host, requests } = await laidOut();
      const errors: unknown[] = [];
      const g = globalThis as { reportError?: (e: unknown) => void };
      const own = g.reportError;
      g.reportError = (e) => errors.push(e);
      try {
        let ran = 0;
        editor.on('selectionChange', () => {
          if (!ran++) end(editor);
        });
        expect(secondaryPress(host, 'held')).toBe(true);
        await Promise.resolve();
      } finally {
        g.reportError = own;
      }
      expect(errors).toEqual([]);
      expect(requests).toEqual([]);
    });

  test('handlers that only read hear the press first, then the menu opens', async () => {
    const { editor, host } = await laidOut();
    expect(editor.beginEdit('41').ok).toBe(true);
    const heard: string[] = [];
    editor.on('change', () => heard.push('change'));
    editor.on('selectionChange', (s) => heard.push(`selection ${s.selectionRef}`));
    editor.on('contextMenu', (r) => heard.push(`menu ${r.sheetIndex} ${r.range.start.col}`));
    expect(secondaryPress(host, 'held')).toBe(true);
    expect(heard).toEqual(['change', 'selection B1', 'menu 0 1']);
  });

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
  const LEFT: Record<keyof typeof CHANGES, [number, string]> = {
    'shows another sheet': [1, 'A1'],
    'shows another sheet and selects B1 there': [1, 'B1'],
    'selects another cell on the same sheet': [0, 'C1'],
    'selects another range on the same sheet': [0, 'A1:B1'],
  };
  for (const [name, change] of Object.entries(CHANGES))
    test(`code in the commit that ${name}: the commit is refused, and the press stops`, async () => {
      const { editor, win, host, requests } = await laidOut();
      expect(editor.beginEdit('41').ok).toBe(true);
      let ran = 0;
      inCommit(win, () => {
        ran++;
        change(editor);
      });
      // The press stops as for any refused commit: the editor leaves the browser its menu.
      expect(secondaryPress(host, 'held')).toBe(false);
      expect(ran).toBe(1);
      expect(requests).toEqual([]);
      // The view is what the code left: the press did not select First!B1 there.
      const s = editor.snapshot();
      expect(s.refusal?.code).toBe('stale-revision');
      expect([s.activeSheet, s.selectionRef]).toEqual(LEFT[name as keyof typeof CHANGES]);
      expect(await saved(editor)).toEqual(['41', '11', '3', '33']);
    });
});

describe('code that detaches the surface of a secondary press', () => {
  // The request names a point on the stage of the press. When code of the host page detaches
  // that surface, also to attach the editor again, the point is on no stage that the editor
  // shows: no request fires. The commands of the editor still work without a surface.
  const HOOKS = ['change', 'selectionChange', 'blur', 'focusout'] as const;
  // `keeps` the surface; `detaches` it; `reattaches` it to the same host; `moves` it to another one.
  const ACTIONS = ['keeps', 'detaches', 'reattaches', 'moves', 'moves, then shows Second'] as const;
  function act(editor: XlsxEditorInstance, host: HTMLElement, action: (typeof ACTIONS)[number]) {
    if (action === 'keeps') return;
    editor.detach();
    if (action === 'reattaches') editor.attach(host);
    if (action.startsWith('moves')) {
      const other = host.ownerDocument.createElement('div');
      host.ownerDocument.body.appendChild(other);
      editor.attach(other);
    }
    if (action === 'moves, then shows Second') expect(editor.setActiveSheet(1)).toBe(true);
  }
  for (const hook of HOOKS)
    for (const action of ACTIONS)
      test(`a ${hook} listener ${action}: the request needs the stage of the press`, async () => {
        const { editor, host, requests } = await laidOut();
        expect(editor.beginEdit('41').ok).toBe(true);
        let ran = 0;
        const once = () => {
          if (!ran++) act(editor, host, action);
        };
        if (hook === 'change' || hook === 'selectionChange') editor.on(hook, once);
        else host.addEventListener(hook, once, true);
        expect(secondaryPress(host, 'held')).toBe(true);
        expect(ran).toBeGreaterThan(0);
        if (action === 'keeps') {
          expect(requests).toMatchObject([{ sheetIndex: 0, range: B1, trigger: 'pointer' }]);
        } else {
          expect(requests).toEqual([]);
        }
        const second = action === 'moves, then shows Second';
        expect(editor.snapshot()).toMatchObject({
          activeSheet: second ? 1 : 0,
          selectionRef: second ? 'A1' : 'B1',
        });
        // A command of the host page acts on the live selection, with or without a surface.
        expect(editor.clearValues()).toEqual({ ok: true });
        expect(await saved(editor)).toEqual(
          second ? ['41', '11', '', '33'] : ['41', '', '3', '33']
        );
      });

  test('a detached editor still runs a toolbar command on its selection', async () => {
    const { editor, requests } = await laidOut();
    expect(editor.select({ row: 0, col: 1 })).toBe(true);
    editor.detach();
    expect(runToolbarCommand(editor, 'clear.contents')).toEqual({ ok: true });
    expect(requests).toEqual([]);
    expect(await saved(editor)).toEqual(['1', '', '3', '33']);
  });

  test('a press on the new surface after a reattach asks for the menu there', async () => {
    const { editor, host, requests } = await laidOut();
    editor.detach();
    editor.attach(host);
    const scroller = host.querySelector('.xlsx-scroller') as HTMLElement;
    Object.defineProperty(scroller, 'clientWidth', { get: () => 800 });
    Object.defineProperty(scroller, 'clientHeight', { get: () => 400 });
    flushEditor(editor);
    expect(secondaryPress(host, 'held')).toBe(true);
    expect(requests).toMatchObject([{ sheetIndex: 0, range: B1 }]);
  });
});
