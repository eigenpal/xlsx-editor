// The test-side rig of the clipboard checks, shared by the adapter probe (`probe.ts`, a global
// DOM in a child process) and the core checks (`core-cases.ts`, a DOM of their own). Every
// function takes its window from the node that it acts on (`ownerDocument.defaultView`), so it
// holds in either. Each clipboard event carries a fake data transfer: no real clipboard.

import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { flushEditor } from '../../../../packages/core/src/editor/create-editor.ts';
import { runToolbarCommand } from '../../../../packages/core/src/editor/toolbar-commands.ts';
import { CLIPBOARD_TYPE } from '../../../../packages/core/src/editor/clipboard.ts';
import type { XlsxEditorInstance } from '../../../../packages/core/src/editor/editor-instance.ts';
import type { FontSource } from '../../../../packages/core/src/layout/index.ts';

let font: Uint8Array | undefined;
/** The packaged substitute face, read as bytes, so no check fetches a font. */
export function substituteFonts(): FontSource[] {
  const pkg = Bun.resolveSync(
    '@docx-editor.dev/fonts/package.json',
    join(import.meta.dir, '../../../../packages/core/src')
  );
  font ??= new Uint8Array(readFileSync(join(dirname(pkg), 'assets/Carlito-Regular.ttf')));
  return [{ family: 'Carlito', bold: false, italic: false, bytes: font, origin: 'substitute' }];
}

const winOf = (node: Node) =>
  (node.ownerDocument ?? (node as Document)).defaultView as unknown as typeof globalThis;

/** The data of a fake clipboard event: what a listener set, and what a paste carries. */
export interface Transfer {
  readonly data: Map<string, string>;
}

export interface Fired {
  /** Whether a listener canceled the default action. */
  readonly taken: boolean;
  /** The text that a listener wrote, or null. */
  readonly text: string | null;
  /** Whether a listener wrote the private token. */
  readonly token: boolean;
  readonly transfer: Transfer;
}

/** Dispatch a clipboard event of `type` at `target`, with a fake data transfer. */
export function fire(
  type: 'copy' | 'cut' | 'paste',
  target: EventTarget & Node,
  carry: Record<string, string> = {}
): Fired {
  const W = winOf(target);
  const event = new W.Event(type, { bubbles: true, cancelable: true, composed: true });
  const data = new Map(Object.entries(carry));
  const written = new Set<string>();
  Object.defineProperty(event, 'clipboardData', {
    value: {
      setData: (k: string, v: string) => {
        written.add(k);
        data.set(k, v);
      },
      getData: (k: string) => data.get(k) ?? '',
      get types() {
        return [...data.keys()];
      },
    },
  });
  target.dispatchEvent(event);
  return {
    taken: event.defaultPrevented,
    text: written.has('text/plain') ? (data.get('text/plain') ?? null) : null,
    token: written.has(CLIPBOARD_TYPE),
    transfer: { data },
  };
}

/** The text and token that a grid copy or cut wrote, to carry into a paste. */
export const carried = (f: Fired): Record<string, string> => Object.fromEntries(f.transfer.data);

/** The middle of the cell at `row`, `col` of the painted window of `host`, from its headings. */
export function cellPoint(host: HTMLElement, rowIndex: number, col: number) {
  const colHead = host.querySelector<HTMLElement>(`.xlsx-column-heads [data-col="${col}"]`);
  const rowHead = host.querySelector<HTMLElement>(`.xlsx-row-heads [data-row="${rowIndex}"]`);
  const heads = host.querySelector<HTMLElement>('.xlsx-column-heads');
  const rows = host.querySelector<HTMLElement>('.xlsx-row-heads');
  if (!colHead || !rowHead || !heads || !rows) return null;
  const n = (v: string) => Number.parseFloat(v);
  return {
    x: n(heads.style.left) + n(colHead.style.left) + n(colHead.style.width) / 2,
    y: n(rows.style.top) + n(rowHead.style.top) + n(rowHead.style.height) / 2,
  };
}

/**
 * A secondary press on the cell at `row`, `col`: `pointerdown`, a `mousedown` whose default
 * action the page cancels (the focus stays until the editor moves it), then `contextmenu`, at
 * the stage. Returns null when the cell has no painted point, else whether the editor canceled
 * the browser's menu: it does once its handler took the press, before the request waits.
 */
export function secondaryPress(host: HTMLElement, rowIndex: number, col: number): boolean | null {
  const stage = host.querySelector<HTMLElement>('.xlsx-stage');
  const at = cellPoint(host, rowIndex, col);
  if (!stage || !at) return null;
  const W = winOf(stage);
  const init = { bubbles: true, cancelable: true, clientX: at.x, clientY: at.y, button: 2 };
  stage.dispatchEvent(new W.PointerEvent('pointerdown', { ...init, pointerType: 'mouse' }));
  const down = new W.MouseEvent('mousedown', init);
  down.preventDefault();
  stage.dispatchEvent(down);
  const menu = new W.MouseEvent('contextmenu', init);
  stage.dispatchEvent(menu);
  return menu.defaultPrevented;
}

/** A plain `pointerdown` at `target`, as a primary press. */
export function press(target: HTMLElement): void {
  const W = winOf(target);
  target.dispatchEvent(
    new W.PointerEvent('pointerdown', { bubbles: true, cancelable: true, button: 0 })
  );
}

/** The content of a cell, read by selecting it: call it last, as it moves the selection. */
export function cellContent(
  e: XlsxEditorInstance,
  sheet: number,
  rowIndex: number,
  col: number
): string | null {
  if (!e.setActiveSheet(sheet) || !e.select({ row: rowIndex, col })) return null;
  return e.snapshot().activeCell?.content ?? '';
}

/** Whether the dashed outline of a waiting copy or cut shows, after a paint. */
export function outline(e: XlsxEditorInstance, host: HTMLElement): boolean {
  flushEditor(e);
  return host.querySelectorAll('.xlsx-pending-edge').length > 0;
}

/**
 * Press Paste through the toolbar command (as the menu bar does) with a delayed read. Returns
 * the press result and `answer`, which completes the read with `text` and waits for the paste.
 */
export function delayedPaste(e: XlsxEditorInstance) {
  let give: (v: { text: string }) => void = () => {};
  const read = new Promise<{ text: string }>((resolve) => (give = resolve));
  const pressed = runToolbarCommand(e, 'edit.paste', undefined, { readClipboard: () => read });
  return {
    pressed: pressed.ok,
    async answer(text: string) {
      give({ text });
      await read;
      for (let i = 0; i < 3; i += 1) await Promise.resolve();
    },
  };
}

/** The refusal code that the editor shows, or null. */
export const refusalOf = (e: XlsxEditorInstance): string | null =>
  e.snapshot().refusal?.code ?? null;

export { flushEditor };
