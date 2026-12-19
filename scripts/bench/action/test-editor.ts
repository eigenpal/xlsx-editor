// A headless editor for the probe tests of this folder, with the set-up of the edit bench
// (`scripts/bench/edit-bench.ts`, class `Harness`): one happy-dom `Window` for each editor, the
// packaged substitute font, a 1,400 by 800 scroller, and a render after each step, as the browser
// renders on its next frame (`flushEditor`). The editor finds its window from the node that it
// owns (AGENTS.md, "Host window"). Test-side only.

import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import { createXlsxEditor, flushEditor } from '../../../packages/core/src/editor/create-editor.ts';

type Editor = ReturnType<typeof createXlsxEditor>;

/** The packaged substitute font of the tests, as bytes, so no open fetches a font. */
export function substituteFont() {
  const pkg = Bun.resolveSync(
    '@docx-editor.dev/fonts/package.json',
    join(import.meta.dir, '../../../packages/core/src')
  );
  const bytes = new Uint8Array(readFileSync(join(dirname(pkg), 'assets/Carlito-Regular.ttf')));
  return [{ family: 'Carlito', bold: false, italic: false, bytes, origin: 'substitute' as const }];
}

/** An editor in a happy-dom window. `close` releases both. */
export class TestEditor {
  readonly win = new Window();
  readonly host: HTMLElement;
  readonly editor: Editor;

  constructor() {
    const doc = this.win.document as unknown as Document;
    this.host = doc.createElement('div');
    doc.body.append(this.host);
    this.editor = createXlsxEditor({ fonts: substituteFont() });
    this.editor.attach(this.host);
    const scroller = this.scroller;
    Object.defineProperty(scroller, 'clientWidth', { get: () => 1400 });
    Object.defineProperty(scroller, 'clientHeight', { get: () => 800 });
  }

  get scroller(): HTMLElement {
    return this.host.querySelector('.xlsx-scroller') as HTMLElement;
  }

  get input(): HTMLTextAreaElement {
    return this.host.querySelector('.xlsx-cell-editor') as HTMLTextAreaElement;
  }

  /** Opens `bytes` and renders the first sheet. Throws when the workbook does not open. */
  async open(bytes: Uint8Array): Promise<void> {
    await this.editor.load(new Uint8Array(0));
    const opened = await this.editor.load(bytes);
    if (opened.status !== 'ready')
      throw new Error(`the workbook did not open: ${opened.failure?.code}`);
    this.paint();
  }

  key(target: EventTarget, key: string): void {
    const KeyboardEvent = this.win.KeyboardEvent as unknown as typeof globalThis.KeyboardEvent;
    target.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true }));
  }

  /** Types `value` into cell (`row`, `col`) and commits it with Enter, as the edit bench does. */
  commit(row: number, col: number, value: string): void {
    this.editor.select({ row, col });
    this.key(this.scroller, value[0]!);
    const input = this.input;
    input.value = value;
    input.dispatchEvent(new this.win.Event('input', { bubbles: true }) as unknown as Event);
    this.key(input, 'Enter');
  }

  /** The shown content of a cell, read through the editor snapshot. */
  content(row: number, col: number): string | undefined {
    this.editor.select({ row, col });
    return this.editor.snapshot().activeCell?.content;
  }

  paint(): void {
    flushEditor(this.editor);
  }

  close(): void {
    this.editor.destroy();
    void this.win.happyDOM.close();
  }
}
