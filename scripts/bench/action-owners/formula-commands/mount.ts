// The editor of the adapter checks: the real root of each adapter with its menu bar, its formula
// bar, the grid, the sheet tabs and the status message. The DOM of the probe has no layout and no
// editing commands, so the mount gives the grid its size, and `insertText` types in the focused
// field as a browser does.

import { join } from 'node:path';
import type { XlsxEditorInstance } from '../../../../packages/core/src/editor/editor-instance.ts';
import { FONTS } from '../submenu/mount.ts';
import type { Host } from '../submenu/subjects.ts';
import { formulaBook } from './cases.ts';

export interface Mounted {
  editor(): XlsxEditorInstance | null;
  unmount(): void;
}

/** The size of the grid, in CSS pixels. */
const GRID = { clientWidth: 900, clientHeight: 400 } as const;

function stubLayout(): () => void {
  const undo = Object.entries(GRID).map(([key, size]) => {
    const own = Object.getOwnPropertyDescriptor(HTMLElement.prototype, key)!;
    Object.defineProperty(HTMLElement.prototype, key, {
      configurable: true,
      get(this: HTMLElement) {
        return this.classList.contains('xlsx-scroller') ? size : own.get!.call(this);
      },
    });
    return () => Object.defineProperty(HTMLElement.prototype, key, own);
  });
  return () => undo.forEach((run) => run());
}

/** Put `text` over the selection of `field`, past the value that an adapter tracks on it. */
export function insertText(field: HTMLTextAreaElement, text: string): void {
  const { value, selectionStart: from, selectionEnd: to } = field;
  Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, 'value')!.set!.call(
    field,
    value.slice(0, from) + text + value.slice(to)
  );
  field.setSelectionRange(from + text.length, from + text.length);
  field.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText' }));
}

function execCommand(command: string, _ui: boolean, text: string): boolean {
  const field = document.activeElement;
  if (command !== 'insertText' || !(field instanceof HTMLTextAreaElement) || field.readOnly)
    return false;
  insertText(field, text);
  return true;
}

async function mountReact(): Promise<Mounted> {
  const { createElement: h } = await import('react');
  const { render, cleanup } = await import('@testing-library/react');
  // The editor's own updates run outside `act`, as in a page.
  (globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = false;
  const { XlsxEditor } = await import('../../../../packages/react/src/index.ts');
  let editor: XlsxEditorInstance | null = null;
  const onReady = (e: XlsxEditorInstance) => (editor = e);
  const view = render(
    h(
      XlsxEditor.Root,
      { document: formulaBook(), fonts: FONTS, mode: 'edit', onReady },
      h(
        XlsxEditor.Viewport,
        { style: { height: 400 } },
        h(XlsxEditor.Menu),
        h(XlsxEditor.FormulaBar),
        h(XlsxEditor.Content),
        h(XlsxEditor.SheetTabs),
        h(XlsxEditor.StatusMessage)
      )
    )
  );
  return {
    editor: () => editor,
    unmount() {
      view.unmount();
      cleanup();
    },
  };
}

async function mountVue(): Promise<Mounted> {
  const { createApp, h } = await import('vue');
  // A path at run time: these sources take the JSX settings of their own package.
  const entry = join(import.meta.dir, '../../../../packages/vue/src/index.ts');
  const vue = (await import(entry)) as Record<string, import('vue').Component>;
  const book = formulaBook();
  let editor: XlsxEditorInstance | null = null;
  const onReady = (e: XlsxEditorInstance) => (editor = e);
  const host = document.createElement('div');
  document.body.append(host);
  const app = createApp({
    render: () =>
      h(vue.XlsxEditorRoot!, { document: book, fonts: FONTS, mode: 'edit', onReady }, () =>
        h(vue.XlsxEditorViewport!, { style: { height: '400px' } }, () => [
          h(vue.XlsxEditorMenu!),
          h(vue.FormulaBar!),
          h(vue.XlsxEditorContent!),
          h(vue.SheetTabs!),
          h(vue.StatusMessage!),
        ])
      ),
  });
  app.mount(host);
  return {
    editor: () => editor,
    unmount() {
      app.unmount();
      host.remove();
    },
  };
}

export async function mount(host: Host): Promise<Mounted> {
  const restore = stubLayout();
  Object.assign(document, { execCommand });
  const m = await (host === 'react' ? mountReact : mountVue)();
  return {
    ...m,
    unmount() {
      m.unmount();
      restore();
      Reflect.deleteProperty(document, 'execCommand');
    },
  };
}
