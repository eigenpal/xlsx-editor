// The editor of the formula draft probe: the real root of each adapter with its formula bar, the
// grid and the status message. A check can remove the bar and mount it again.

import { join } from 'node:path';
import type { XlsxEditorInstance } from '../../../../packages/core/src/editor/editor-instance.ts';
import { substituteFonts } from '../clipboard/rig.ts';
import { draftBook } from './cases.ts';
import type { Host } from './subjects.ts';

export interface Mounted {
  readonly container: HTMLElement;
  editor(): XlsxEditorInstance | null;
  /** Mount or remove the formula bar. The editor stays. */
  show(bar: boolean): void;
  unmount(): void;
}
type Mode = 'edit' | 'view';

async function mountReact(mode: Mode): Promise<Mounted> {
  const { createElement: h } = await import('react');
  const { render, cleanup } = await import('@testing-library/react');
  // The editor's own updates run outside `act`, as in a page.
  (globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = false;
  const { XlsxEditor } = await import('../../../../packages/react/src/index.ts');
  const document = draftBook();
  const fonts = substituteFonts();
  let editor: XlsxEditorInstance | null = null;
  const onReady = (e: XlsxEditorInstance) => (editor = e);
  const tree = (bar: boolean) =>
    h(
      XlsxEditor.Root,
      { document, fonts, mode, onReady },
      h(
        XlsxEditor.Viewport,
        { style: { height: 400 } },
        bar ? h(XlsxEditor.FormulaBar) : null,
        h(XlsxEditor.Content),
        h(XlsxEditor.StatusMessage)
      )
    );
  const view = render(tree(true));
  return {
    container: view.container,
    editor: () => editor,
    show: (bar) => view.rerender(tree(bar)),
    unmount() {
      view.unmount();
      cleanup();
    },
  };
}

async function mountVue(mode: Mode): Promise<Mounted> {
  const { createApp, h, shallowRef } = await import('vue');
  // A path at run time: the Vue sources take the JSX settings of their own package.
  const entry = join(import.meta.dir, '../../../../packages/vue/src/index.ts');
  const vue = (await import(entry)) as Record<string, import('vue').Component>;
  const book = draftBook();
  const fonts = substituteFonts();
  let editor: XlsxEditorInstance | null = null;
  const onReady = (e: XlsxEditorInstance) => (editor = e);
  const shown = shallowRef(true);
  const container = document.createElement('div');
  document.body.append(container);
  const app = createApp({
    render: () =>
      h(vue.XlsxEditorRoot!, { document: book, fonts, mode, onReady }, () =>
        h(vue.XlsxEditorViewport!, { style: { height: '400px' } }, () => [
          shown.value ? h(vue.FormulaBar!) : null,
          h(vue.XlsxEditorContent!),
          h(vue.StatusMessage!),
        ])
      ),
  });
  app.mount(container);
  return {
    container,
    editor: () => editor,
    show: (bar) => void (shown.value = bar),
    unmount() {
      app.unmount();
      container.remove();
    },
  };
}

export const mount = (host: Host, mode: Mode): Promise<Mounted> =>
  (host === 'react' ? mountReact : mountVue)(mode);
