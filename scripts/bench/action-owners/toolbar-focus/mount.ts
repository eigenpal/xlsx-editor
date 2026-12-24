// The editor of the toolbar focus probe: the real root of each adapter with its toolbar and the
// grid, and for the `menubar` layout its menu bar too. The DOM of the probe has no layout, so the
// mount gives the boxes that the bar measures: a `panel` bar holds no group, and all of them are in
// the "More" panel; the other layouts hold them all.

import type { XlsxEditorInstance } from '../../../../packages/core/src/editor/editor-instance.ts';
import { join } from 'node:path';
import { FONTS } from '../submenu/mount.ts';
import type { Host } from '../submenu/subjects.ts';
import { focusBook, type Layout } from './cases.ts';

export interface MountOptions {
  readonly mode: 'edit' | 'view';
  readonly layout: Layout;
}
export interface Mounted {
  editor(): XlsxEditorInstance | null;
  /** Remove the toolbar and the menu bar. The editor stays. */
  removeBar(): Promise<void>;
  unmount(): void;
}

const WIDTHS: Readonly<Record<Layout, number>> = {
  bar: 5000,
  dialogButton: 5000,
  menubar: 5000,
  panel: 100,
};

/** Give the bar its width, and each group ten pixels for each letter of its name. */
function stubLayout(layout: Layout): () => void {
  const rect = Element.prototype.getBoundingClientRect;
  const width = Object.getOwnPropertyDescriptor(HTMLElement.prototype, 'clientWidth')!;
  Element.prototype.getBoundingClientRect = function (this: HTMLElement) {
    if (!this.dataset?.group) return rect.call(this);
    const w = (this.getAttribute('aria-label') ?? '').length * 10;
    return { x: 0, y: 0, top: 0, left: 0, right: w, bottom: 0, width: w, height: 0 } as DOMRect;
  };
  Object.defineProperty(HTMLElement.prototype, 'clientWidth', {
    configurable: true,
    get(this: HTMLElement) {
      return this.classList.contains('xlsx-toolbar') ? WIDTHS[layout] : width.get!.call(this);
    },
  });
  return () => {
    Element.prototype.getBoundingClientRect = rect;
    Object.defineProperty(HTMLElement.prototype, 'clientWidth', width);
  };
}

/** Without the number format list, the bar shows the opener of the dialog as a button. */
const hiddenOf = (layout: Layout) => (layout === 'dialogButton' ? ['number.format' as const] : []);

async function mountReact({ mode, layout }: MountOptions): Promise<Mounted> {
  const { createElement: h } = await import('react');
  const { render, cleanup } = await import('@testing-library/react');
  // The editor's own updates run outside `act`, as in a page.
  (globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = false;
  const { XlsxEditor } = await import('../../../../packages/react/src/index.ts');
  const { Toolbar } = XlsxEditor;
  const document = focusBook();
  let editor: XlsxEditorInstance | null = null;
  const onReady = (e: XlsxEditorInstance) => (editor = e);
  // A zoom command: the toolbar of a host can hold one, and it is enabled in view mode.
  const zoom = h(
    Toolbar.Group,
    { id: 'zoom', label: 'Zoom' },
    h(Toolbar.Slot, { slotId: 'view.zoomIn' })
  );
  const tree = (bar: boolean) =>
    h(
      XlsxEditor.Root,
      { document, fonts: FONTS, mode, onReady },
      h(
        XlsxEditor.Viewport,
        { style: { height: 400 } },
        bar && layout === 'menubar' ? h(XlsxEditor.Menu) : null,
        bar ? h(Toolbar, { hidden: hiddenOf(layout) }, zoom) : null,
        h(XlsxEditor.Content),
        h(XlsxEditor.StatusMessage)
      )
    );
  const view = render(tree(true));
  return {
    editor: () => editor,
    async removeBar() {
      view.rerender(tree(false));
      await Bun.sleep(20);
    },
    unmount() {
      view.unmount();
      cleanup();
    },
  };
}

async function mountVue({ mode, layout }: MountOptions): Promise<Mounted> {
  const { createApp, h, nextTick, shallowRef } = await import('vue');
  type Part = import('vue').Component;
  // A path at run time: these sources take the JSX settings of their own package.
  const entry = join(import.meta.dir, '../../../../packages/vue/src/index.ts');
  const vue = (await import(entry)) as Record<string, Part>;
  const book = focusBook();
  let editor: XlsxEditorInstance | null = null;
  const bar = shallowRef(true);
  const host = document.createElement('div');
  document.body.append(host);
  const zoom = () =>
    h(vue.XlsxEditorToolbarGroup!, { id: 'zoom', label: 'Zoom' }, () =>
      h(vue.XlsxEditorToolbarSlot!, { slotId: 'view.zoomIn' })
    );
  const app = createApp({
    render: () =>
      h(
        vue.XlsxEditorRoot!,
        { document: book, fonts: FONTS, mode, onReady: (e: XlsxEditorInstance) => (editor = e) },
        () =>
          h(vue.XlsxEditorViewport!, { style: { height: '400px' } }, () => [
            bar.value && layout === 'menubar' ? h(vue.XlsxEditorMenu!) : null,
            bar.value ? h(vue.XlsxEditorToolbar!, { hidden: hiddenOf(layout) }, zoom) : null,
            h(vue.XlsxEditorContent!),
            h(vue.StatusMessage!),
          ])
      ),
  });
  app.mount(host);
  return {
    editor: () => editor,
    async removeBar() {
      bar.value = false;
      await nextTick();
      await Bun.sleep(20);
    },
    unmount() {
      app.unmount();
      host.remove();
    },
  };
}

export async function mount(host: Host, options: MountOptions): Promise<Mounted> {
  const restore = stubLayout(options.layout);
  const m = await (host === 'react' ? mountReact : mountVue)(options);
  return {
    ...m,
    unmount() {
      m.unmount();
      restore();
    },
  };
}
