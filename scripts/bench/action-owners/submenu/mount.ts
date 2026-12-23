// The editor of the submenu probe: the real root of each adapter with its menu bar, the grid and
// one host submenu, `Zoom`, at the end of the Edit menu. A host adds one the same way.

import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import type { XlsxEditorInstance } from '../../../../packages/core/src/editor/editor-instance.ts';
import type { FontSource } from '../../../../packages/core/src/layout/index.ts';
import { submenuBook, ZOOM } from './cases.ts';
import type { Host } from './subjects.ts';

const fontsDir = join(
  dirname(
    Bun.resolveSync(
      '@docx-editor.dev/fonts/package.json',
      join(import.meta.dir, '../../../../packages/core/src')
    )
  ),
  'assets'
);
export const FONTS: FontSource[] = [
  {
    family: 'Carlito',
    bold: false,
    italic: false,
    bytes: new Uint8Array(readFileSync(join(fontsDir, 'Carlito-Regular.ttf'))),
    origin: 'substitute',
  },
];

export interface MountOptions {
  readonly mode: 'edit' | 'view';
  readonly dir: 'ltr' | 'rtl';
}
export interface Mounted {
  editor(): XlsxEditorInstance | null;
  /** How often the host submenu rendered. A render reads the state of its rows. */
  reads(): number;
  /** Remove the menu bar. The editor stays. */
  removeBar(): Promise<void>;
  unmount(): void;
}

async function mountReact({ mode, dir }: MountOptions): Promise<Mounted> {
  const { createElement: h } = await import('react');
  const { render, cleanup } = await import('@testing-library/react');
  // The editor's own updates run outside `act`, as in a page.
  (globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = false;
  const { XlsxEditor } = await import('../../../../packages/react/src/index.ts');
  const { Menu } = XlsxEditor;
  const document = submenuBook();
  let editor: XlsxEditorInstance | null = null;
  const onReady = (e: XlsxEditorInstance) => (editor = e);
  const zoom = h(Menu.Submenu, { label: ZOOM }, h(Menu.ZoomIn), h(Menu.ZoomOut));
  const tree = (bar: boolean) =>
    h(
      'div',
      { style: { direction: dir } },
      h(
        XlsxEditor.Root,
        { document, fonts: FONTS, mode, onReady },
        h(
          XlsxEditor.Viewport,
          { style: { height: 400 } },
          bar ? h(Menu, null, h(Menu.Edit, null, zoom)) : null,
          h(XlsxEditor.Content),
          h(XlsxEditor.StatusMessage)
        )
      )
    );
  const view = render(tree(true));
  return {
    editor: () => editor,
    reads: () => 0,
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

async function mountVue({ mode, dir }: MountOptions): Promise<Mounted> {
  const { createApp, h, nextTick, shallowRef } = await import('vue');
  type Part = import('vue').Component;
  // A path at run time: these sources take the JSX settings of their own package.
  const entry = join(import.meta.dir, '../../../../packages/vue/src/index.ts');
  const vue = (await import(entry)) as Record<string, Part>;
  const Menu = vue.XlsxEditorMenu as Part & Record<string, Part>;
  const book = submenuBook();
  let editor: XlsxEditorInstance | null = null;
  let reads = 0;
  const bar = shallowRef(true);
  const host = document.createElement('div');
  host.style.direction = dir;
  document.body.append(host);
  const zoom = () => {
    reads += 1;
    return [h(Menu.ZoomIn!), h(Menu.ZoomOut!)];
  };
  const app = createApp({
    render: () =>
      h(
        vue.XlsxEditorRoot!,
        { document: book, fonts: FONTS, mode, onReady: (e: XlsxEditorInstance) => (editor = e) },
        () =>
          h(vue.XlsxEditorViewport!, { style: { height: '400px' } }, () => [
            bar.value
              ? h(Menu, null, () =>
                  h(Menu.Edit!, null, () => h(Menu.Submenu!, { label: ZOOM }, zoom))
                )
              : null,
            h(vue.XlsxEditorContent!),
            h(vue.StatusMessage!),
          ])
      ),
  });
  app.mount(host);
  return {
    editor: () => editor,
    reads: () => reads,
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

export const mount = (host: Host, options: MountOptions): Promise<Mounted> =>
  (host === 'react' ? mountReact : mountVue)(options);
