// These are adapter unit tests. Both real roots receive the document prop. Clearing the prop
// drives Editor.close through the adapter. No browser process, service or network is involved.
import type { XlsxEditorInstance } from '../../../../packages/core/src/editor/editor-instance.ts';
import { plainBook } from '../files/fixtures.ts';
import { until } from '../supervisor/observe.ts';
import type { UI } from './common.ts';

export interface Mounted {
  readonly editor: XlsxEditorInstance;
  readonly changes: () => number;
  readonly change: (bytes: Uint8Array | undefined) => Promise<void>;
}
export async function mount<T>(adapter: UI, run: (m: Mounted) => Promise<T>): Promise<T> {
  const { substituteFonts } = await import('../files/core-cases.ts');
  const fonts = substituteFonts();
  const host = document.createElement('div');
  document.body.append(host);
  const holder: { editor?: XlsxEditorInstance } = {};
  let changes = 0;
  const props = {
    fonts,
    onReady: (editor: XlsxEditorInstance) => {
      holder.editor = editor;
    },
    onChange: () => {
      changes++;
    },
  };
  let render: (bytes: Uint8Array | undefined) => Promise<void>;
  let unmount = () => {};
  const initial = plainBook(1);
  try {
    if (adapter === 'react') {
      const { createElement } = await import('react');
      const { createRoot } = await import('react-dom/client');
      const { flushSync } = await import('react-dom');
      const { XlsxEditorRoot } = await import('../../../../packages/react/src/XlsxEditorRoot.tsx');
      const root = createRoot(host);
      render = async (bytes) => {
        flushSync(() => root.render(createElement(XlsxEditorRoot, { ...props, document: bytes })));
      };
      unmount = () => root.unmount();
      await render(initial);
    } else {
      const { createApp, h, shallowRef, nextTick } = await import('vue');
      const { XlsxEditorRoot } = await import('../../../../packages/vue/src/XlsxEditorRoot.ts');
      const bytes = shallowRef<Uint8Array | undefined>(initial);
      const app = createApp({
        render: () => h(XlsxEditorRoot, { ...props, document: bytes.value }),
      });
      app.mount(host);
      unmount = () => app.unmount();
      render = async (next) => {
        bytes.value = next;
        await nextTick();
      };
    }
    if (!(await until(() => !!holder.editor, 5000))) throw new Error('mount-timeout');
    const editor = holder.editor!;
    if (editor.snapshot().status !== 'ready') throw new Error('mount-refusal');
    const change = async (bytes: Uint8Array | undefined) => {
      await render(bytes);
      if (!(await until(() => editor.snapshot().status === (bytes ? 'ready' : 'empty'))))
        throw new Error('change-timeout');
    };
    return await run({ editor, change, changes: () => changes });
  } finally {
    unmount();
    host.remove();
  }
}
