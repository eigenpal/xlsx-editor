// The Vue twin of react-editor.ts. Keep the parts and their order the same.
import { createApp, h } from 'vue';
import {
  FormulaBar,
  SelectionTotals,
  SheetTabs,
  StatusMessage,
  XlsxEditorContent,
  XlsxEditorContextMenu,
  XlsxEditorRoot,
  XlsxEditorToolbar,
  XlsxEditorViewport,
  ZoomControl,
} from 'virtual:items/vue';
import type { XlsxEditorInstance } from '@xlsx-editor.dev/core/editor';

export function mount(root: HTMLElement, onReady: (editor: XlsxEditorInstance) => void) {
  createApp({
    render: () =>
      h(XlsxEditorRoot, { mode: 'edit', onReady }, () =>
        h(XlsxEditorViewport, { class: 'demo-root' }, () => [
          h('div', { class: 'demo-dock' }, h(XlsxEditorToolbar, { hidden: ['file.save'] })),
          h(
            'div',
            { class: 'demo-workspace' },
            h('div', { class: 'demo-canvas' }, [
              h(FormulaBar),
              h(StatusMessage),
              h(XlsxEditorContent),
              h('div', { class: 'xlsx-footer' }, [
                h(SheetTabs),
                h(SelectionTotals),
                h(ZoomControl),
              ]),
              h(XlsxEditorContextMenu),
            ])
          ),
        ])
      ),
  }).mount(root);
}
