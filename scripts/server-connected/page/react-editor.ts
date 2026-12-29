// The editor parts in the layout of the standard demo (examples/vite/src/App.tsx). The page has
// no menu bar and no toolbar Save: the server holds the workbook, and only Save copy delivers it.
import { createElement as h } from 'react';
import { createRoot } from 'react-dom/client';
import { XlsxEditor } from '@xlsx-editor.dev/react';
import type { XlsxEditorInstance } from '@xlsx-editor.dev/core/editor';

export function mount(root: HTMLElement, onReady: (editor: XlsxEditorInstance) => void) {
  createRoot(root).render(
    h(
      XlsxEditor.Root,
      { mode: 'edit', onReady },
      h(
        XlsxEditor.Viewport,
        { className: 'demo-root' },
        h('div', { className: 'demo-dock' }, h(XlsxEditor.Toolbar, { hidden: ['file.save'] })),
        h(
          'div',
          { className: 'demo-workspace' },
          h(
            'div',
            { className: 'demo-canvas' },
            h(XlsxEditor.FormulaBar),
            h(XlsxEditor.Content),
            h(XlsxEditor.StatusMessage),
            h(
              'div',
              { className: 'xlsx-footer' },
              h(XlsxEditor.SheetTabs),
              h(XlsxEditor.SelectionTotals),
              h(XlsxEditor.ZoomControl)
            ),
            h(XlsxEditor.ContextMenu)
          )
        )
      )
    )
  );
}
