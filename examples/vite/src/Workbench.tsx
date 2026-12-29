/** @jsxImportSource react */
// The editor card of the demo. The server calculation sample (`scripts/server-sample/page/`)
// shows the same card.

import { XlsxEditor } from '@xlsx-editor.dev/react';

/**
 * The formula bar, the grid, the status messages, the footer with the sheet tabs and the zoom, and
 * the grid context menu, in one card.
 */
export function Workbench() {
  return (
    <div className="demo-canvas">
      <XlsxEditor.FormulaBar />
      <XlsxEditor.Content />
      <XlsxEditor.StatusMessage />
      <div className="xlsx-footer">
        <XlsxEditor.SheetTabs />
        <XlsxEditor.SelectionTotals />
        <XlsxEditor.ZoomControl />
      </div>
      <XlsxEditor.ContextMenu />
    </div>
  );
}
