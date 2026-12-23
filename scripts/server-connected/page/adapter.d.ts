// The root scripts use a separate JSX configuration. The demo builds these
// components with the adapter's own configuration.
declare module 'virtual:items/vue' {
  import type { Component } from 'vue';
  import type { ChromeSlotId, XlsxEditorInstance } from '@xlsx-editor.dev/core/editor';
  export const XlsxEditorRoot: Component<{
    mode: 'edit';
    onReady: (editor: XlsxEditorInstance) => void;
  }>;
  export const XlsxEditorToolbar: Component<{ hidden: readonly ChromeSlotId[] }>;
  export const XlsxEditorViewport: Component;
  export const XlsxEditorContent: Component;
  export const XlsxEditorContextMenu: Component;
  export const FormulaBar: Component;
  export const StatusMessage: Component;
  export const SheetTabs: Component;
  export const SelectionTotals: Component;
  export const ZoomControl: Component;
}
