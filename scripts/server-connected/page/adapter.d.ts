// The root scripts use a separate JSX configuration. The demo builds this
// component with the adapter's own configuration.
declare module 'virtual:items/vue' {
  import type { Component } from 'vue';
  import type { XlsxEditorInstance } from '@xlsx-editor.dev/core/editor';
  export const XlsxEditor: Component<{
    mode: 'edit';
    menu: false;
    onReady: (editor: XlsxEditorInstance) => void;
  }>;
}
