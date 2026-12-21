// The types of the virtual IDs that the command check pages import (`mount-react.ts`,
// `mount-vue.ts`, `routes-react.ts`, `routes-vue.ts`). Only the page server of these checks maps
// them (`../browser-checks.ts`): the Vue adapter source, and the stylesheet of each adapter. The
// declarations state the exports that a page uses, and no global name.

declare module 'virtual:action-owners-commands/vue-adapter' {
  import type { Component, MaybeRefOrGetter } from 'vue';
  import type { ChromeSlotId } from '@xlsx-editor.dev/core/editor';
  export const XlsxEditorRoot: Component;
  export const XlsxEditorViewport: Component;
  export const XlsxEditorContent: Component;
  export const XlsxEditorMenu: Component;
  export const XlsxEditorContextMenu: Component;
  export const XlsxEditorToolbar: Component;
  export const XlsxEditorToolbarSlot: Component;
  /** The composable's action and enabled state, as the page reads them. */
  export function useEditorCommand(slot: MaybeRefOrGetter<ChromeSlotId>): {
    execute(value?: string): boolean;
    readonly isEnabled: { readonly value: boolean };
  };
}

declare module 'virtual:action-owners-commands/vue-styles' {}

declare module 'virtual:action-owners-commands/react-styles' {}
