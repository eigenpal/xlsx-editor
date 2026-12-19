// The types of the virtual IDs that the route pages import (`mount-react.ts`, `mount-vue.ts`).
// Only the page server of this suite maps them (`../server.ts`): the Vue adapter source, and
// the stylesheet of each adapter. The declarations state the one export that a page uses, and
// no global name.

declare module 'virtual:action-routes/vue-adapter' {
  import type { Component } from 'vue';
  /** The Vue adapter's `XlsxEditor` component. */
  export const XlsxEditor: Component;
}

declare module 'virtual:action-routes/vue-styles' {}

declare module 'virtual:action-routes/react-styles' {}
