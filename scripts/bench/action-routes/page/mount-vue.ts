// The Vue page of the route checks: the published `XlsxEditor` component with its toolbar,
// mounted with `h`, so this file needs no template compiler. The menu bar and the context menu
// are left out, so each toolbar slot renders once. A page with `?chrome=full` has both. The save
// callback is the `save` emit.
//
// The adapter loads through virtual IDs that only this suite's page server maps to the adapter
// source (`../server.ts`). The adapter's parts are Vue TSX, which the root type check compiles
// with the React JSX runtime, so this file never names the adapter source. The page server
// compiles the adapter with Vue's JSX runtime, and `virtual-modules.d.ts` types the IDs.

import 'virtual:action-routes/vue-styles';
import { createApp, defineComponent, h, shallowRef } from 'vue';
import { XlsxEditor } from 'virtual:action-routes/vue-adapter';
import type { SavedWorkbook } from '@xlsx-editor.dev/core/editor';
import { installRoutes, type ProbeRef } from './probe.ts';

const full = window.location.search === '?chrome=full';

installRoutes(async (host, { bytes, mode, onSave }) => {
  const ref = shallowRef<ProbeRef | null>(null);
  const App = defineComponent({
    setup() {
      return () =>
        h(XlsxEditor, {
          ref,
          document: bytes,
          mode,
          menu: full,
          contextMenu: full,
          style: { height: '100%' },
          onSave: (saved: Uint8Array, info: SavedWorkbook) => onSave(saved, info.revision),
        });
    },
  });
  createApp(App).mount(host);
  return { ref: () => ref.value };
});
