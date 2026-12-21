// The Vue page of the route cases: the adapter's root (`XlsxEditorRoot`, `XlsxEditorViewport`,
// `XlsxEditorContent`) and, with `chrome`, one route: the menu bar, the grid context menu, or a
// toolbar with only the slots that the cases press (`ROUTE_SLOTS`). Mounted with `h`, so this
// file needs no template compiler.
//
// The adapter loads through virtual IDs that only this suite's page server maps to the adapter
// source (`../browser-checks.ts`), as the route pages do (`scripts/bench/action-routes/page/`).

import 'virtual:action-owners-commands/vue-styles';
import { createApp, defineComponent, h, type App, type VNode } from 'vue';
import {
  XlsxEditorContent,
  XlsxEditorContextMenu,
  XlsxEditorMenu,
  XlsxEditorRoot,
  XlsxEditorToolbar,
  XlsxEditorToolbarSlot,
  XlsxEditorViewport,
} from 'virtual:action-owners-commands/vue-adapter';
import { installRoutes, ROUTE_SLOTS, type RouteChrome } from './routes-probe.ts';

/** The route of a case, or nothing. */
function chromeOf(chrome: RouteChrome | null): VNode | null {
  if (chrome === 'menubar') return h(XlsxEditorMenu);
  if (chrome === 'context') return h(XlsxEditorContextMenu);
  if (chrome === 'toolbar')
    return h(XlsxEditorToolbar, { preset: false }, () =>
      ROUTE_SLOTS.map((slotId) => h(XlsxEditorToolbarSlot, { key: slotId, slotId }))
    );
  return null;
}

installRoutes((host, input) => {
  const Shell = defineComponent({
    setup: () => () =>
      h(
        XlsxEditorRoot,
        {
          document: input.bytes,
          mode: input.mode,
          onChange: input.onChange,
          onReady: input.onReady,
        },
        {
          default: () =>
            h(XlsxEditorViewport, null, () => [chromeOf(input.chrome), h(XlsxEditorContent)]),
        }
      ),
  });
  let app: App | null = createApp(Shell);
  app.mount(host);
  return {
    unmountRoot: () => {
      app?.unmount();
      app = null;
    },
  };
});
