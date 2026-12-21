// The React page of the route cases: the published root (`XlsxEditor.Root`, `Viewport`,
// `Content`) and, with `chrome`, one route: the menu bar, the grid context menu, or a toolbar
// with only the slots that the cases press (`ROUTE_SLOTS`). Mounted with `createElement`, so this
// file needs no JSX.

import 'virtual:action-owners-commands/react-styles';
import { createElement as h, type ReactNode } from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { XlsxEditor } from '@xlsx-editor.dev/react';
import { installRoutes, ROUTE_SLOTS, type RouteChrome } from './routes-probe.ts';

/** The route of a case, or nothing. */
function chromeOf(chrome: RouteChrome | null): ReactNode {
  if (chrome === 'menubar') return h(XlsxEditor.Menu, null);
  if (chrome === 'context') return h(XlsxEditor.ContextMenu, null);
  if (chrome === 'toolbar')
    return h(
      XlsxEditor.Toolbar,
      { preset: false },
      ...ROUTE_SLOTS.map((slotId) => h(XlsxEditor.Toolbar.Slot, { key: slotId, slotId }))
    );
  return null;
}

installRoutes((host, input) => {
  let root: Root | null = createRoot(host);
  root.render(
    h(
      XlsxEditor.Root,
      {
        document: input.bytes,
        mode: input.mode,
        onChange: input.onChange,
        onReady: input.onReady,
      },
      h(XlsxEditor.Viewport, null, chromeOf(input.chrome), h(XlsxEditor.Content, null))
    )
  );
  return {
    unmountRoot: () => {
      root?.unmount();
      root = null;
    },
  };
});
