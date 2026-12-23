// The React page of the route checks: the published `XlsxEditor` component with its toolbar,
// mounted with `createElement`, so this file needs no JSX. The menu bar and the context menu
// are left out, so each toolbar slot renders once. A page with `?chrome=full` has both.

import 'virtual:action-routes/react-styles';
import { createElement, createRef } from 'react';
import { createRoot } from 'react-dom/client';
import { XlsxEditor, type XlsxEditorRef } from '@xlsx-editor.dev/react';
import { installRoutes, type ProbeRef } from './probe.ts';

const full = window.location.search === '?chrome=full';

installRoutes(async (host, { bytes, mode, onSave }) => {
  const ref = createRef<XlsxEditorRef>();
  createRoot(host).render(
    createElement(XlsxEditor, {
      ref,
      document: bytes,
      mode,
      menu: full,
      contextMenu: full,
      style: { height: '100%' },
      onSave: (saved, info) => onSave(saved, info.revision),
    })
  );
  return { ref: () => ref.current as ProbeRef | null };
});
