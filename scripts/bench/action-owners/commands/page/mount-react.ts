// The React page of the command checks: the published root (`XlsxEditor.Root`, `Viewport`,
// `Content`) with one site: the menu bar, the toolbar with no slots (`preset={false}`), or a
// control that binds `number.format` with `useEditorCommand`. `onSave` goes to the menu bar or
// the toolbar when the case binds the save key. Mounted with `createElement`, so this file
// needs no JSX.

import 'virtual:action-owners-commands/react-styles';
import { createElement as h, type ReactElement, type ReactNode } from 'react';
import { createRoot } from 'react-dom/client';
import { XlsxEditor, useEditorCommand } from '@xlsx-editor.dev/react';
import { HOOK_SLOT, installCommands, type MountInput } from './probe.ts';

/** The control of the `hook` site: it keeps the bound slot for the probe. */
function HookControl({ input }: { readonly input: MountInput }): ReactElement {
  const command = useEditorCommand(HOOK_SLOT);
  input.hook.current = { execute: command.execute, enabled: () => command.isEnabled };
  return h('span', { 'data-probe-hook': String(command.isEnabled) });
}

function siteOf(input: MountInput): ReactNode {
  const save = input.onSave ? { onSave: input.onSave } : {};
  if (input.site === 'menu') return h(XlsxEditor.Menu, save);
  if (input.site === 'toolbar') return h(XlsxEditor.Toolbar, { preset: false, ...save });
  return h(HookControl, { input });
}

installCommands((host, input) => {
  createRoot(host).render(
    h(
      XlsxEditor.Root,
      { document: input.bytes, mode: input.mode, onReady: input.onReady },
      h(XlsxEditor.Viewport, null, siteOf(input), h(XlsxEditor.Content, null))
    )
  );
});
