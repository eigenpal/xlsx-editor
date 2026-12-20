// The Vue page of the command checks: the adapter's root (`XlsxEditorRoot`, `XlsxEditorViewport`,
// `XlsxEditorContent`) with one site: the menu bar, the toolbar with no slots (`preset: false`),
// or a control that binds `number.format` with `useEditorCommand`. `onSave` goes to the menu bar
// or the toolbar when the case binds the save key. Mounted with `h`, so this file needs no
// template compiler.
//
// The adapter loads through virtual IDs that only this suite's page server maps to the adapter
// source (`../browser-checks.ts`), as the route pages do (`scripts/bench/action-routes/page/`).

import 'virtual:action-owners-commands/vue-styles';
import { createApp, defineComponent, h, type VNode } from 'vue';
import {
  XlsxEditorContent,
  XlsxEditorMenu,
  XlsxEditorRoot,
  XlsxEditorToolbar,
  XlsxEditorViewport,
  useEditorCommand,
} from 'virtual:action-owners-commands/vue-adapter';
import { HOOK_SLOT, installCommands } from './probe.ts';

installCommands((host, input) => {
  // A Vue `setup` named as a composable, so the React hook rule of `scripts/` reads it as one.
  const useControlSetup = () => {
    const command = useEditorCommand(HOOK_SLOT);
    input.hook.current = { execute: command.execute, enabled: () => command.isEnabled.value };
    return () => h('span', { 'data-probe-hook': String(command.isEnabled.value) });
  };
  const HookControl = defineComponent({ setup: useControlSetup });
  const siteOf = (): VNode => {
    const save = input.onSave ? { onSave: input.onSave } : {};
    if (input.site === 'menu') return h(XlsxEditorMenu, save);
    if (input.site === 'toolbar') return h(XlsxEditorToolbar, { preset: false, ...save });
    return h(HookControl);
  };
  const Shell = defineComponent({
    setup: () => () =>
      h(
        XlsxEditorRoot,
        { document: input.bytes, mode: input.mode, onReady: input.onReady },
        { default: () => h(XlsxEditorViewport, null, () => [siteOf(), h(XlsxEditorContent)]) }
      ),
  });
  createApp(Shell).mount(host);
});
