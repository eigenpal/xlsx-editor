/** @jsxImportSource vue */
// The one dialog host of a toolbar, a menu bar, or a grid context menu: the Vue twin of the React
// adapter's `toolbar/dialog-host.tsx`. The header there explains the rules: each dialog is one
// entry of `DIALOGS`, and a start that the engine refuses opens nothing.
//
// Difference from React: the opener and the panel close are injection keys, not contexts.

import { defineComponent, inject, provide, shallowRef, type InjectionKey, type VNode } from 'vue';
import {
  openTableDialog,
  type ChromeSlotId,
  type XlsxEditorInstance,
} from '@xlsx-editor.dev/core/editor';
import { useXlsxEditor } from '../context.ts';
import { NumberFormatDialogHost } from './NumberFormatDialog.tsx';
import { panelCloseKey } from './slot.tsx';
import { TableDialog } from './TableDialog.tsx';

/** Opens the dialog of one slot. `returnTo` takes focus on a cancel, when it is still in the page. */
export interface DialogOpener {
  /** True when the dialog opened; false when the engine refused the start. */
  open(returnTo: HTMLElement | null): boolean;
}

/** What an open dialog gets from its host. */
interface DialogMount {
  readonly returnTo: HTMLElement | null;
  /**
   * Runs when the keyboard goes to the grid instead of `returnTo`: after an Apply, or after a cancel
   * when a resize of the bar took the control away.
   */
  readonly onGridFocus: (() => void) | undefined;
  readonly onClose: () => void;
}

/**
 * Start a dialog in the event handler that opens it: the start commits an open cell edit. It gives
 * what the host renders, or null when the engine refuses the start.
 */
export type DialogStart = (editor: XlsxEditorInstance) => ((mount: DialogMount) => VNode) | null;

const DIALOGS: Partial<Record<ChromeSlotId, DialogStart>> = {
  'number.custom': NumberFormatDialogHost,
  'table.filter': (editor) => {
    const model = openTableDialog(editor);
    return model && ((mount) => <TableDialog {...mount} model={model} />);
  },
};

/** Whether a press of `slot` opens a dialog. */
export const opensDialog = (slot: ChromeSlotId): boolean => DIALOGS[slot] !== undefined;

type Open = (
  slot: ChromeSlotId,
  returnTo: HTMLElement | null,
  onGridFocus: (() => void) | undefined
) => boolean;

const openerKey: InjectionKey<Open> = Symbol('xlsxDialogOpener');

/**
 * The opener of the dialog of `slot`, or null outside a dialog host. An open from the mouse also
 * closes the panel that holds the opener, because focus does not go back to it. An open from the
 * keyboard keeps the panel for a cancel. The panel closes when the keyboard goes to the grid,
 * because an open panel takes the next key.
 */
export function useDialogOpener(slot: ChromeSlotId): DialogOpener | null {
  const open = inject(openerKey, null);
  const closePanel = inject(panelCloseKey, null);
  if (!open) return null;
  return {
    open(returnTo) {
      const opened = open(slot, returnTo, closePanel ?? undefined);
      if (opened && !returnTo) closePanel?.();
      return opened;
    },
  };
}

/** Renders the open dialog of a toolbar or a menu, once, beside its controls. */
export const DialogHost = defineComponent({
  name: 'XlsxDialogHost',
  setup(_props, { slots }) {
    const editor = useXlsxEditor();
    const shown = shallowRef<{
      readonly returnTo: HTMLElement | null;
      readonly onGridFocus: (() => void) | undefined;
      readonly render: (mount: DialogMount) => VNode;
    } | null>(null);
    provide(openerKey, (slot, returnTo, onGridFocus) => {
      const render = editor.value ? (DIALOGS[slot]?.(editor.value) ?? null) : null;
      if (render) shown.value = { returnTo, onGridFocus, render };
      return render !== null;
    });
    const close = (): void => {
      shown.value = null;
    };
    return () => [
      slots.default?.(),
      shown.value?.render({
        returnTo: shown.value.returnTo,
        onGridFocus: shown.value.onGridFocus,
        onClose: close,
      }) ?? null,
    ];
  },
});
