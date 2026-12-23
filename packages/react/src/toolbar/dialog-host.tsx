/** @jsxImportSource react */
// The one dialog host of a toolbar, a menu bar, or a grid context menu, for every slot with the
// `dialog` shape. After DOCX Editor's `ParagraphDialogHost`
// (docx-editor/packages/react/src/editor/paragraph-dialog-host.tsx at 03735f11) and the registry
// shape of its `DialogHost`: the bar moves its controls between the bar and the "More" panel when
// it measures, and a dialog mounted in a control would be lost. Each dialog is one entry of
// `DIALOGS`: how it starts on the editor, and what it renders. A start that the engine refuses
// opens nothing, and the status message gives the reason.

import {
  createContext,
  useCallback,
  useContext,
  useMemo,
  useState,
  type ReactElement,
  type ReactNode,
} from 'react';
import {
  openTableDialog,
  type ChromeSlotId,
  type XlsxEditorInstance,
} from '@xlsx-editor.dev/core/editor';
import { useXlsxEditor } from '../context.ts';
import { NumberFormatDialogHost } from './NumberFormatDialog.tsx';
import { PanelCloseContext } from './slot.tsx';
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
export type DialogStart = (
  editor: XlsxEditorInstance
) => ((mount: DialogMount) => ReactElement) | null;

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

const OpenerContext = createContext<Open | null>(null);

/**
 * The opener of the dialog of `slot`, or null outside a dialog host. An open from the mouse also
 * closes the panel that holds the opener, because focus does not go back to it. An open from the
 * keyboard keeps the panel for a cancel. The panel closes when the keyboard goes to the grid,
 * because an open panel takes the next key.
 */
export function useDialogOpener(slot: ChromeSlotId): DialogOpener | null {
  const open = useContext(OpenerContext);
  const closePanel = useContext(PanelCloseContext);
  return useMemo(
    () =>
      open && {
        open(returnTo: HTMLElement | null) {
          const opened = open(slot, returnTo, closePanel ?? undefined);
          if (opened && !returnTo) closePanel?.();
          return opened;
        },
      },
    [open, closePanel, slot]
  );
}

/** Renders the open dialog of a toolbar or a menu, once, beside its controls. */
export function DialogHost({ children }: { readonly children: ReactNode }) {
  const editor = useXlsxEditor();
  const [shown, setShown] = useState<{
    readonly returnTo: HTMLElement | null;
    readonly onGridFocus: (() => void) | undefined;
    readonly render: (mount: DialogMount) => ReactElement;
  } | null>(null);
  const open = useCallback<Open>(
    (slot, returnTo, onGridFocus) => {
      const render = editor ? (DIALOGS[slot]?.(editor) ?? null) : null;
      if (render) setShown({ returnTo, onGridFocus, render });
      return render !== null;
    },
    [editor]
  );
  const close = useCallback(() => setShown(null), []);
  return (
    <OpenerContext.Provider value={open}>
      {children}
      {shown
        ? shown.render({
            returnTo: shown.returnTo,
            onGridFocus: shown.onGridFocus,
            onClose: close,
          })
        : null}
    </OpenerContext.Provider>
  );
}
