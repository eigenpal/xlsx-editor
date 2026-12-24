// The core checks of `setEditText` (`cases.ts`): a real editor over the generated workbook, in a
// window of its own, with the parts of a host page around it: a field that types the cell edit, a
// note, and a toolbar with an open menu. A press on the toolbar closes the menu through the real
// listeners of a popup, and the next key goes to the element that has the focus then. A key sends
// its `keydown`, and in a field also its text at the caret and an `input` event, as a browser does.

import { createXlsxEditor } from '../../../../packages/core/src/editor/create-editor.ts';
import {
  focusOpenEdit,
  holdEditField,
  releaseEditField,
} from '../../../../packages/core/src/editor/edit-field.ts';
import {
  listenForOutsidePress,
  listenForPopupFocusLeave,
} from '../../../../packages/core/src/editor/popup-escape.ts';
import { code, withMounted, type Mounted } from '../commands/core-rig.ts';
import { focusBook, type CoreFault } from './cases.ts';

const A2 = { row: 1, col: 0 };
const A3 = { row: 2, col: 0 };

function createPage({ e, host }: Mounted, fault: CoreFault | null) {
  const doc = host.ownerDocument;
  const view = doc.defaultView!;
  const add = <K extends keyof HTMLElementTagNameMap>(parent: Element, tag: K) =>
    parent.appendChild(doc.createElement(tag));
  const field = add(doc.body, 'textarea');
  const other = add(doc.body, 'textarea');
  const bar = add(doc.body, 'div');
  bar.className = 'xlsx-toolbar';
  const bold = add(bar, 'button');
  const set: string[] = [];
  let closes = 0;

  /** `setEditText` as the host calls it, with the fault of the check. */
  const setText = (text: string) => {
    const result = e.setEditText(text);
    if (fault === 'forgetsField') releaseEditField(e);
    if (fault === 'keepsAnyField') holdEditField(e, doc.activeElement as HTMLElement);
    if (fault === 'keepsRefused' && !result.ok) holdEditField(e, field);
    set.push(code(result));
  };
  field.addEventListener('input', () => setText(field.value));
  if (fault === 'gridSilent')
    host.addEventListener('focusin', (event) => event.stopPropagation(), true);

  const input = (el: HTMLTextAreaElement) =>
    el.dispatchEvent(new view.InputEvent('input', { bubbles: true }));
  return {
    e,
    field,
    other,
    set,
    setText,
    closes: () => closes,
    at(): string {
      const el = doc.activeElement;
      if (el === field) return 'field';
      if (el === other) return 'other';
      return el?.classList.contains('xlsx-cell-editor') ? 'cell' : 'none';
    },
    text: () => e.snapshot().editText,
    /** The user types `text` in the field of the host. */
    type(text: string) {
      field.focus();
      field.value = text;
      input(field);
    },
    key(key: string) {
      const el = doc.activeElement!;
      const init = { key, bubbles: true, cancelable: true };
      if (!el.dispatchEvent(new view.KeyboardEvent('keydown', init))) return;
      if (!el.matches('textarea')) return;
      const at = el as HTMLTextAreaElement;
      at.setRangeText(key, at.selectionStart, at.selectionEnd, 'end');
      input(at);
    },
    /** A menu of the toolbar opens and takes the focus, and a press on the toolbar closes it. */
    openAndDismiss() {
      const popup = add(bar, 'div');
      popup.setAttribute('data-popup', '');
      const contains = (node: Node) => popup.contains(node);
      const stops: (() => void)[] = [];
      const close = () => {
        closes += 1;
        for (const stop of stops) stop();
        popup.remove();
      };
      add(popup, 'button').focus();
      stops.push(
        listenForOutsidePress({ popup, contains, close, focusGrid: () => focusOpenEdit(e) }),
        listenForPopupFocusLeave({ popup, contains, close })
      );
      bold.dispatchEvent(new view.PointerEvent('pointerdown', { bubbles: true, composed: true }));
    },
    /** What the cell at `cell` holds, after a commit of the open edit. */
    stored(cell: { row: number; col: number }): string | null {
      e.commitEdit();
      e.select(cell);
      return e.snapshot().activeCell?.content ?? null;
    },
  };
}
type Page = ReturnType<typeof createPage>;

/** The next key after the press, and what it changed. */
function next(p: Page, key: string) {
  p.openAndDismiss();
  const at = p.at();
  p.key(key);
  return { set: p.set, closes: p.closes(), at, text: p.text() };
}

const BODIES: Readonly<Record<string, (p: Page) => unknown>> = {
  'text.formula'(p) {
    p.type('=1+2');
    p.field.setSelectionRange(2, 2);
    return { ...next(p, '7'), stored: { A2: p.stored(A2) } };
  },
  'text.payment'(p) {
    p.other.value = 'note';
    p.other.focus();
    p.setText('12');
    return { ...next(p, '5'), other: p.other.value, stored: { A2: p.stored(A2) } };
  },
  'text.later'(p) {
    p.type('12');
    p.e.commitEdit('down');
    p.key('8');
    const seen = next(p, '5');
    return { ...seen, field: p.field.value, stored: { A3: p.stored(A3), A2: p.stored(A2) } };
  },
  async 'text.refused'(p) {
    p.e.close();
    p.type('12');
    await p.e.load(focusBook());
    p.e.select(A2);
    p.other.focus();
    p.setText('12');
    return { ...next(p, '5'), field: p.field.value, stored: { A2: p.stored(A2) } };
  },
};

export const isTextBody = (body: string): boolean => Object.hasOwn(BODIES, body);

/** Run one check of `setEditText`, with `fault`. A check that throws observes nothing. */
export async function observeText(body: string, fault: CoreFault | null): Promise<unknown> {
  let seen: unknown;
  try {
    await withMounted(createXlsxEditor, 'first', async (m) => {
      // The workbook of this group, whose digest is in each record.
      if ((await m.e.load(focusBook())).status !== 'ready' || !m.e.select(A2)) return {};
      seen = await BODIES[body]?.(createPage(m, fault));
      return {};
    });
  } catch {
    return undefined;
  }
  return seen;
}
