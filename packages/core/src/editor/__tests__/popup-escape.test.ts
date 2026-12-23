// Escape for a toolbar popup that a pointer press opened (`popup-escape.ts`): one Escape closes
// the popup, wherever the keyboard is. A key from this editor stops there, so the grid does not
// spend it too. A key from the host page goes on, with its default prevented, so a host layer
// that closes on Escape (a side panel that holds the editor) can see that the key closed the
// popup and stay open. A press outside the popup closes it, but a press in a dialog that this
// editor shows above the popup does not.

import { afterEach, describe, expect, test } from 'bun:test';
import { Window } from 'happy-dom';
import { listenForOutsidePress, listenForPopupEscape, listenForPopupFocusLeave } from '../index.ts';

const stops: (() => void)[] = [];
afterEach(() => stops.splice(0).forEach((stop) => stop()));

/** An editor instance with a grid and a toolbar popup, and a host button outside the editor. */
function page() {
  const win = new Window();
  const doc = win.document as unknown as Document;
  doc.body.innerHTML = `
    <div class="host-panel">
      <div class="xlsx-editor">
        <div class="xlsx-toolbar"><div class="popup"><button class="option">11</button></div></div>
        <div class="xlsx-surface"><div class="xlsx-scroller" tabindex="0"></div></div>
      </div>
    </div>
    <button class="host-card">Open</button>`;
  const $ = (s: string) => doc.querySelector<HTMLElement>(s)!;
  return { doc, $, popup: $('.popup') };
}

/** Listens for the popup, and records each close and what a later host listener sees. */
function listen(doc: Document, popup: HTMLElement) {
  const closes: boolean[] = [];
  const host: { prevented: boolean }[] = [];
  stops.push(
    listenForPopupEscape({
      popup,
      contains: (node) => popup.contains(node),
      close: (fromInside) => closes.push(fromInside),
    })
  );
  const onHost = (e: Event) => host.push({ prevented: e.defaultPrevented });
  doc.defaultView!.addEventListener('keydown', onHost);
  stops.push(() => doc.defaultView!.removeEventListener('keydown', onHost));
  return { closes, host };
}

function escape(el: Element) {
  const View = el.ownerDocument!.defaultView as unknown as typeof globalThis;
  const event = new View.KeyboardEvent('keydown', {
    key: 'Escape',
    bubbles: true,
    cancelable: true,
  });
  el.dispatchEvent(event);
  return event;
}

describe('listenForPopupEscape', () => {
  test('an Escape from the grid closes the popup and stops there', () => {
    const { doc, $, popup } = page();
    const { closes, host } = listen(doc, popup);
    const event = escape($('.xlsx-scroller'));
    expect(closes).toEqual([false]);
    expect(event.defaultPrevented).toBe(true);
    expect(host).toEqual([]);
  });

  test('an Escape from inside the popup closes it and stops there', () => {
    const { doc, $, popup } = page();
    const { closes, host } = listen(doc, popup);
    escape($('.option'));
    expect(closes).toEqual([true]);
    expect(host).toEqual([]);
  });

  test('an Escape from the host closes the popup, and the host sees it as handled', () => {
    const { doc, $, popup } = page();
    const { closes, host } = listen(doc, popup);
    const event = escape($('.host-card'));
    expect(closes).toEqual([false]);
    expect(event.defaultPrevented).toBe(true);
    // The key goes on to the host, which can keep its own layer open.
    expect(host).toEqual([{ prevented: true }]);
  });

  test('a popup that skips the key, for a nested popup, leaves it to the next listener', () => {
    const { $, popup } = page();
    const closes: boolean[] = [];
    stops.push(
      listenForPopupEscape({
        popup,
        contains: (node) => popup.contains(node),
        skip: () => true,
        close: (fromInside) => closes.push(fromInside),
      })
    );
    const event = escape($('.host-card'));
    expect(closes).toEqual([]);
    expect(event.defaultPrevented).toBe(false);
  });

  test('an Escape during an input method composition does nothing', () => {
    const { doc, $, popup } = page();
    const { closes } = listen(doc, popup);
    const View = doc.defaultView as unknown as typeof globalThis;
    $('.host-card').dispatchEvent(
      new View.KeyboardEvent('keydown', { key: 'Escape', bubbles: true, isComposing: true })
    );
    expect(closes).toEqual([]);
  });
});

describe('a press outside a popup', () => {
  /** The page with an editor dialog beside the editor, a host dialog, and a popup in each. */
  function pageWithDialogs() {
    const opened = page();
    opened.doc.body.insertAdjacentHTML(
      'beforeend',
      `<dialog class="own" aria-modal="true" data-xlsx-dialog="numberFormat">
         <div class="own-list"></div><button class="cancel">Cancel</button>
       </dialog>
       <div class="host-modal" aria-modal="true"><button class="host-cancel">Cancel</button></div>`
    );
    return opened;
  }

  /** Whether a press on `el` closes `popup`. The popup is in another window than this script. */
  function closesOnPress(popup: HTMLElement, el: Element): boolean {
    let closed = false;
    const stop = listenForOutsidePress({ popup, close: () => (closed = true) });
    const View = popup.ownerDocument.defaultView as unknown as typeof globalThis;
    el.dispatchEvent(new View.PointerEvent('pointerdown', { bubbles: true, composed: true }));
    stop();
    return closed;
  }

  test('a press in the dialog of this editor, or on its backdrop, keeps the popup', () => {
    const { $, popup } = pageWithDialogs();
    expect(closesOnPress(popup, $('.cancel'))).toBe(false);
    // A press on the backdrop has the dialog itself as its target.
    expect(closesOnPress(popup, $('.own'))).toBe(false);
  });

  test('a press on the grid, on the host page, or in a dialog of the host closes it', () => {
    const { $, popup } = pageWithDialogs();
    expect(closesOnPress(popup, $('.option'))).toBe(false);
    for (const outside of ['.xlsx-scroller', '.host-card', '.host-modal', '.host-cancel'])
      expect({ outside, closed: closesOnPress(popup, $(outside)) }).toEqual({
        outside,
        closed: true,
      });
  });

  test('a popup inside the dialog closes on a press or a focus beside it in that dialog', () => {
    const { doc, $ } = pageWithDialogs();
    const popup = $('.own-list');
    expect(closesOnPress(popup, $('.cancel'))).toBe(true);
    let closes = 0;
    const contains = (node: Node) => popup.contains(node);
    stops.push(listenForPopupFocusLeave({ popup, contains, close: () => closes++ }));
    const View = doc.defaultView as unknown as typeof globalThis;
    $('.cancel').dispatchEvent(new View.FocusEvent('focusin', { bubbles: true, composed: true }));
    expect(closes).toBe(1);
  });
});
