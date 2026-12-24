// The page makes the editor inert while it waits for the server, and it hides controls that have
// nothing to do. The focus must return afterwards, and only when no user moved it.
// The test DOM does not move the focus of an inert or hidden element, so `drop` does that step.
import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { Window } from 'happy-dom';
import { buildXlsx, c, row } from '../fixtures/builder';
import { mountConnected } from '../../packages/core/src/editor/__tests__/connected-mount';
import {
  ManualScheduler,
  opened,
} from '../../packages/core/src/editor/connection/__tests__/harness';
import type { ClientMessage } from '../../packages/core/src/editor/connection/types';
import { connectEditor, type XlsxEditorInstance } from '../../packages/core/src/editor/index';
import { keepFocus } from './page/keep-focus';

const editors: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const editor of editors.splice(0)) editor.destroy();
});

function page() {
  const win = new Window();
  const doc = win.document as unknown as Document;
  let here = true;
  doc.hasFocus = () => here;
  const html = readFileSync(new URL('./page/index.html', import.meta.url), 'utf8');
  const parsed = new win.DOMParser().parseFromString(html, 'text/html') as unknown as Document;
  parsed.querySelectorAll('script, link').forEach((el) => el.remove());
  doc.body.innerHTML = parsed.body.innerHTML;
  const at = (id: string) => doc.querySelector<HTMLElement>(id)!;
  const root = at('#editor');
  root.innerHTML = '<div id="grid" tabindex="0"></div><textarea id="cell"></textarea>';
  root.inert = false;
  at('#kept').hidden = false;
  at('#retry').hidden = false;
  let given = 0;
  const focus = keepFocus(root, at('#kept'), () => {
    given++;
    at('#grid').focus();
  });
  const fire = (type: 'mousedown' | 'keydown', id: string, init = {}) => {
    const Kind = type === 'keydown' ? win.KeyboardEvent : win.MouseEvent;
    const event = new Kind(type, { bubbles: true, cancelable: true, ...init });
    at(id).dispatchEvent(event as unknown as Event);
  };
  return {
    at,
    fire,
    focus,
    given: () => given,
    active: () => doc.activeElement?.id ?? '',
    leave: () => {
      here = false;
      win.dispatchEvent(new win.Event('blur'));
    },
    back: () => {
      here = true;
      win.dispatchEvent(new win.Event('focus'));
    },
    /** The step of the browser: an element that cannot have the focus loses it. */
    drop: () => (doc.activeElement as HTMLElement).blur(),
    inert: (on: boolean) => focus.during(() => void (root.inert = on)),
  };
}

describe('an editor that is inert for a moment', () => {
  test('gives the focus back to the element that had it', () => {
    for (const id of ['#grid', '#cell']) {
      const p = page();
      p.at(id).focus();
      p.inert(true);
      p.drop();
      // The page renders again while it waits. The focus stays out of the inert editor.
      p.inert(true);
      expect(p.active()).toBe('');
      p.inert(false);
      expect('#' + p.active()).toBe(id);
      expect(p.given()).toBe(0);
    }
  });

  test('does nothing when the browser did not move the focus yet', () => {
    const p = page();
    p.at('#cell').focus();
    p.inert(true);
    p.inert(true);
    p.inert(false);
    expect(p.active()).toBe('cell');
    // The page is idle again: a later loss belongs to the user.
    p.drop();
    p.inert(false);
    expect(p.active()).toBe('');
  });

  test('gives the grid the focus when the cell edit closed meanwhile', () => {
    const p = page();
    p.at('#cell').focus();
    p.inert(true);
    p.drop();
    p.at('#cell').hidden = true;
    p.inert(true);
    expect(p.given()).toBe(0);
    p.inert(false);
    expect(p.active()).toBe('grid');
  });

  test('takes no focus that the user moved', () => {
    const start = () => {
      const p = page();
      p.at('#grid').focus();
      p.inert(true);
      p.drop();
      return p;
    };
    const control = start();
    control.at('#end').addEventListener('mousedown', (e) => e.preventDefault());
    // This press takes no focus, so the editor still gets it.
    control.fire('mousedown', '#end');
    control.inert(false);
    expect(control.active()).toBe('grid');

    const elsewhere = start();
    elsewhere.at('#kept-value').focus();
    elsewhere.inert(false);
    expect(elsewhere.active()).toBe('kept-value');

    // The user left the other control again, so the page body is their choice.
    const left = start();
    left.at('#retry').focus();
    left.drop();
    left.inert(false);
    expect(left.active()).toBe('');

    const pressed = start();
    pressed.fire('mousedown', '#message');
    pressed.inert(false);
    expect(pressed.active()).toBe('');

    // Tab can leave the page, and then no element gets the focus.
    const tabbed = start();
    tabbed.fire('keydown', '#message', { key: 'Tab' });
    tabbed.leave();
    tabbed.inert(false);
    expect(tabbed.active()).toBe('');
  });

  for (const id of ['#grid', '#cell']) {
    for (const wait of [true, false])
      test(`a return to the page restores ${id} ${wait ? 'after' : 'during'} the update`, async () => {
        const p = page();
        p.at(id).focus();
        p.inert(true);
        p.drop();
        p.fire('keydown', '#message', { key: 'Tab' });
        p.leave();
        if (wait) p.inert(false);
        expect(p.active()).toBe('');
        p.back();
        await Promise.resolve();
        if (!wait) {
          expect(p.active()).toBe('');
          p.inert(false);
        }
        expect('#' + p.active()).toBe(id);
        expect(p.given()).toBe(0);
        p.focus.dispose();
      });
  }

  test('a control that takes the keyboard on return keeps it', async () => {
    const p = page();
    p.at('#grid').focus();
    p.inert(true);
    p.drop();
    p.leave();
    p.inert(false);
    p.back();
    p.at('#kept-value').focus();
    await Promise.resolve();
    expect(p.active()).toBe('kept-value');
    p.focus.dispose();
  });

  test('closing the page ends the pending return', async () => {
    const p = page();
    p.at('#cell').focus();
    p.inert(true);
    p.drop();
    p.leave();
    p.inert(false);
    p.back();
    p.focus.dispose();
    await Promise.resolve();
    expect(p.active()).toBe('');
  });

  test('a Tab that goes nowhere keeps the return to the grid or to the draft', () => {
    for (const id of ['#grid', '#cell']) {
      for (const shiftKey of [false, true]) {
        const p = page();
        p.at(id).focus();
        p.inert(true);
        p.drop();
        p.fire('keydown', '#message', { key: 'Tab', shiftKey });
        expect(p.active()).toBe('');
        p.inert(false);
        expect('#' + p.active()).toBe(id);
        expect(p.given()).toBe(0);
        p.focus.dispose();
      }
    }
  });

  test('a Tab to another control leaves the focus there after the update', () => {
    const p = page();
    p.at('#cell').focus();
    p.inert(true);
    p.drop();
    p.fire('keydown', '#message', { key: 'Tab' });
    p.at('#end').removeAttribute('disabled');
    p.at('#end').focus();
    expect(p.active()).toBe('end');
    p.inert(false);
    expect(p.active()).toBe('end');
    expect(p.given()).toBe(0);
  });

  test('takes no focus at the start or after the session ends', () => {
    const p = page();
    p.inert(true);
    p.inert(false);
    expect(p.active()).toBe('');
    p.at('#grid').focus();
    p.inert(true);
    p.drop();
    p.focus.dispose();
    p.inert(false);
    expect(p.active()).toBe('');
  });
});

describe('a button of the panel that hides', () => {
  test('gets the focus back with the next edit to review', () => {
    const p = page();
    p.at('#dismiss').focus();
    p.focus.during(() => {
      p.at('#editor').inert = true;
      p.at('#dismiss').hidden = true;
    });
    p.drop();
    p.inert(false);
    // Only an edit that waits shows. The panel is still there, so the editor takes nothing.
    expect(p.active()).toBe('');
    p.focus.during(() => void (p.at('#dismiss').hidden = false));
    expect(p.active()).toBe('dismiss');
  });

  test('gives the editor the focus when no edit is left, after the wait ends', () => {
    const p = page();
    p.at('#dismiss').focus();
    p.focus.during(() => {
      p.at('#editor').inert = true;
      p.at('#kept').hidden = true;
    });
    p.drop();
    p.inert(true);
    expect([p.active(), p.given()]).toEqual(['', 0]);
    p.inert(false);
    expect([p.active(), p.given()]).toEqual(['grid', 1]);
  });
});

test('an open cell edit keeps its draft and sends nothing when the focus returns', async () => {
  const book = buildXlsx({ sheets: [{ name: 'Items', rows: row(1, [c('A1', 2)]) }] });
  const { viewer, win, input } = await mountConnected(editors, book);
  const doc = win.document as unknown as Document;
  const sent: ClientMessage[] = [];
  const r = connectEditor(viewer, {
    transport: { send: (m) => void sent.push(m) },
    scheduler: new ManualScheduler(),
  });
  if (!r.ok) throw new Error(r.code);
  r.connection.receive(opened(1));
  const root = doc.body.firstElementChild as HTMLElement;
  const panel = doc.createElement('section');
  const focus = keepFocus(root, panel, () => viewer.focus());
  expect(viewer.enterValue('4', { row: 3, col: 0 })).toEqual({ ok: true });
  viewer.select({ row: 4, col: 0 });
  viewer.beginEdit('7');
  expect(doc.activeElement).toBe(input);
  const commands = () => sent.filter((m) => m.kind === 'command').length;
  const before = [commands(), r.connection.state().pending.length];
  focus.during(() => void (root.inert = true));
  input.blur();
  expect(doc.activeElement).toBe(doc.body);
  focus.during(() => void (root.inert = false));
  expect(doc.activeElement).toBe(input);
  expect(viewer.snapshot().editText).toBe('7');
  expect([commands(), r.connection.state().pending.length]).toEqual(before);
  focus.dispose();
});
