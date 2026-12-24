// The field that takes the keyboard of an open cell edit back from the chrome (`edit-field.ts`),
// and the popups that stay open when it does (`popup-escape.ts`). ECMA-376 does not cover the
// focus of an editor. The adapter tests (`edit-caret-return.test`) check the caret.

import { describe, expect, test } from 'bun:test';
import { Window } from 'happy-dom';
import { focusOpenEdit, holdEditField, listenForPopupFocusLeave } from '../index.ts';
import { holdTypingField, releaseEditField } from '../edit-field.ts';
import { registerEditorHost } from '../host-realm.ts';

/** A page with a grid, two fields, and a popup, and an editor whose edit is open or not. */
function page(editing = true) {
  const doc = new Window().document as unknown as Document;
  doc.body.innerHTML = `
    <div class="xlsx-editor"><div class="host"><div class="xlsx-surface">
      <textarea class="cell"></textarea></div></div>
      <textarea class="bar"></textarea><textarea class="other"></textarea>
      <div class="popup"><button class="item"></button></div></div>`;
  const $ = (css: string) => doc.querySelector<HTMLTextAreaElement>(css)!;
  const state = { editing };
  const editor = {
    snapshot: () => state as never,
    focus: () => $('.cell').focus(),
  };
  registerEditorHost(editor, () => $('.host'));
  return { doc, $, state, editor };
}

/** The class of the element that `focusOpenEdit` focuses, with the focus in the popup before. */
function returned({ doc, $, editor }: ReturnType<typeof page>): string {
  $('.item').focus();
  focusOpenEdit(editor);
  return (doc.activeElement as HTMLElement).className;
}

describe('the keyboard from the chrome', () => {
  test('goes to the field that holds the open edit, and to the grid with no edit', () => {
    const p = page();
    expect(returned(p)).toBe('cell');
    holdEditField(p.editor, p.$('.bar'));
    expect(returned(p)).toBe('bar');
    expect(returned(p)).toBe('bar');
    p.state.editing = false;
    expect(returned(p)).toBe('cell');
  });

  test('goes to the cell editor after the grid took it, and for a field that cannot take it', () => {
    const p = page();
    holdEditField(p.editor, p.$('.bar'));
    releaseEditField(p.editor);
    expect(returned(p)).toBe('cell');
    holdEditField(p.editor, p.$('.bar'));
    p.$('.bar').focus = () => {};
    expect(returned(p)).toBe('cell');
    holdEditField(p.editor, p.$('.other'));
    p.$('.other').remove();
    expect(returned(p)).toBe('cell');
  });

  test('stays in its own editor, and does nothing without one', () => {
    const [a, b] = [page(), page()];
    holdEditField(a.editor, a.$('.bar'));
    expect(returned(b)).toBe('cell');
    expect(returned(a)).toBe('bar');
    a.$('.item').focus();
    holdEditField(null, a.$('.bar'));
    focusOpenEdit(null);
    expect(a.doc.activeElement).toBe(a.$('.item'));
  });

  test('goes to the focused field that typed the edit, not to another control', () => {
    const p = page();
    const typed = (css: string, value: string) => {
      releaseEditField(p.editor);
      p.$(css).value = value;
      p.$(css).focus();
      holdTypingField(p.editor, '=1+2');
      return returned(p);
    };
    expect(typed('.other', '=1+2')).toBe('other');
    // Code that sets the text while the user is in another field, and the cell editor itself.
    expect(typed('.other', 'a question')).toBe('cell');
    expect(typed('.cell', '=1+2')).toBe('cell');
  });

  test('finds a typing field in a shadow root of the host', () => {
    const p = page();
    const box = p.doc.body.appendChild(p.doc.createElement('div'));
    const field = p.doc.createElement('textarea');
    box.attachShadow({ mode: 'open' }).append(field);
    field.value = '=1+2';
    field.focus();
    holdTypingField(p.editor, '=1+2');
    p.$('.item').focus();
    focusOpenEdit(p.editor);
    expect(box.shadowRoot!.activeElement).toBe(field);
  });
});

test('a popup stays open for the return of the keyboard, and closes for a later focus', () => {
  const p = page();
  const popup = p.$('.popup') as HTMLElement;
  let closes = 0;
  const stop = listenForPopupFocusLeave({
    popup,
    contains: (node) => popup.contains(node),
    close: () => (closes += 1),
  });
  holdEditField(p.editor, p.$('.bar'));
  expect(returned(p)).toBe('bar');
  expect(closes).toBe(0);
  p.$('.other').focus();
  expect(closes).toBe(1);
  p.$('.bar').focus();
  expect(closes).toBe(2);
  stop();
});
