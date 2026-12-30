// The keyboard after a press on a bar (`chrome-focus.ts`, `popup-keys.ts`). A keyboard close leaves
// the focus on the button of a list, a menu, or a dialog. The next press on the bars of the same
// editor gives it to the grid, so the next typed key edits the active cell. An open popup, a field,
// a control of the host, and another editor keep it.

import { describe, expect, test } from 'bun:test';
import { Window } from 'happy-dom';
import { followPressedTrigger, guardBarMousedown } from '../index.ts';

/** Two editors with a menu bar and a toolbar, a toolbar beside them, and a host button. */
function page(root: 'document' | 'shadow' = 'document') {
  const doc = new Window().document as unknown as Document;
  const editor = (name: string) => `
    <div class="xlsx-editor ${name}">
      <div class="xlsx-menubar">
        <div role="menubar">
          <div><button class="xlsx-menu-trigger edit">Edit</button>
            <div role="menu" data-popup><button class="menu-row">Undo</button></div></div>
          <div><button class="xlsx-menu-trigger format">Format</button></div>
        </div>
        <button class="menu-host">Share</button>
      </div>
      <div class="xlsx-toolbar">
        <button class="xlsx-toolbar-button bold" data-slot="font.bold"><i class="icon"></i></button>
        <button class="xlsx-toolbar-button undo" data-slot="history.undo" aria-disabled="true"></button>
        <button class="xlsx-toolbar-select list">General</button>
        <button class="xlsx-toolbar-button xlsx-toolbar-colorsplit-caret caret"></button>
        <button class="xlsx-toolbar-button group" data-group-menu="cells"></button>
        <div class="xlsx-toolbar-more"><button class="xlsx-toolbar-button more">More</button>
          <div data-popup><button class="xlsx-toolbar-select panel-list">General</button>
            <button class="xlsx-toolbar-row panel-row" data-slot="font.italic"></button></div></div>
        <button class="xlsx-toolbar-button action">Send</button>
        <button class="own">Own</button>
        <input class="field"><textarea class="area"></textarea>
        <div class="editable" contenteditable="true" tabindex="0"></div>
      </div>
      <div class="xlsx-surface"><div class="xlsx-scroller" tabindex="0"></div></div>
    </div>`;
  let at: Document | ShadowRoot = doc;
  if (root === 'shadow') {
    const host = doc.body.appendChild(doc.createElement('div'));
    at = host.attachShadow({ mode: 'open' });
  }
  const box = doc.createElement('div');
  box.innerHTML = `${editor('a')}${editor('b')}
    <div class="xlsx-toolbar alone"><button class="xlsx-toolbar-select alone-list"></button>
      <button class="xlsx-toolbar-button alone-bold" data-slot="font.bold"></button></div>
    <button class="host">Host</button>`;
  (root === 'shadow' ? at : doc.body).append(box);
  return { at, $: (css: string) => at.querySelector<HTMLElement>(css)! };
}

/** Press `el` of a bar with the focus on `from`. Gives where the focus is, and the default. */
function press({ at, $ }: ReturnType<typeof page>, from: string, el: string, bar?: Element) {
  $(from).focus();
  let grids = 0;
  let prevented = false;
  const target = $(el);
  guardBarMousedown(
    {
      target,
      currentTarget: bar ?? target.closest('.xlsx-toolbar, .xlsx-menubar'),
      preventDefault: () => (prevented = true),
    },
    () => {
      grids += 1;
      $('.a .xlsx-scroller').focus();
    }
  );
  return { grids, kept: at.activeElement === $(from), prevented };
}
const TAKEN = { grids: 1, kept: false, prevented: true };
const KEPT = { grids: 0, kept: true, prevented: true };

describe('a press on a bar with the focus on a packaged button', () => {
  test.each(['.list', '.caret', '.group', '.more', '.bold', '.undo', '.edit'])(
    'gives the focus of %s to the grid',
    (from) => {
      const at = page();
      // Another button, its icon, a disabled button, the button itself, and the bar between them.
      for (const el of ['.bold', '.icon', '.undo', '.list', '.xlsx-toolbar', '.action', '.own'])
        expect({ el, ...press(at, `.a ${from}`, `.a ${el}`) }).toEqual({ el, ...TAKEN });
    }
  );

  test('gives the focus of a toolbar button to the grid for a press on the menu bar', () => {
    const at = page();
    for (const el of ['.edit', '.menu-host'])
      expect(press(at, '.a .list', `.a ${el}`)).toEqual(TAKEN);
    expect(press(at, '.a .edit', '.a .menu-host')).toEqual(TAKEN);
  });

  test('does the same in a shadow root of the host', () => {
    const at = page('shadow');
    expect(press(at, '.a .list', '.a .bold')).toEqual(TAKEN);
    expect(press(at, '.a .field', '.a .bold')).toEqual(KEPT);
  });

  test('works for a bar outside the container of its editor, on its own buttons', () => {
    const at = page();
    expect(press(at, '.alone-list', '.alone-bold')).toEqual(TAKEN);
    expect(press(at, '.alone-list', '.a .bold')).toEqual(KEPT);
    expect(press(at, '.a .list', '.alone-bold')).toEqual(KEPT);
  });

  test('leaves the focus in a field, a control of the host, or another editor', () => {
    const at = page();
    const others = ['.a .field', '.a .area', '.a .editable', '.a .own', '.a .action', '.host'];
    for (const from of [...others, '.b .list', '.b .edit', '.b .field', '.b .xlsx-scroller'])
      expect({ from, ...press(at, from, '.a .bold') }).toEqual({ from, ...KEPT });
  });

  test('leaves the press of a field to the field', () => {
    for (const el of ['.a .field', '.a .area'])
      expect(press(page(), '.a .list', el)).toEqual({ grids: 0, kept: true, prevented: false });
  });

  test('leaves the focus in an open popup, and for a press inside one', () => {
    const at = page();
    expect(press(at, '.a .panel-list', '.a .bold')).toEqual(KEPT);
    expect(press(at, '.a .panel-list', '.a .panel-row')).toEqual(KEPT);
    expect(press(at, '.a .more', '.a .panel-row')).toEqual(KEPT);
    expect(press(at, '.a .menu-row', '.a .edit')).toEqual(KEPT);
  });

  test('leaves the focus between two menus of the menu bar', () => {
    const at = page();
    expect(press(at, '.a .edit', '.a .format')).toEqual(KEPT);
    expect(press(at, '.a .edit', '.a .edit')).toEqual(KEPT);
  });

  test('ignores a press that a host popup elsewhere on the page passes on', () => {
    const at = page();
    expect(press(at, '.a .list', '.host', at.$('.a .xlsx-toolbar'))).toEqual(KEPT);
  });
});

describe('a press on a menu of the menu bar', () => {
  test.each(['document', 'shadow'] as const)('moves the focus of the bar in a %s', (root) => {
    const { at, $ } = page(root);
    const run = (from: string, closes: boolean) => {
      $(from).focus();
      followPressedTrigger(
        $('.a .format'),
        closes ? () => $('.a .xlsx-scroller').focus() : undefined
      );
      return (at.activeElement as HTMLElement).className;
    };
    for (const from of ['.a .menu-row', '.a .edit', '.a .format']) {
      expect(run(from, false)).toBe('xlsx-menu-trigger format');
      expect(run(from, true)).toBe('xlsx-scroller');
    }
    // Focus outside the bar stays, such as an open cell edit or a field.
    for (const from of ['.a .list', '.a .field', '.host', '.b .edit'])
      for (const closes of [false, true]) {
        run(from, closes);
        expect(at.activeElement).toBe($(from));
      }
  });
});
