// The bodies of the adapter checks (`cases.ts`). Each one acts as a user does on the mounted
// adapter: it types in the formula bar or the cell editor, picks a cell of the grid, and presses
// a row of the Edit menu or a sheet tab, with the left or the right button. A press moves the focus
// as a browser does: only when no listener canceled the `mousedown`.

import { editingOf } from '../../../../packages/core/src/editor/editing-registry.ts';
import type { XlsxEditorInstance } from '../../../../packages/core/src/editor/editor-instance.ts';
import { cellPoint } from '../clipboard/rig.ts';
import { createInput } from '../submenu/input.ts';
import { BROKEN, COMPLETE, EMPTY_ARGUMENT, SHEETS, START, TYPED, VALUE } from './cases.ts';
import type { Fault } from './faults.ts';
import { insertText } from './mount.ts';

const BAR = 'textarea.xlsx-cell-content';
const CELL = '.xlsx-cell-editor';
const NAME = 'input.xlsx-sheet-rename';
const TAB_MENU = '.xlsx-sheet-menu';
type Kind = 'undo' | 'redo';

export const settle = async () => {
  for (let i = 0; i < 2; i += 1) {
    await new Promise((done) => requestAnimationFrame(done));
    await Bun.sleep(1);
  }
};

function createRig(e: XlsxEditorInstance, kind: Kind, fault: Fault | null) {
  const find = <T extends HTMLElement>(css: string): T => {
    const el = document.querySelector<T>(css);
    if (!el) throw new Error('no element');
    return el;
  };
  const grid = find('.xlsx-scroller');
  const input = createInput(grid);
  const revision = () => editingOf(e)?.target?.revision ?? Number.NaN;
  const first = revision();
  const trigger = () => find('[data-menu="edit"] > [role="menuitem"]');
  const row = (of: Kind) =>
    document.querySelector<HTMLElement>(`[role="menubar"] [data-slot="history.${of}"]`);
  const tab = (sheet: number) => find(`[role="tab"][data-sheet-index="${sheet}"]`);
  const fieldOf = (where: string) => find<HTMLTextAreaElement>(where === 'cell' ? CELL : BAR);
  const rig = {
    e,
    kind,
    row,
    tab,
    edits: () => revision() - first,
    focus(): string {
      const el = document.activeElement;
      if (el === grid) return 'grid';
      return el?.matches(BAR)
        ? 'bar'
        : el?.matches(CELL)
          ? 'cell'
          : el?.matches(NAME)
            ? 'name'
            : el?.closest(TAB_MENU)
              ? 'menu'
              : 'other';
    },
    seen(where: string) {
      const field = fieldOf(where);
      const caret = [field.selectionStart, field.selectionEnd];
      return { text: e.snapshot().editText, caret, focus: rig.focus() };
    },
    content: () => e.snapshot().activeCell?.content ?? '',
    /** The content of D1, after the reads of the outcome: it selects the cell. */
    stored: () => (e.setActiveSheet(0) && e.selectReference('D1') ? rig.content() : null),
    refusal: () => e.snapshot().refusal?.code ?? null,
    /** The text of the reason that an assistive tool reads on a part. */
    reason(el: HTMLElement | null): boolean {
      const id = el?.getAttribute('aria-describedby');
      return !!id && !!document.getElementById(id)?.textContent;
    },
    /** Open an edit of D1 in a field, and type `text`. */
    async type(where: string, text: string) {
      if (where === 'cell') e.beginEdit('', 'enter');
      else find<HTMLTextAreaElement>(BAR).focus();
      const field = fieldOf(where);
      for (const letter of text) insertText(field, letter);
      await settle();
    },
    /** A click on a cell of the grid, which picks it for the open formula. */
    async pick(rowIndex: number, col: number) {
      const point = cellPoint(document.body, rowIndex, col);
      if (!point) throw new Error('no cell');
      const init = { bubbles: true, cancelable: true, composed: true, pointerId: 1 };
      const place = { clientX: point.x, clientY: point.y, pointerType: 'mouse' };
      const stage = find('.xlsx-stage');
      stage.dispatchEvent(new PointerEvent('pointerdown', { ...init, ...place, buttons: 1 }));
      stage.dispatchEvent(new PointerEvent('pointerup', { ...init, ...place }));
      await settle();
    },
    /** The Edit menu, open, with the state of its two history rows. */
    async open(): Promise<string[]> {
      if (!row('undo')) await input.press(trigger());
      await settle();
      return (['undo', 'redo'] as const).map((of) => {
        const el = row(of);
        return !el ? 'none' : el.getAttribute('aria-disabled') === 'true' ? 'off' : 'on';
      });
    },
    async press() {
      await input.press(row(kind));
      await settle();
    },
    async key(key: string) {
      await input.key(key);
      await settle();
    },
    /** The undo key at the field with the keyboard. */
    async undoKey() {
      const init = { key: 'z', ctrlKey: true, bubbles: true, cancelable: true, composed: true };
      document.activeElement?.dispatchEvent(new KeyboardEvent('keydown', init));
      await settle();
    },
    trigger,
    async toView() {
      if (fault !== 'modeKept') e.setMode('view');
      await settle();
    },
    /**
     * A double-click: two presses, with the click count that a browser gives each one. Gives the
     * focus after each click, before the double-click event.
     */
    async double(sheet: number): Promise<string[]> {
      const clicks: string[] = [];
      const el = tab(sheet);
      const init = { bubbles: true, cancelable: true, composed: true };
      for (const detail of [1, 2]) {
        el.dispatchEvent(new PointerEvent('pointerdown', { ...init, pointerType: 'mouse' }));
        if (el.dispatchEvent(new MouseEvent('mousedown', { ...init, detail }))) el.focus();
        el.dispatchEvent(new PointerEvent('pointerup', { ...init, pointerType: 'mouse' }));
        el.dispatchEvent(new MouseEvent('mouseup', { ...init, detail }));
        el.dispatchEvent(new MouseEvent('click', { ...init, detail }));
        await settle();
        clicks.push(rig.focus());
      }
      el.dispatchEvent(new MouseEvent('dblclick', { ...init, detail: 2 }));
      await settle();
      return clicks;
    },
    /**
     * A right press on a tab. Gives the outcome: whether the menu of the page opens too, and the
     * rows of the menu of the tab, or none.
     */
    async rightPress(sheet: number) {
      const el = tab(sheet);
      const init = { bubbles: true, cancelable: true, composed: true, button: 2, clientX: 40 };
      el.dispatchEvent(
        new PointerEvent('pointerdown', { ...init, buttons: 2, pointerType: 'mouse' })
      );
      if (el.dispatchEvent(new MouseEvent('mousedown', { ...init, buttons: 2, detail: 1 })))
        el.focus();
      const page = el.dispatchEvent(new MouseEvent('contextmenu', { ...init, buttons: 2 }));
      el.dispatchEvent(new PointerEvent('pointerup', { ...init, pointerType: 'mouse' }));
      el.dispatchEvent(new MouseEvent('mouseup', { ...init, detail: 1 }));
      await settle();
      const rows = rig.menuRows();
      const states = rows.map((r) => (r.getAttribute('aria-disabled') === 'true' ? 'off' : 'on'));
      return { ...rig.tabs(), page, rows: states, focus: rig.focus() };
    },
    /** Put `name` in the open rename field, past the value that an adapter tracks on it. */
    rename(name: string): boolean {
      const field = document.querySelector<HTMLInputElement>(NAME);
      if (!field) return false;
      const { set } = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!;
      set!.call(field, name);
      field.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText' }));
      return true;
    },
    menuRows: () => [...document.querySelectorAll<HTMLElement>(`${TAB_MENU} [role="menuitem"]`)],
    /** Close the menu of a tab with Escape, when it is open. */
    async closeMenu() {
      if (rig.focus() === 'menu') await rig.key('Escape');
      return document.querySelector(TAB_MENU) === null;
    },
    /** The shown sheet, and the name in the field of an open rename. */
    tabs: () => ({
      sheet: e.snapshot().activeSheet,
      name: document.querySelector<HTMLInputElement>(NAME)?.value ?? null,
    }),
  };
  return rig;
}
type Rig = ReturnType<typeof createRig>;

/** Press a disabled history row, and read what it says and what the press did. */
async function refused(r: Rig) {
  const rows = await r.open();
  const reason = r.reason(r.row(r.kind));
  await r.press();
  return { rows, reason, open: r.row(r.kind) !== null, refusal: r.refusal(), edits: r.edits() };
}

/** The focus of a field that kept the keyboard at each step, else each place that had it. */
const kept = (steps: readonly string[]) => [...new Set(steps)].join('>');

/** An open formula with a picked reference, or with the reference that the undo key took out. */
async function picked(r: Rig, where: string, out = r.kind === 'redo') {
  await r.type(where, START);
  await r.pick(1, 1);
  // The key, not the menu: a fault of the menu or of a slot must not change the setup.
  if (out) await r.undoKey();
}

/** The outcome of a history row: the draft, then the rows of the menu when it opens again. */
async function stepped(r: Rig, where: string) {
  const seen = { closed: r.row(r.kind) === null, ...r.seen(where), edits: r.edits() };
  return { ...seen, next: await r.open() };
}

/** Close the menu of a tab, and read the focus after it. An open menu is no answer. */
const backFrom = async (r: Rig) => ((await r.closeMenu()) ? r.focus() : 'open');

/** The menu of the other tab in view mode, with a reason on each row. */
async function viewed(r: Rig) {
  await r.toView();
  const seen = await r.rightPress(1);
  const rows = r.menuRows();
  return { ...seen, reasons: rows.length > 0 && rows.every((row) => r.reason(row)) };
}

const BODIES: Readonly<Record<string, (r: Rig, arg: string) => Promise<unknown>>> = {
  async 'step.press'(r, where) {
    await picked(r, where);
    const rows = await r.open();
    await r.press();
    return { rows, ...(await stepped(r, where)) };
  },
  async 'step.keys'(r, where) {
    await picked(r, where);
    r.trigger().focus();
    await r.key('Enter');
    const rows = await r.open();
    // The focus is on the first row, Undo. Redo is the next one.
    if (r.kind === 'redo') await r.key('ArrowDown');
    if (document.activeElement !== r.row(r.kind)) return undefined;
    await r.key('Enter');
    return { rows, ...(await stepped(r, where)) };
  },
  async 'step.saved'(r) {
    if (!r.e.enterValue(VALUE).ok) return undefined;
    if (r.kind === 'redo') r.e.undo();
    await settle();
    const contents = [r.content()];
    const rows = await r.open();
    await r.press();
    contents.push(r.content());
    return { rows, contents, focus: r.focus(), next: await r.open() };
  },
  async 'step.none'(r) {
    if (r.kind === 'redo') await r.type('bar', TYPED);
    else await picked(r, 'bar', true);
    return { ...(await refused(r)), draft: r.e.snapshot().editText };
  },
  async 'step.view'(r) {
    if (r.kind === 'undo') await r.type('bar', COMPLETE);
    else if (!r.e.enterValue(VALUE).ok || !r.e.undo().ok) return undefined;
    await r.toView();
    return { ...(await refused(r)), content: r.content() };
  },
  async 'tab.renames'(r) {
    await r.double(1);
    return { ...r.tabs(), focus: r.focus(), edits: r.edits() };
  },
  async 'tab.commits'(r) {
    await r.type('bar', COMPLETE);
    await r.double(1);
    const seen = { ...r.tabs(), focus: r.focus(), edits: r.edits() };
    return { ...seen, content: r.stored() };
  },
  async 'tab.waits'(r, where) {
    await r.type(where, '=');
    await r.pick(1, 1);
    const clicks = await r.double(1);
    const seen = r.seen(where);
    // The refused rename gives the keyboard back to the field when the grid has it. So the end
    // alone does not show a click that gave the keyboard to the grid.
    const focus = kept([...clicks, seen.focus]);
    return { ...r.tabs(), ...seen, focus, refusal: r.refusal(), edits: r.edits() };
  },
  async 'tab.waits-shown'(r) {
    await r.type('bar', EMPTY_ARGUMENT);
    const caret = EMPTY_ARGUMENT.length - 1;
    (document.activeElement as HTMLTextAreaElement).setSelectionRange(caret, caret);
    await r.double(0);
    return { ...r.tabs(), ...r.seen('bar'), refusal: r.refusal(), edits: r.edits() };
  },
  async 'tab.view'(r) {
    await r.toView();
    const reason = r.reason(r.tab(1));
    await r.double(1);
    return { ...r.tabs(), focus: r.focus(), reason, edits: r.edits() };
  },
  async 'tab.view-formula'(r) {
    await r.type('bar', COMPLETE);
    await r.toView();
    const reason = r.reason(r.tab(0));
    await r.double(0);
    const seen = { ...r.tabs(), reason, edits: r.edits() };
    return { ...seen, content: r.stored() };
  },
  async 'menu.opens'(r) {
    const seen = await r.rightPress(1);
    return { ...seen, back: await backFrom(r), edits: r.edits() };
  },
  async 'menu.commits'(r) {
    await r.type('bar', COMPLETE);
    const seen = await r.rightPress(1);
    const after = { ...seen, back: await backFrom(r), edits: r.edits() };
    return { ...after, content: r.stored() };
  },
  async 'menu.picks'(r, where) {
    await r.type(where, '=');
    await r.pick(1, 1);
    const seen = { ...(await r.rightPress(1)), ...r.seen(where) };
    await r.pick(0, 0);
    return { ...seen, next: r.e.snapshot().editText, edits: r.edits() };
  },
  async 'menu.home'(r, where) {
    await r.type(where, '=');
    await r.pick(1, 1);
    // The editor, not the tab: a fault of the right press must not change the setup.
    if (!r.e.setActiveSheet(1)) return undefined;
    await settle();
    const seen = { ...(await r.rightPress(0)), draft: r.e.snapshot().editText };
    const closed = await r.closeMenu();
    return { ...seen, back: closed && r.seen(where), edits: r.edits() };
  },
  async 'menu.refused'(r) {
    await r.type('bar', BROKEN);
    const seen = await r.rightPress(1);
    return { ...seen, ...r.seen('bar'), refusal: r.refusal(), edits: r.edits() };
  },
  async 'menu.name-taken'(r) {
    await r.double(1);
    if (!r.rename(SHEETS[0])) return undefined;
    await settle();
    const seen = await r.rightPress(0);
    return { ...seen, refusal: r.refusal(), edits: r.edits() };
  },
  async 'menu.view'(r) {
    const seen = await viewed(r);
    return { ...seen, back: await backFrom(r), edits: r.edits() };
  },
  async 'menu.view-formula'(r) {
    await r.type('bar', COMPLETE);
    const seen = { ...(await viewed(r)), edits: r.edits() };
    return { ...seen, content: r.stored() };
  },
};

/** Run one adapter check on a ready editor with D1 selected and the focus on the grid. */
export async function runHostBody(
  e: XlsxEditorInstance,
  check: { readonly body: string; readonly arg?: string; readonly subject: string },
  fault: Fault | null
): Promise<unknown> {
  if (!e.selectReference('D1')) return undefined;
  e.focus();
  // The fault of the check, such as a `focus` that does nothing, must not change its setup.
  document.querySelector<HTMLElement>('.xlsx-scroller')?.focus();
  await settle();
  const kind = check.subject === 'redo' ? 'redo' : 'undo';
  return BODIES[check.body]?.(createRig(e, kind, fault), check.arg ?? '');
}
