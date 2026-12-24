// The bodies of the adapter checks (`cases.ts`). Each one acts as a user does on the mounted
// adapter: it types in the formula bar or the cell editor, picks a cell of the grid, and presses
// a row of the Edit menu or a sheet tab. A press moves the focus as a browser does: only when no
// listener canceled the `mousedown`.

import { editingOf } from '../../../../packages/core/src/editor/editing-registry.ts';
import type { XlsxEditorInstance } from '../../../../packages/core/src/editor/editor-instance.ts';
import { cellPoint } from '../clipboard/rig.ts';
import { createInput } from '../submenu/input.ts';
import { COMPLETE, EMPTY_ARGUMENT, START, TYPED, VALUE } from './cases.ts';
import type { Fault } from './faults.ts';
import { insertText } from './mount.ts';

const BAR = 'textarea.xlsx-cell-content';
const CELL = '.xlsx-cell-editor';
const NAME = 'input.xlsx-sheet-rename';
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
    /** A double-click: two presses, with the click count that a browser gives each one. */
    async double(sheet: number) {
      const el = tab(sheet);
      const init = { bubbles: true, cancelable: true, composed: true };
      for (const detail of [1, 2]) {
        el.dispatchEvent(new PointerEvent('pointerdown', { ...init, pointerType: 'mouse' }));
        if (el.dispatchEvent(new MouseEvent('mousedown', { ...init, detail }))) el.focus();
        el.dispatchEvent(new PointerEvent('pointerup', { ...init, pointerType: 'mouse' }));
        el.dispatchEvent(new MouseEvent('mouseup', { ...init, detail }));
        el.dispatchEvent(new MouseEvent('click', { ...init, detail }));
        await settle();
      }
      el.dispatchEvent(new MouseEvent('dblclick', { ...init, detail: 2 }));
      await settle();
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
    await r.double(1);
    return { ...r.tabs(), ...r.seen(where), refusal: r.refusal(), edits: r.edits() };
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
