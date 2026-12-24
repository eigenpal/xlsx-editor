// The toolbar focus probe, run in its own process because it registers a global DOM:
// `bun probe.ts react|vue source|faults`. For each check of the host (`cases.ts`) it mounts the
// real adapter over the generated workbook, sends the mouse and key events of the check
// (`../submenu/input.ts`), and reads what a user meets: the open layers of the toolbar, where the
// focus is, what the next key does, and what a press did to the workbook.
//
// `source` runs the sources as they are. `faults` loads the same sources with the switches of
// `faults.ts`: it runs each check with every switch off, and again with each fault of the check.
//
// It prints one JSON line of observations. It prints no workbook text other than the fixed values
// of the generated workbook, and no path. Any failure prints the code `probe-failed` only.

import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { spyOn } from 'bun:test';
import type { ChromeSlotId } from '@xlsx-editor.dev/core/editor';
import { editingOf } from '../../../../packages/core/src/editor/editing-registry.ts';
import type { XlsxEditorInstance } from '../../../../packages/core/src/editor/editor-instance.ts';
import { createInput } from '../submenu/input.ts';
import type { Host } from '../submenu/subjects.ts';
import {
  BAD_CODE,
  CODE,
  DATE,
  DRAFT,
  HEX,
  hostChecks,
  ordered,
  SWATCH,
  TYPED,
  UNREADABLE,
  type FocusCheck,
} from './cases.ts';
import { faultPlugin, setFault, type Fault } from './faults.ts';
import { mount, type Mounted } from './mount.ts';

if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

/** The engine that the adapters read. It loads after the faults, which patch two of its files. */
let core: typeof import('@xlsx-editor.dev/core/editor');

const settle = async () => {
  for (let i = 0; i < 4; i++) await Bun.sleep(2);
};

const KINDS = { pointerdown: 'press', focusin: 'focus', keydown: 'key' } as const;
type Live = Record<(typeof KINDS)[keyof typeof KINDS], number>;

/** The live capture listeners of the document, by the kind of their event. */
function watchDocument() {
  const { addEventListener: add, removeEventListener: remove } = document;
  const held = { pointerdown: new Set(), focusin: new Set(), keydown: new Set() };
  const of = (type: string, options: unknown) =>
    options === true && Object.hasOwn(held, type) ? held[type as keyof typeof held] : null;
  document.addEventListener = ((type: string, run: never, options: never) => {
    of(type, options)?.add(run);
    add.call(document, type, run, options);
  }) as typeof add;
  document.removeEventListener = ((type: string, run: never, options: never) => {
    of(type, options)?.delete(run);
    remove.call(document, type, run, options);
  }) as typeof remove;
  return {
    live: (): Live => ({
      press: held.pointerdown.size,
      focus: held.focusin.size,
      key: held.keydown.size,
    }),
    restore() {
      Object.assign(document, { addEventListener: add, removeEventListener: remove });
    },
  };
}

/** What the adapter asks the engine about the start of the number format dialog. */
function watchDialog() {
  const starts: boolean[] = [];
  const answers: boolean[] = [];
  const steps: string[] = [];
  const { numberFormatDialogStart, numberFormatDialogCurrent, numberFormatDialogApplyStep } = core;
  const spies = [
    spyOn(core, 'numberFormatDialogStart').mockImplementation((e) => {
      const start = numberFormatDialogStart(e);
      starts.push(start !== null);
      return start;
    }),
    spyOn(core, 'numberFormatDialogCurrent').mockImplementation((e, start) => {
      const now = numberFormatDialogCurrent(e, start);
      answers.push(now);
      return now;
    }),
    spyOn(core, 'numberFormatDialogApplyStep').mockImplementation((e, start, code) => {
      const step = numberFormatDialogApplyStep(e, start, code);
      steps.push(step.kind);
      return step;
    }),
  ];
  return { starts, answers, steps, restore: () => spies.forEach((spy) => spy.mockRestore()) };
}

interface Watches {
  readonly listeners: ReturnType<typeof watchDocument>;
  readonly dialog: ReturnType<typeof watchDialog>;
}

const LAYERS = {
  more: '.xlsx-toolbar-panel',
  list: '.xlsx-toolbar-list-popup',
  colors: '.xlsx-toolbar-color-popup',
  menu: '.xlsx-toolbar-menu',
  menubar: '[role="menubar"] [role="menu"]',
  dialog: '.xlsx-dialog',
};
const MORE = '.xlsx-toolbar-more > button';
const LIST = '[data-slot="number.format"]';
const FILL = '[data-slot="fill.color"]';
const BOLD = '[data-slot="font.bold"]';
const EDIT_MENU = '[role="menubar"] > [data-menu="edit"] > [role="menuitem"]';
const FORMAT_MENU = '[role="menubar"] > [data-menu="format"] > [role="menuitem"]';
const ZOOM = '[data-slot="view.zoomIn"]';
const DIALOG_BUTTON = '.xlsx-toolbar [data-slot="number.custom"]';

function createPage(m: Mounted, e: XlsxEditorInstance, fault: Fault | null, watches: Watches) {
  const grid = document.activeElement as HTMLElement;
  const input = createInput(grid);
  const find = <T extends HTMLElement>(css: string) => document.querySelector<T>(css);
  const revision = () => editingOf(e)?.target?.revision ?? Number.NaN;
  const first = revision();
  const focus = (): string => {
    const at = document.activeElement as HTMLElement | null;
    if (at === grid) return 'grid';
    if (at?.classList.contains('xlsx-cell-editor')) return 'editor';
    if (at?.classList.contains('xlsx-toolbar-color-hex')) return 'hex';
    if (at?.getAttribute('role') === 'option') return 'option';
    if (at?.matches('.xlsx-dialog input')) return 'code';
    if (at?.matches(MORE)) return 'more-button';
    if (at?.matches(EDIT_MENU)) return 'menu-trigger';
    return at?.dataset.slot ?? 'other';
  };
  const act = async <T>(run: Promise<T>): Promise<T> => {
    const out = await run;
    await settle();
    return out;
  };
  const state = (slot: ChromeSlotId) => core.toolbarCommandState(e.snapshot(), slot);
  const page = {
    e,
    m,
    fault,
    grid,
    find,
    dialog: watches.dialog,
    view: (): string => {
      const open = Object.entries(LAYERS).filter(([, css]) => find(css));
      return `${open.map(([name]) => name).join('+') || 'closed'} ${focus()}`;
    },
    layers: () => page.view().split(' ')[0]!,
    edits: () => revision() - first,
    value: (slot: ChromeSlotId) => state(slot).value,
    active: (slot: ChromeSlotId) => state(slot).active,
    content: () => e.snapshot().activeCell?.content ?? '',
    draft: () => (e.snapshot().editing ? e.snapshot().editText : null),
    refusal: () => e.snapshot().refusal?.code ?? null,
    press: (el: HTMLElement | null) => act(input.press(el)),
    pressAt: (css: string) => page.press(find(css)),
    hoverAt: (css: string) => act(input.move(find(css))),
    key: (key: string) => act(input.key(key)),
    async focusOn(css: string) {
      find(css)?.focus();
      await settle();
    },
    /** Type a key as a user does after a choice, and give the cell that it edits. */
    async next(): Promise<string | null> {
      await page.key(TYPED);
      const { editing, editText, selectionRef } = e.snapshot();
      return editing ? `${selectionRef}=${editText}` : null;
    },
    async select(row: number) {
      e.select({ row, col: 0 });
      await settle();
    },
    async type(css: string, text: string) {
      const field = find<HTMLInputElement>(css);
      if (!field) return;
      field.focus();
      // The setter of the element's class: an adapter that tracks the value sees a change.
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(field, text);
      field.dispatchEvent(new Event('input', { bubbles: true }));
      await settle();
    },
    /** Whether a part is disabled and names a reason that an assistive tool reads. */
    reason(css: string): boolean {
      const el = find(css);
      const id = el?.getAttribute('aria-describedby');
      const words = id ? document.getElementById(id)?.textContent : '';
      return el?.getAttribute('aria-disabled') === 'true' && !!words && el.title.includes(words);
    },
    /** View mode, unless the check leaves it out. */
    toView() {
      if (fault !== 'modeKept') e.setMode('view');
    },
    async openMore() {
      if (!find(LAYERS.more)) await page.pressAt(MORE);
    },
    /** Open the dialog from the number format list of the panel with the keyboard. */
    async openDialogByKey() {
      await page.openMore();
      await page.focusOn(LIST);
      const views: string[] = [];
      for (const key of ['ArrowDown', 'End', 'Enter']) {
        await page.key(key);
        views.push(page.view());
      }
      return views;
    },
    async apply(code: string) {
      await page.type('.xlsx-dialog input', code);
      await page.pressAt(APPLY);
    },
    live(): Live {
      const now = watches.listeners.live();
      return { press: now.press, focus: now.focus, key: now.key };
    },
  };
  return page;
}
type Page = ReturnType<typeof createPage>;
type Body = (p: Page, arg: string) => Promise<unknown>;

const APPLY = '.xlsx-dialog__footer .xlsx-dialog__button:last-child';
const CANCEL = '.xlsx-dialog__footer .xlsx-dialog__button:first-child';

const caret = (slot: string) => `[data-slot="${slot}"] + .xlsx-toolbar-colorsplit-caret`;
const swatchOf = (p: Page, hex: string) => p.find(`.xlsx-toolbar-swatch[data-color="${hex}"]`);

/** A part inside a popup: how its popup opens, where the part is, and what it writes. */
interface Inside {
  readonly trigger: string;
  item(p: Page): HTMLElement | null;
  /** What the user enters before the press. */
  before?(p: Page): Promise<void>;
  read(p: Page): unknown;
}
const INSIDE: Readonly<Record<string, Inside>> = {
  swatch: {
    trigger: caret('fill.color'),
    item: (p) => swatchOf(p, SWATCH),
    read: (p) => p.value('fill.color'),
  },
  clear: {
    trigger: caret('fill.color'),
    item: (p) => p.find('.xlsx-toolbar-color-clear'),
    read: (p) => p.value('fill.color'),
  },
  hex: {
    trigger: caret('fill.color'),
    item: (p) => p.find('.xlsx-toolbar-color-apply'),
    before: (p) => p.type('.xlsx-toolbar-color-hex', HEX),
    read: (p) => p.value('fill.color'),
  },
  list: {
    trigger: LIST,
    item: () =>
      [...document.querySelectorAll<HTMLElement>('[role="option"]')].find(
        (el) => el.textContent === DATE.label
      ) ?? null,
    read: (p) => p.value('number.format'),
  },
  menu: {
    trigger: '[data-group-menu="clear"]',
    item: (p) => p.find('.xlsx-toolbar-menu [data-slot="clear.contents"]'),
    read: (p) => p.content(),
  },
  more: {
    trigger: LIST,
    item: (p) => p.find('[data-list-more]'),
    read: (p) => p.value('number.format'),
  },
};

/** The buttons that open a popup, by the layer that they open. */
const BUTTONS: Readonly<Record<string, string>> = {
  more: MORE,
  list: LIST,
  colors: caret('fill.color'),
  menu: '[data-group-menu="clear"]',
};

/** Open a popup, move the keyboard into it, and press its button again. */
async function pressTwice(p: Page, layer: string) {
  await p.pressAt(BUTTONS[layer]!);
  await p.key('ArrowDown');
  const popup = p.find(LAYERS[layer as keyof typeof LAYERS]);
  const inside = popup?.contains(document.activeElement) === true;
  await p.pressAt(BUTTONS[layer]!);
  return { inside, at: p.view(), edits: p.edits(), next: await p.next() };
}

/** Open the popup of a part, from the panel when the bar has one. */
async function open(p: Page, part: Inside) {
  if (p.find(MORE)) await p.openMore();
  await p.pressAt(part.trigger);
  await part.before?.(p);
}

/** Open the dialog from its own button, with the keyboard or with the mouse. */
async function openDialog(p: Page, by: 'key' | 'mouse' = 'mouse') {
  if (by === 'mouse') return p.pressAt(DIALOG_BUTTON);
  await p.focusOn(DIALOG_BUTTON);
  await p.key('Enter');
}

/** Open the Edit menu with the keyboard: the focus goes to its first row. */
async function openEditMenu(p: Page) {
  await p.focusOn(EDIT_MENU);
  await p.key('ArrowDown');
}

/** Press Bold, and type the next key. */
async function pressBold(p: Page, views: string[]) {
  await p.pressAt(BOLD);
  const did = { views: [...views, p.view()], active: p.active('font.bold'), edits: p.edits() };
  return { ...did, next: await p.next() };
}

/** Press the button of the Edit menu, from the focus on `from` when there is one. */
async function pressMenu(p: Page, from: string | null, times: number, views: string[] = []) {
  if (from) {
    await p.focusOn(from);
    views.push(p.view());
  }
  for (let i = 0; i < times; i++) {
    await p.pressAt(EDIT_MENU);
    views.push(p.view());
  }
  return { views, edits: p.edits(), next: await p.next() };
}

/** Open the Edit menu with the keyboard, and press its button. */
async function closeMenu(p: Page) {
  await openEditMenu(p);
  return pressMenu(p, null, 1, [p.view()]);
}

/** Open the Format menu with the keyboard, and move the mouse over the Edit menu. */
async function hoverMenu(p: Page): Promise<string[]> {
  await p.focusOn(FORMAT_MENU);
  await p.key('ArrowDown');
  await p.hoverAt(EDIT_MENU);
  return [p.view()];
}

/** The dialog closes again, unless the fault keeps it open. */
async function openAndClose(p: Page) {
  await openDialog(p);
  if (p.fault !== 'keepOpen') await p.key('Escape');
}

const BODIES: Readonly<Record<string, Body>> = {
  'trigger.closes': pressTwice,
  'trigger.view': pressTwice,
  async 'trigger.refused'(p, arg) {
    const reason = p.reason(BUTTONS[arg]!);
    await p.pressAt(BUTTONS[arg]!);
    return { reason, at: p.view(), edits: p.edits(), refusal: p.refusal() };
  },
  async 'trigger.nested'(p) {
    await p.openMore();
    await p.pressAt(LIST);
    await p.key('ArrowDown');
    const views = [p.view()];
    for (const button of [LIST, MORE]) {
      await p.pressAt(button);
      views.push(p.view());
    }
    return { views, edits: p.edits() };
  },
  async 'bar.list'(p) {
    await p.focusOn(LIST);
    const views: string[] = [];
    for (const key of ['ArrowDown', 'Escape']) {
      await p.key(key);
      views.push(p.view());
    }
    return pressBold(p, views);
  },
  async 'bar.dialog'(p) {
    await openDialog(p, 'key');
    const views = [p.view()];
    await p.pressAt(CANCEL);
    return pressBold(p, [...views, p.view()]);
  },
  async 'bar.panel'(p) {
    await p.openDialogByKey();
    await p.pressAt(CANCEL);
    const views = [p.view()];
    await p.pressAt('[data-slot="alignment.center"]');
    return { views: [...views, p.view()], edits: p.edits() };
  },
  async 'bar.view'(p) {
    const before = p.e.snapshot().zoom;
    await p.focusOn(LIST);
    const views = [p.view()];
    await p.pressAt(ZOOM);
    views.push(p.view());
    const zoomed = p.e.snapshot().zoom > before;
    return { views, zoomed, edits: p.edits(), next: await p.next() };
  },
  'menupress.opens': (p) => pressMenu(p, LIST, 2),
  'menupress.view': (p) => pressMenu(p, LIST, 2),
  'menubutton.follows': (p) => pressMenu(p, FORMAT_MENU, 2),
  'menubutton.closes': closeMenu,
  'menubutton.view': closeMenu,
  async 'menuhover.keys'(p) {
    const views = await hoverMenu(p);
    await p.key('ArrowDown');
    return pressMenu(p, null, 1, [...views, p.view()]);
  },
  'menuhover.view': async (p) => pressMenu(p, null, 1, await hoverMenu(p)),
  async 'part.applies'(p, arg) {
    const part = INSIDE[arg]!;
    await open(p, part);
    await p.press(part.item(p));
    return { at: p.view(), edits: p.edits(), value: part.read(p), next: await p.next() };
  },
  async 'part.closes'(p, arg) {
    const part = INSIDE[arg]!;
    await open(p, part);
    const layers = [p.layers()];
    p.toView();
    await settle();
    layers.push(p.layers());
    const shown = part.item(p) !== null;
    await p.pressAt(part.trigger);
    layers.push(p.layers());
    return { layers, shown, edits: p.edits() };
  },
  async 'part.late'(p, arg) {
    const part = INSIDE[arg]!;
    // A1 holds a value, so Clear contents has one to remove.
    if (arg === 'menu') await p.select(0);
    await open(p, part);
    const item = part.item(p);
    const before = part.read(p);
    // A fill for the part that removes one.
    if (arg === 'clear') return lateClear(p);
    p.toView();
    const pressed = item?.isConnected === true;
    item?.click();
    await settle();
    return {
      pressed,
      changed: part.read(p) !== before,
      dialog: p.find(LAYERS.dialog) !== null,
      edits: p.edits(),
    };
  },
  async 'button.stays'(p) {
    await p.openMore();
    const slots = ['alignment.center', 'font.bold'] as const;
    const views: string[] = [];
    for (const slot of slots) {
      await p.pressAt(`[data-slot="${slot}"]`);
      views.push(p.view());
    }
    return { views, active: slots.map((slot) => p.active(slot)), edits: p.edits() };
  },
  async 'button.types'(p) {
    await p.pressAt('[data-slot="font.bold"]');
    const seen = { at: p.view(), active: p.active('font.bold'), edits: p.edits() };
    return { ...seen, next: await p.next() };
  },
  async 'button.refused'(p) {
    await p.openMore();
    const button = '[data-slot="font.bold"]';
    const reason = p.reason(button);
    await p.pressAt(button);
    const seen = { at: p.view(), active: p.active('font.bold'), edits: p.edits() };
    return { ...seen, reason, refusal: p.refusal() };
  },
  async 'button.zooms'(p) {
    await p.openMore();
    const before = p.e.snapshot().zoom;
    await p.pressAt(ZOOM);
    return { at: p.view(), zoomed: p.e.snapshot().zoom > before, edits: p.edits() };
  },
  async 'main.applies'(p) {
    await p.openMore();
    await p.pressAt(FILL);
    const seen = { at: p.view(), edits: p.edits(), value: p.value('fill.color') };
    return { ...seen, next: await p.next() };
  },
  async 'main.last'(p) {
    await p.pressAt(caret('fill.color'));
    await p.press(swatchOf(p, SWATCH));
    const values = [p.value('fill.color')];
    await p.select(2);
    await p.pressAt(FILL);
    values.push(p.value('fill.color'));
    return { at: p.view(), values, edits: p.edits(), next: await p.next() };
  },
  async 'main.refused'(p) {
    await p.openMore();
    const reason = p.reason(FILL);
    await p.pressAt(FILL);
    const seen = { at: p.view(), value: p.value('fill.color'), edits: p.edits() };
    return { ...seen, reason, refusal: p.refusal() };
  },
  async 'swatch.font'(p) {
    await p.pressAt(caret('font.color'));
    await p.press(swatchOf(p, SWATCH));
    const seen = { at: p.view(), edits: p.edits(), value: p.value('font.color') };
    return { ...seen, next: await p.next() };
  },
  async 'clear.fill'(p) {
    await p.openMore();
    await p.pressAt(FILL);
    const values = [p.value('fill.color')];
    await open(p, INSIDE.clear!);
    await p.press(INSIDE.clear!.item(p));
    values.push(p.value('fill.color'));
    return { at: p.view(), values, edits: p.edits(), next: await p.next() };
  },
  async 'hex.unfinished'(p) {
    await p.openMore();
    await p.pressAt(caret('fill.color'));
    const field = '.xlsx-toolbar-color-hex';
    const button = () => INSIDE.hex!.item(p) as HTMLButtonElement | null;
    await p.type(field, HEX.slice(0, 5));
    const disabled = [button()?.disabled];
    const view = p.view();
    await p.type(field, HEX);
    disabled.push(button()?.disabled);
    await p.press(button());
    return { disabled, view, at: p.view(), value: p.value('fill.color') };
  },
  async 'list.draft'(p) {
    if (!p.e.beginEdit(DRAFT).ok) return undefined;
    await settle();
    await open(p, INSIDE.list!);
    await p.press(INSIDE.list!.item(p));
    const seen = { at: p.view(), content: p.content(), value: p.value('number.format') };
    return { ...seen, edits: p.edits(), next: await p.next() };
  },
  async 'list.unreadable'(p) {
    if (!p.e.beginEdit(UNREADABLE).ok) return undefined;
    await settle();
    await open(p, INSIDE.list!);
    await p.press(INSIDE.list!.item(p));
    const seen = { at: p.view(), draft: p.draft(), edits: p.edits() };
    p.e.cancelEdit();
    return { ...seen, value: p.value('number.format') };
  },
  async 'menu.clears'(p) {
    await p.select(0);
    await open(p, INSIDE.menu!);
    await p.press(INSIDE.menu!.item(p));
    const seen = { at: p.view(), edits: p.edits(), content: p.content() };
    return { ...seen, next: await p.next() };
  },
  async 'more.mouse'(p) {
    await open(p, INSIDE.more!);
    const views = [p.view()];
    await p.press(INSIDE.more!.item(p));
    views.push(p.view());
    await p.pressAt(CANCEL);
    return { views, at: p.view(), edits: p.edits(), next: await p.next() };
  },
  async 'more.keyboard'(p) {
    const views = await p.openDialogByKey();
    await p.key('Escape');
    return { views: [...views, p.view()], edits: p.edits() };
  },
  async 'more.unreadable'(p) {
    if (!p.e.beginEdit(UNREADABLE).ok) return undefined;
    await settle();
    await open(p, INSIDE.more!);
    const views = [p.view()];
    await p.press(INSIDE.more!.item(p));
    return { views: [...views, p.view()], draft: p.draft(), edits: p.edits() };
  },
  async 'opener.mouse'(p) {
    await openDialog(p);
    const view = p.view();
    await p.pressAt(CANCEL);
    const seen = { view, at: p.view(), starts: p.dialog.starts, edits: p.edits() };
    return { ...seen, next: await p.next() };
  },
  async 'opener.keyboard'(p) {
    await openDialog(p, 'key');
    const views = [p.view()];
    await p.pressAt(CANCEL);
    return { views: [...views, p.view()], starts: p.dialog.starts };
  },
  async 'opener.refused'(p) {
    const reason = p.reason(DIALOG_BUTTON);
    await openDialog(p);
    const seen = { at: p.view(), starts: p.dialog.starts, edits: p.edits() };
    return { ...seen, reason, refusal: p.refusal() };
  },
  async 'escape.nested'(p) {
    await p.openMore();
    await p.focusOn(LIST);
    const views: string[] = [];
    for (const key of ['ArrowDown', 'Escape', 'Escape']) {
      await p.key(key);
      views.push(p.view());
    }
    return { views, edits: p.edits() };
  },
  async 'escape.draft'(p) {
    if (!p.e.beginEdit(DRAFT).ok) return undefined;
    await settle();
    await p.pressAt(LIST);
    const views = [p.view()];
    await p.key('Escape');
    return { views: [...views, p.view()], draft: p.draft() };
  },
  async 'escape.dialog'(p) {
    const views = (await p.openDialogByKey()).slice(-1);
    for (let i = 0; i < 2; i++) {
      await p.key('Escape');
      views.push(p.view());
    }
    return { views };
  },
  async 'escape.view'(p) {
    await p.openMore();
    const views = [p.view()];
    await p.key('Escape');
    views.push(p.view());
    await p.key('ArrowDown');
    return { views, cell: p.e.snapshot().selectionRef };
  },
  async 'outside.grid'(p) {
    await open(p, INSIDE.list!);
    const views = [p.view()];
    // The popup of the list, beside its rows.
    await p.pressAt('.xlsx-toolbar-list');
    views.push(p.view());
    await p.press(p.grid);
    return { views: [...views, p.view()] };
  },
  async 'outside.dialog'(p) {
    const views = (await p.openDialogByKey()).slice(-1);
    await p.pressAt(CANCEL);
    views.push(p.view());
    await p.press(p.grid);
    return { views: [...views, p.view()] };
  },
  async 'outside.host-modal'(p) {
    const modal = document.createElement('div');
    modal.setAttribute('aria-modal', 'true');
    // The modal keeps the focus where it is, as the toolbar does: only the press can close.
    modal.addEventListener('mousedown', (event) => event.preventDefault());
    document.body.append(modal);
    try {
      await p.openMore();
      const views = [p.view()];
      await p.press(modal);
      return { views: [...views, p.view()] };
    } finally {
      modal.remove();
    }
  },
  async 'outside.view'(p) {
    await p.openMore();
    const views = [p.view()];
    await p.pressAt('.xlsx-toolbar-heading');
    views.push(p.view());
    await p.press(p.grid);
    return { views: [...views, p.view()] };
  },
  async 'popup.listens'(p) {
    const count = counter(p);
    await p.pressAt(LIST);
    const live = count();
    const views = [p.view()];
    await p.press(p.grid);
    return { live, views: [...views, p.view()] };
  },
  async 'popup.nested'(p) {
    const count = counter(p);
    const seen = { press: [] as number[], views: [] as string[] };
    for (const step of [() => p.openMore(), () => p.pressAt(LIST), () => p.pressAt(LIST)]) {
      await step();
      seen.press.push(count().press);
      seen.views.push(p.view());
    }
    return seen;
  },
  async 'popup.stops'(p) {
    const count = counter(p);
    await open(p, INSIDE.list!);
    await p.press(INSIDE.list!.item(p));
    return { live: count(), at: p.view() };
  },
  async 'popup.unmounted'(p) {
    const count = counter(p);
    await open(p, INSIDE.list!);
    const opened = count().press;
    await p.m.removeBar();
    const live = count();
    await p.key('ArrowDown');
    const { status, selectionRef } = p.e.snapshot();
    return { open: opened, live, status, cell: selectionRef };
  },
  async 'menubar.press'(p) {
    const count = counter(p);
    await openEditMenu(p);
    const seen = { live: count(), views: [p.view()] };
    await p.pressAt(BOLD);
    seen.views.push(p.view());
    const did = { active: p.active('font.bold'), edits: p.edits() };
    return { ...seen, ...did, next: await p.next() };
  },
  async 'menubar.next'(p) {
    const count = counter(p);
    await openEditMenu(p);
    const seen = { live: [count()], views: [p.view()] };
    await p.key('ArrowRight');
    seen.live.push(count());
    seen.views.push(p.view());
    return seen;
  },
  async 'menubar.stops'(p) {
    const count = counter(p);
    await openEditMenu(p);
    await p.pressAt(BOLD);
    const live = count();
    const views = [p.view()];
    await p.focusOn(EDIT_MENU);
    views.push(p.view());
    await p.pressAt(BOLD);
    return { live, views: [...views, p.view()], edits: p.edits() };
  },
  async 'menubar.escape'(p) {
    await openEditMenu(p);
    await p.pressAt(BOLD);
    const next = await p.next();
    await p.key('Escape');
    return { next, at: p.view(), draft: p.draft(), edits: p.edits() };
  },
  async 'menubar.unmounted'(p) {
    const count = counter(p);
    // A press opens the menu and leaves the keyboard in the grid, which stays.
    await p.pressAt(EDIT_MENU);
    const opened = count();
    await p.m.removeBar();
    const live = count();
    await p.key('ArrowDown');
    return { open: opened, live, status: p.e.snapshot().status, next: await p.next() };
  },
  async 'frame.holds'(p) {
    const native = () => p.find<HTMLDialogElement>(LAYERS.dialog)?.open === true;
    await openDialog(p, 'key');
    const seen = { views: [p.view()], open: [native()] };
    // A refused Apply keeps the dialog, with its reason.
    await p.apply(BAD_CODE);
    seen.views.push(p.view());
    seen.open.push(native());
    return { ...seen, problem: !!p.find('.xlsx-dialog [role="alert"]')?.textContent };
  },
  async 'frame.cancel'(p) {
    await openDialog(p, 'key');
    const dialog = p.find<HTMLDialogElement>(LAYERS.dialog);
    const moves: string[] = [];
    const watch = (event: Event) =>
      void moves.push((event.target as HTMLElement).dataset.slot ?? 'other');
    document.addEventListener('focusin', watch);
    try {
      await p.key('Escape');
    } finally {
      document.removeEventListener('focusin', watch);
    }
    return { at: p.view(), open: dialog?.open, moves, edits: p.edits() };
  },
  async 'frame.apply'(p) {
    const view = (await p.openDialogByKey()).at(-1);
    await p.apply(CODE);
    const seen = { view, at: p.view(), edits: p.edits(), value: p.value('number.custom') };
    return { ...seen, next: await p.next() };
  },
  async 'current.view'(p) {
    await openDialog(p);
    const views = [p.view()];
    p.toView();
    await settle();
    // One answer for each run of equal answers: an adapter can ask more than once.
    const answers = p.dialog.answers.filter((now, i, all) => now !== all[i - 1]);
    return { views: [...views, p.view()], answers, edits: p.edits() };
  },
  async 'current.closed'(p) {
    await openAndClose(p);
    const before = p.dialog.answers.length;
    await changes(p);
    return { reads: p.dialog.answers.length - before, at: p.view() };
  },
  async 'apply.steps'(p) {
    await openDialog(p);
    await p.pressAt(APPLY);
    await openDialog(p);
    await p.apply(BAD_CODE);
    await p.type('.xlsx-dialog input', CODE);
    p.toView();
    p.find(APPLY)?.click();
    await settle();
    return { steps: p.dialog.steps, at: p.view(), edits: p.edits() };
  },
  async 'apply.closed'(p) {
    await openAndClose(p);
    await p.key('Enter');
    return { steps: p.dialog.steps, at: p.view() };
  },
  async 'start.late'(p) {
    await openDialog(p);
    const views = [p.view()];
    await p.key('Escape');
    p.toView();
    p.find(DIALOG_BUTTON)?.click();
    await settle();
    const held = p.dialog.starts.filter(Boolean).length;
    return { held, views: [...views, p.view()] };
  },
  async 'start.closed'(p) {
    if (p.fault === 'keepOpen') await openDialog(p);
    await changes(p);
    return { starts: p.dialog.starts, at: p.view() };
  },
};

/** The press on No fill, over a cell with a fill, in the turn that brings view mode. */
async function lateClear(p: Page) {
  const { clear } = INSIDE;
  await p.press(swatchOf(p, SWATCH));
  const edits = p.edits();
  await open(p, clear!);
  const item = clear!.item(p);
  p.toView();
  const pressed = item?.isConnected === true;
  item?.click();
  await settle();
  const changed = clear!.read(p) !== SWATCH;
  return { pressed, changed, dialog: p.find(LAYERS.dialog) !== null, edits: p.edits() - edits };
}

/** The listeners that came since the call. */
function counter(p: Page) {
  const before = p.live();
  return (): Live => {
    const now = p.live();
    return {
      press: now.press - before.press,
      focus: now.focus - before.focus,
      key: now.key - before.key,
    };
  };
}

/** Changes that a dialog follows while it is open, and that write nothing. */
async function changes(p: Page) {
  for (const zoom of [1.5, 1]) {
    p.e.setZoom(zoom);
    await settle();
  }
}

/** Run one check in a fresh editor. A failed setup observes nothing. */
async function runCheck(host: Host, check: FocusCheck, fault: Fault | null): Promise<unknown> {
  setFault(fault);
  const watches: Watches = { listeners: watchDocument(), dialog: watchDialog() };
  let m: Mounted | null = null;
  try {
    // A part inside a popup opens in edit mode, and the check brings view mode.
    const opensInView = /(?:refused|zooms|view)$/.test(check.body) && check.state === 'read-only';
    m = await mount(host, { mode: opensInView ? 'view' : 'edit', layout: check.layout });
    for (let i = 0; i < 2000 && m.editor()?.snapshot().status !== 'ready'; i++) await Bun.sleep(5);
    const e = m.editor();
    if (e?.snapshot().status !== 'ready' || !e.select({ row: 1, col: 0 })) return undefined;
    e.focus();
    await settle();
    return ordered(await BODIES[check.body]?.(createPage(m, e, fault, watches), check.arg ?? ''));
  } finally {
    m?.unmount();
    watches.dialog.restore();
    watches.listeners.restore();
    setFault(null);
  }
}

async function main(host: string | undefined, run: string | undefined) {
  if ((host !== 'react' && host !== 'vue') || (run !== 'source' && run !== 'faults'))
    throw new Error('unknown run');
  const patched = run === 'faults' ? faultPlugin(host) : null;
  if (patched) Bun.plugin(patched.plugin);
  core = await import('@xlsx-editor.dev/core/editor');
  const observed: Record<string, unknown> = {};
  const faults: Record<string, Record<string, unknown>> = {};
  for (const check of hostChecks(host)) {
    observed[check.check] = await runCheck(host, check, null);
    if (!patched) continue;
    const own: Record<string, unknown> = {};
    for (const fault of check.faults) own[fault] = await runCheck(host, check, fault);
    faults[check.check] = own;
  }
  if (patched && !patched.loaded()) throw new Error('the faults did not load');
  return { schema: 1, host, run, observed, faults };
}

if (import.meta.main) {
  let line: string;
  try {
    line = JSON.stringify(await main(process.argv[2], process.argv[3]));
  } catch (error) {
    if (process.env.TOOLBAR_FOCUS_PROBE_DEBUG) console.error(error);
    line = JSON.stringify({ schema: 1, error: 'probe-failed' });
  }
  // The process ends here: an adapter may still hold scheduled work for the global DOM.
  await new Promise((done) => process.stdout.write(line + '\n', () => done(null)));
  process.exit(0);
}
