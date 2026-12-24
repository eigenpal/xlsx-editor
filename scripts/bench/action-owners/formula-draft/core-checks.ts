// The core checks of the open formula edit (`cases.ts`): the real editor and one formula bar field
// in a window of its own, with no adapter and no global DOM. They run in the runner's own process
// on every call. A check that throws observes nothing.

import { Window } from 'happy-dom';
import {
  createXlsxEditor,
  flushEditor,
} from '../../../../packages/core/src/editor/create-editor.ts';
import { editingOf } from '../../../../packages/core/src/editor/editing-registry.ts';
import { bindFormulaField } from '../../../../packages/core/src/editor/formula-binding.ts';
import {
  hiddenLines,
  NO_FACTS,
  sheetFacts,
  type SheetFacts,
} from '../../../../packages/core/src/editor/sheet-facts.ts';
import { sheetIndex, xmlPartOf } from '../../../../packages/core/src/store/index.ts';
import { trackSubscriptions } from '../../action/subscriptions.ts';
import { cellPoint, substituteFonts } from '../clipboard/rig.ts';
import { coreChecks, draftBook, MANY_ROWS, type DraftCheck, type Fault } from './cases.ts';
import { watchListeners } from './listeners.ts';
import { createMeter } from './meter.ts';
import { OPEN_CALL, TWO_PLACES } from './offer-cases.ts';

const D2 = { row: 1, col: 3 };
const DRAFT = 'formula-draft';

async function createRig(check: DraftCheck, fault: Fault | null, rows?: number, height = 400) {
  const win = new Window({ width: 1000, height: 800 });
  const doc = win.document as unknown as Document;
  const W = win as unknown as typeof globalThis;
  const listeners = watchListeners(doc, check.watched, fault);
  const host = doc.createElement('div');
  const bar = doc.createElement('textarea');
  doc.body.append(host, bar);
  let top = 100;
  bar.getBoundingClientRect = () => new W.DOMRect(100, top, 300, 20);
  const editor = createXlsxEditor({ fonts: substituteFonts() });
  const tracker = trackSubscriptions(editor);
  const { subscribe } = editor;
  let attaching = false;
  // A fault of a DOM listener leaves the subscription alone, so the check meets its own listener.
  const own = check.watched.type === 'subscribe' ? fault : null;
  // The faults stand before the tracker, so its counts are the ones of the editor.
  Object.defineProperty(editor, 'subscribe', {
    configurable: true,
    writable: true,
    value: (run: () => void) => {
      if (!attaching) return subscribe.call(editor, run);
      if (own === 'deaf') return () => {};
      const off = subscribe.call(editor, run);
      return own === 'keep' ? () => {} : off;
    },
  });
  const attach = () => {
    attaching = true;
    tracker.as(DRAFT, () => editor.attach(host));
    attaching = false;
    const scroller = host.querySelector('.xlsx-scroller')!;
    Object.defineProperty(scroller, 'clientWidth', { get: () => 900 });
    Object.defineProperty(scroller, 'clientHeight', { get: () => height });
    flushEditor(editor);
  };
  attach();
  const opened = await editor.load(draftBook(rows));
  if (opened.status !== 'ready') throw new Error('the workbook did not open');
  flushEditor(editor);
  // The field shows the snapshot and gives its text to the editor, as an adapter does.
  const show = () => {
    const { editText, activeCell } = editor.snapshot();
    const text = editText ?? activeCell?.content ?? '';
    if (bar.value !== text) bar.value = text;
  };
  editor.subscribe(show);
  bar.addEventListener('input', () => void editor.setEditText(bar.value));
  bindFormulaField(editor, null, bar);
  const meter = createMeter(editor);

  const rig = {
    editor,
    host,
    bar,
    doc,
    fault,
    arg: check.arg,
    attach,
    meter,
    listeners,
    moveBar: (to: number) => void (top = to),
    subscriptions: () => tracker.byCaller().get(DRAFT)?.active ?? 0,
    count: (css: string) => doc.querySelectorAll(css).length,
    find: (css: string) => doc.querySelector<HTMLElement>(css),
    /** Type `text` at the end of `field`, one input event for each character. */
    insert(field: HTMLTextAreaElement, text: string) {
      for (const letter of text) {
        field.value += letter;
        field.setSelectionRange(field.value.length, field.value.length);
        field.dispatchEvent(new W.InputEvent('input', { bubbles: true, inputType: 'insertText' }));
      }
      flushEditor(editor);
    },
    /** Select D2, and type `text` in the bar. */
    type(text: string) {
      if (!editor.select(D2)) throw new Error('no cell');
      flushEditor(editor);
      bar.focus();
      rig.insert(bar, text);
    },
    /** Select D2, and type `text` in its cell editor. */
    typeInCell(text: string): HTMLTextAreaElement {
      const cell = host.querySelector<HTMLTextAreaElement>('.xlsx-cell-editor');
      if (!cell || !editor.select(D2) || !editor.beginEdit('', 'enter').ok)
        throw new Error('no cell editor');
      flushEditor(editor);
      rig.insert(cell, text);
      return cell;
    },
    /** Send a key to the cell editor, and give the draft after it. */
    key(key: string, ctrlKey = false): string | null {
      const cell = host.querySelector('.xlsx-cell-editor')!;
      const init = { key, ctrlKey, bubbles: true, cancelable: true };
      meter.around(() => void cell.dispatchEvent(new W.KeyboardEvent('keydown', init)));
      flushEditor(editor);
      return editor.snapshot().editText;
    },
    send(target: EventTarget, type: string) {
      return meter.around(() => target.dispatchEvent(new W.Event(type)));
    },
    pointer(type: string, row: number, col: number) {
      const at = cellPoint(host, row, col);
      const stage = host.querySelector('.xlsx-stage');
      if (!at || !stage) throw new Error('no cell');
      const place = { clientX: at.x, clientY: at.y, buttons: 1, button: 0, pointerId: 1 };
      const init = { bubbles: true, cancelable: true, pointerType: 'mouse', ...place };
      meter.around(() => void stage.dispatchEvent(new W.PointerEvent(type, init)));
    },
    frame: () => new Promise((done) => W.requestAnimationFrame(done)),
    window: W,
    /** Close the editor and take the field away, as an adapter does when it unmounts. */
    close() {
      bindFormulaField(editor, bar, null);
      editor.destroy();
    },
    async end() {
      editor.destroy();
      listeners.restore();
      await win.happyDOM.close();
    },
  };
  return rig;
}
type Rig = Awaited<ReturnType<typeof createRig>>;
type Body = (r: Rig) => unknown;

const FORMULA = '=B1+C3';
/** The text of a check that needs no formula, or the formula that `swap` gives it. */
const plain = (r: Rig) => (r.fault === 'swap' ? FORMULA : 'B1');

/** The marked reference at each caret, after the document tells that the selection changed. */
function marksAt(r: Rig): string[] {
  const seen = [2, 5].map((caret) => {
    r.bar.setSelectionRange(caret, caret);
    r.send(r.doc, 'selectionchange');
    return r.find('.xlsx-formula-ink-mark--active')?.textContent;
  });
  return seen.filter((text) => text !== undefined);
}

/** The outlines before and after another part of the page changes the draft. */
function outlinesOf(r: Rig, first: string, next: string): number[] {
  r.type(first);
  const before = r.count('.xlsx-formula-outline');
  r.meter.start();
  r.meter.around(() => r.editor.setEditText(next));
  return [before, r.count('.xlsx-formula-outline')];
}

/** How far the marks move when the field scrolls by 30 pixels, or null with no marks. */
function scrolled(r: Rig): number | null {
  r.bar.scrollLeft = 30;
  r.send(r.bar, 'scroll');
  const moved = /translate\((-?\d+)px/.exec(
    r.find('.xlsx-formula-ink-text')?.style.transform ?? ''
  );
  return moved ? Number(moved[1]) : null;
}

/** How far the function list moves when the field moves by 100 pixels, or null with no list. */
async function resized(r: Rig): Promise<number | null> {
  const top = () => Number.parseFloat(r.find('.xlsx-formula-menu')?.style.top ?? '');
  const before = top();
  r.moveBar(200);
  r.send(r.window, 'resize');
  await r.frame();
  return Number.isNaN(before) ? null : top() - before;
}

/** The listeners before and after the editor closes, and what the event does after it. */
function closed(r: Rig, target: EventTarget, type: string) {
  const before = r.listeners.live();
  r.close();
  const heard = r.listeners.heard();
  r.send(target, type);
  return {
    live: [before, r.listeners.live()],
    heard: r.listeners.heard() - heard,
    layers: r.count('.xlsx-formula-ink, .xlsx-formula-menu'),
  };
}

/**
 * Watch the facts of the shown sheet at its revision now. `sheetFacts` keeps one object for each
 * index, and `sheetIndex` one index for each part, so a key reads this very object only through
 * both. In a draft, only a pick at the edge of the data asks for a line. The result gives the lines
 * that were read since the last call. `blind` puts no cell in each line.
 */
function watchFacts(r: Rig): () => string[] {
  const { pkg, entry } = editingOf(r.editor)!.target!;
  const part = xmlPartOf(pkg, entry.partName);
  if (!part) throw new Error('no worksheet part');
  const facts = sheetFacts(sheetIndex(part)) as {
    -readonly [K in keyof SheetFacts]: SheetFacts[K];
  };
  const { column, row } = facts;
  const from = r.fault === 'blind' ? NO_FACTS : { column, row };
  let lines: string[] = [];
  facts.column = (col) => {
    lines.push(`column ${String.fromCharCode(65 + col)}`);
    return from.column(col);
  };
  facts.row = (at) => {
    lines.push(`row ${at + 1}`);
    return from.row(at);
  };
  return () => {
    const seen = lines;
    lines = [];
    return seen;
  };
}

const offers = (r: Rig) => r.count('.xlsx-formula-menu-offer');

/** Type a formula in the cell editor of D2, and press Enter, which refuses it. */
function refuse(r: Rig, text: string): void {
  r.typeInCell(text);
  if (r.key('Enter') !== text) throw new Error('no refused formula');
}

/** Press Escape in the refused `text`. */
function escaped(r: Rig, text: string) {
  refuse(r, text);
  const before = offers(r);
  r.meter.start();
  const draft = r.key('Escape');
  const cost = r.meter.read();
  const counts = [before, offers(r)];
  return { draft, offers: counts, live: r.listeners.live(), cost, writes: cost.writes };
}

/** Click `button`, or nothing when there is no offer. */
function clicked(r: Rig, button = r.find(`.xlsx-formula-menu-${r.arg}`), before = offers(r)) {
  const heard = r.listeners.heard();
  r.meter.start();
  const click = new r.window.MouseEvent('click', { bubbles: true, cancelable: true });
  r.meter.around(() => void button?.dispatchEvent(click));
  flushEditor(r.editor);
  const cost = r.meter.read();
  return {
    draft: r.editor.snapshot().editText,
    offers: [before, offers(r)],
    added: r.listeners.live(),
    heard: r.listeners.heard() - heard,
    cost,
    writes: cost.writes,
  };
}

/** The parts of an observation that the check does not name go. */
const only = <T extends object>(seen: T, ...keys: (keyof T)[]) =>
  Object.fromEntries(keys.map((key) => [key, seen[key]]));

const OFFER_BODIES: Readonly<Record<string, Body>> = {
  'offer-listen.active': (r) => only(escaped(r, OPEN_CALL), 'draft', 'offers', 'live', 'cost'),
  'offer-listen.inactive': (r) =>
    only(
      escaped(r, r.fault === 'swap' ? OPEN_CALL : TWO_PLACES),
      'draft',
      'offers',
      'live',
      'writes'
    ),
  'offer-listen.reopened'(r) {
    r.editor.detach();
    r.attach();
    return only(escaped(r, OPEN_CALL), 'draft', 'offers', 'live');
  },
  'offer-listen.disposed'(r) {
    refuse(r, OPEN_CALL);
    return closed(r, r.bar, 'keydown');
  },
  'offer-click.active'(r) {
    refuse(r, OPEN_CALL);
    return only(clicked(r), 'draft', 'offers', 'added', 'heard', 'cost');
  },
  'offer-click.inactive'(r) {
    refuse(r, r.fault === 'swap' ? OPEN_CALL : TWO_PLACES);
    return only(clicked(r), 'draft', 'offers', 'added', 'heard', 'writes');
  },
  'offer-click.reopened'(r) {
    refuse(r, OPEN_CALL);
    r.key('Escape');
    if (offers(r) !== 0 || r.key('Enter') !== OPEN_CALL) throw new Error('no second refusal');
    return only(clicked(r), 'draft', 'offers', 'added', 'heard', 'writes');
  },
  'offer-click.disposed'(r) {
    refuse(r, OPEN_CALL);
    const button = r.find(`.xlsx-formula-menu-${r.arg}`);
    const before = offers(r);
    if (r.fault !== 'swap') r.close();
    return only(clicked(r, button, before), 'draft', 'offers', 'heard', 'writes');
  },
};

/** Write two numbers before measuring the lookups of the formula that follows them. */
function amounts(r: Rig): void {
  for (const row of [1, 2]) {
    if (!r.editor.enterValue('4', { row, col: 4 }).ok) throw new Error('no input');
  }
  flushEditor(r.editor);
}

function formulas(r: Rig): void {
  for (const row of [1, 2]) {
    const n = row + 1;
    if (!r.editor.enterValue('=B' + n + '*C' + n, { row, col: 4 }).ok)
      throw new Error('no formula');
  }
  flushEditor(r.editor);
}

function proposal(r: Rig, column = false): string | null {
  if (!r.editor.select({ row: 3, col: 4 })) throw new Error('no cell');
  flushEditor(r.editor);
  r.bar.focus();
  r.meter.start();
  r.meter.around(() => r.insert(r.bar, column ? '=' : '=SUM('));
  if (column) return r.find('.xlsx-formula-menu-offer-formula')?.textContent ?? null;
  return r.find('.xlsx-formula-help-range')?.textContent?.match(/E\d+:E\d+/)?.[0] ?? null;
}

/** Hide row 2 for the fault and check that neither offer can draw on its hidden inputs. */
function lineCheck(r: Rig, column: boolean) {
  if (column) formulas(r);
  else amounts(r);
  const { pkg, entry } = editingOf(r.editor)!.target!;
  const part = xmlPartOf(pkg, entry.partName);
  if (!part) throw new Error('no worksheet part');
  const lines = hiddenLines(sheetIndex(part));
  const row = lines.row;
  let checked = false;
  // The sheet owns this set of lines. Let the same question see E2 as hidden in the fault run.
  Object.defineProperty(lines, 'row', {
    configurable: true,
    value: (i: number) => {
      if (i === 1) checked = true;
      return (r.fault === 'blind' && i === 1) || row(i);
    },
  });
  try {
    const range = proposal(r, column);
    const { writes, indexBuilds } = r.meter.read();
    return { range, checked, writes, indexBuilds };
  } finally {
    Object.defineProperty(lines, 'row', { configurable: true, writable: true, value: row });
  }
}
const READ_BODIES: Readonly<Record<string, Body>> = {
  'range-lines.active': (r) => lineCheck(r, false),
  'column-lines.active': (r) => lineCheck(r, true),
  'column-index.active'(r) {
    formulas(r);
    const first = proposal(r, true);
    const cost = r.meter.read();
    r.editor.cancelEdit();
    // A different formula in E3 breaks the pattern. An edit in F3 does not.
    if (!r.editor.enterValue('=B3+C3', { row: 2, col: r.fault === 'swap' ? 5 : 4 }).ok)
      throw new Error('no replacement');
    flushEditor(r.editor);
    const second = proposal(r, true);
    const next = r.meter.read();
    return {
      ranges: [first, second],
      indexBuilds: cost.indexBuilds + next.indexBuilds,
      writes: cost.writes + next.writes,
    };
  },
  'range-index.active'(r) {
    amounts(r);
    const first = proposal(r);
    const cost = r.meter.read();
    r.editor.cancelEdit();
    // The other column leaves the range at its old end.
    const added = r.editor.enterValue('7', { row: 0, col: r.fault === 'swap' ? 5 : 4 });
    if (!added.ok) throw new Error('no input');
    flushEditor(r.editor);
    const second = proposal(r);
    const next = r.meter.read();
    return {
      ranges: [first, second],
      indexBuilds: cost.indexBuilds + next.indexBuilds,
      writes: cost.writes + next.writes,
    };
  },
};

const BODIES: Readonly<Record<string, Body>> = {
  ...READ_BODIES,
  ...OFFER_BODIES,
  'edge-facts.active'(r) {
    r.typeInCell('=SUM(');
    const read = watchFacts(r);
    r.meter.start();
    const [texts, reads]: [(string | null)[], string[][]] = [[], []];
    for (const [key, ctrl] of [['ArrowLeft'], ['ArrowDown', true], ['ArrowLeft', true]] as const) {
      texts.push(r.key(key, ctrl));
      reads.push(read());
    }
    const { writes, indexBuilds } = r.meter.read();
    return { texts, reads, writes, indexBuilds };
  },
  'edge-index.active'(r) {
    const edge = () => {
      r.key('ArrowLeft');
      return r.key('ArrowDown', true);
    };
    r.typeInCell('=SUM(');
    const before = watchFacts(r);
    r.meter.start();
    const edges = [edge()];
    const reads = [before().length];
    let { indexBuilds } = r.meter.read();
    r.editor.cancelEdit();
    const done = r.editor.enterValue('5', { row: r.fault === 'swap' ? 82 : 80, col: 2 });
    if (!done.ok) throw new Error('no commit');
    r.typeInCell('=SUM(');
    const after = watchFacts(r);
    r.meter.start();
    edges.push(edge());
    reads.push(before().length, after().length);
    indexBuilds += r.meter.read().indexBuilds;
    return { edges, reads, indexBuilds };
  },
  'caret.active'(r) {
    r.type(FORMULA);
    r.meter.start();
    return { marks: marksAt(r), live: r.listeners.live(), cost: r.meter.read() };
  },
  'caret.inactive'(r) {
    r.type(FORMULA);
    if (r.fault !== 'swap') r.bar.blur();
    r.meter.start();
    return { marks: marksAt(r), live: r.listeners.live(), cost: r.meter.read() };
  },
  'caret.reopened'(r) {
    bindFormulaField(r.editor, r.bar, null);
    bindFormulaField(r.editor, null, r.bar);
    r.type(FORMULA);
    return { marks: marksAt(r), live: r.listeners.live() };
  },
  'caret.disposed'(r) {
    r.type(FORMULA);
    const { layers, ...rest } = closed(r, r.doc, 'selectionchange');
    return { ...rest, marks: layers };
  },
  'other-sheet'(r) {
    const cell = r.typeInCell('=B1+');
    if (!r.editor.setActiveSheet(1)) throw new Error('the other sheet did not show');
    flushEditor(r.editor);
    r.meter.start();
    const carets = [2, 4].map((caret) => {
      cell.setSelectionRange(caret, caret);
      r.send(r.doc, 'selectionchange');
      // The text of the layer before the caret.
      return r.find('.xlsx-formula-ink-caret')?.previousSibling?.textContent?.length ?? null;
    });
    const standsIn = r.bar.hasAttribute('data-stands-in');
    return { carets, standsIn, live: r.listeners.live(), cost: r.meter.read() };
  },
  'notice.active'(r) {
    const outlines = outlinesOf(r, '=B1+', FORMULA);
    return { outlines, live: r.subscriptions(), cost: r.meter.read() };
  },
  'notice.inactive'(r) {
    const outlines = outlinesOf(r, plain(r), `${plain(r)}2`);
    return { outlines, live: r.subscriptions(), cost: r.meter.read() };
  },
  'notice.reopened'(r) {
    r.editor.detach();
    r.attach();
    return { outlines: outlinesOf(r, '=B1+', FORMULA), live: r.subscriptions() };
  },
  'notice.disposed'(r) {
    r.type(FORMULA);
    const before = r.subscriptions();
    r.editor.detach();
    return { live: [before, r.subscriptions()], outlines: r.count('.xlsx-formula-outline') };
  },
  'marks.active'(r) {
    r.type(FORMULA);
    r.meter.start();
    return { moved: scrolled(r), live: r.listeners.live(), cost: r.meter.read() };
  },
  'marks.inactive'(r) {
    r.type(plain(r));
    r.meter.start();
    return { moved: scrolled(r), live: r.listeners.live(), cost: r.meter.read() };
  },
  'marks.reopened'(r) {
    r.type(FORMULA);
    r.editor.cancelEdit();
    r.type(FORMULA);
    return { moved: scrolled(r), live: r.listeners.live() };
  },
  'marks.disposed'(r) {
    r.type(FORMULA);
    return closed(r, r.bar, 'scroll');
  },
  async 'list.active'(r) {
    r.type('=su');
    r.meter.start();
    return { moved: await resized(r), live: r.listeners.live(), cost: r.meter.read() };
  },
  async 'list.inactive'(r) {
    r.type(r.fault === 'swap' ? '=su' : 'su');
    r.meter.start();
    return { moved: await resized(r), live: r.listeners.live(), cost: r.meter.read() };
  },
  async 'list.reopened'(r) {
    r.type('=su');
    r.editor.cancelEdit();
    r.type('=su');
    return { moved: await resized(r), live: r.listeners.live() };
  },
  'list.disposed'(r) {
    r.type('=su');
    return closed(r, r.window, 'resize');
  },
  'sheet.change'(r) {
    const other = r.arg === 'other-sheet';
    if (other && r.fault === 'swap') bindFormulaField(r.editor, r.bar, null);
    const started = other || (r.arg === 'started-reference') !== (r.fault === 'swap');
    const text = started ? '=' : '=B1';
    if (r.arg === 'started-reference') {
      bindFormulaField(r.editor, r.bar, null);
      r.typeInCell(text);
    } else r.type(text);
    r.meter.start();
    const shown = r.editor.setActiveSheet(1);
    const { activeSheet, editText, refusal } = r.editor.snapshot();
    return {
      shown,
      sheet: activeSheet,
      draft: editText,
      refusal: refusal?.code ?? null,
      writes: r.meter.read().writes,
    };
  },
};

/** One drag step and its paint, on a small and on a large sheet. */
async function anySize(check: DraftCheck, fault: Fault | null) {
  const costs = [];
  for (const [rows, height] of [
    [undefined, 400],
    [MANY_ROWS, fault === 'swap' ? 800 : 400],
  ] as const) {
    const r = await createRig(check, fault, rows, height);
    try {
      r.type('=SUM(');
      r.pointer('pointerdown', 1, 1);
      flushEditor(r.editor);
      r.meter.start();
      r.pointer('pointermove', 3, 2);
      r.meter.around(() => flushEditor(r.editor));
      if (r.editor.snapshot().editText !== '=SUM(B2:C4') throw new Error('no drag');
      costs.push(r.meter.read());
    } finally {
      await r.end();
    }
  }
  return {
    windows: costs.map((cost) => cost.windows),
    indexBuilds: costs.reduce((sum, cost) => sum + cost.indexBuilds, 0),
  };
}

/** Run one core check, with `fault`. */
export async function observeCore(check: DraftCheck, fault: Fault | null): Promise<unknown> {
  try {
    if (check.body === 'any-size') return await anySize(check, fault);
    const r = await createRig(check, fault);
    try {
      return await BODIES[check.body]!(r);
    } finally {
      await r.end();
    }
  } catch (error) {
    if (process.env.FORMULA_DRAFT_PROBE_DEBUG) console.error(check.check, fault, error);
    return undefined;
  }
}

export interface CoreRun {
  readonly check: DraftCheck;
  readonly actual: unknown;
  readonly faults: Readonly<Record<string, unknown>>;
}

/** Run every core check, and again with each of its faults. */
export async function runCoreChecks(): Promise<CoreRun[]> {
  const out: CoreRun[] = [];
  for (const check of coreChecks()) {
    const faults: Record<string, unknown> = {};
    for (const fault of check.faults) faults[fault] = await observeCore(check, fault);
    out.push({ check, actual: await observeCore(check, null), faults });
  }
  return out;
}
