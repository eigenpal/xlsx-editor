// The editor of the action work cases: a headless editor in a happy-dom window, and the work of
// one action as the exact counts of the test recorders (change `workbook-action-performance`,
// task 1.2). Same editor set-up as the edit bench (`scripts/bench/edit-bench.ts`): the production
// text measurer, the packaged substitute font, a 1,400 by 800 viewport, and one render after
// each action, as the browser renders on its next frame.
//
// `measureAction` reads every counter of `workProbeTestRecorder` (`store/work-probe.ts`), and the
// counters of the row height, sheet index and window layout recorders. It reads no time. The report and the
// recorder of `scripts/bench/action/` own the run records; this file gives the counts only.

import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import { createXlsxEditor, flushEditor } from '../../../packages/core/src/editor/create-editor.ts';
import { rowHeightTestRecorder } from '../../../packages/core/src/layout/row-height.ts';
import { layoutWorkTestRecorder } from '../../../packages/core/src/layout/sheet-layout.ts';
import { sheetIndexTestRecorder } from '../../../packages/core/src/store/workbook/sheet-index.ts';
import {
  workCounterNames,
  workProbeTestRecorder,
  type WorkCounter,
} from '../../../packages/core/src/store/work-probe.ts';

type Editor = ReturnType<typeof createXlsxEditor>;

/** Optional trace of actual dispatches. A return value closes the current span. */
export type Step =
  'load' | 'select' | 'keydown' | 'input' | 'enter' | 'command' | 'change' | 'flush';
export type StepObserver = (step: Step) => ((ok: boolean) => void) | undefined;

/** The counters of the existing recorders, by the names of the edit bench report. */
export type BenchCounter = 'rowsMeasured' | 'rowsCached' | 'sheetIndexes' | 'cellsIndexed';

/** The counters of `layoutWorkTestRecorder`, with a `layout` prefix: the work of the window. */
const LAYOUT = {
  layoutLooked: 'looked',
  layoutResolved: 'resolved',
  layoutSearches: 'searches',
  layoutSearchSteps: 'searchSteps',
  layoutKeySteps: 'keySteps',
  layoutMergesRead: 'mergesRead',
  layoutRuleChecks: 'ruleChecks',
  layoutDrawingsRead: 'drawingsRead',
} as const;

export type LayoutCounter = keyof typeof LAYOUT;

export type ActionCounter = BenchCounter | LayoutCounter | WorkCounter;

/** The work of one action: every counter, 0 included, so a lost counter is visible. */
export type ActionWork = Readonly<Record<ActionCounter, number>>;

/** Every counter name, in a fixed order: the bench counters, then the probe counters. */
export function actionCounterNames(): readonly ActionCounter[] {
  return [
    'rowsMeasured',
    'rowsCached',
    'sheetIndexes',
    'cellsIndexed',
    ...(Object.keys(LAYOUT) as LayoutCounter[]),
    ...workCounterNames(),
  ];
}

const rows = rowHeightTestRecorder();
const indexes = sheetIndexTestRecorder();
const layout = layoutWorkTestRecorder();
const probe = workProbeTestRecorder();

function resetCounters(): void {
  rows.reset();
  indexes.reset();
  layout.reset();
  probe.reset();
}

function readCounters(): ActionWork {
  const window = {} as Record<LayoutCounter, number>;
  for (const [name, key] of Object.entries(LAYOUT) as [LayoutCounter, keyof typeof layout][])
    window[name] = layout[key] as number;
  return {
    rowsMeasured: rows.measured,
    rowsCached: rows.cached,
    sheetIndexes: indexes.builds,
    cellsIndexed: indexes.cells,
    ...window,
    ...probe.snapshot(),
  };
}

/** The substitute font that the tests use, from the packaged fonts. */
function substituteFont() {
  const pkg = Bun.resolveSync(
    '@docx-editor.dev/fonts/package.json',
    join(import.meta.dir, '../../../packages/core/src')
  );
  const bytes = new Uint8Array(readFileSync(join(dirname(pkg), 'assets/Carlito-Regular.ttf')));
  return [{ family: 'Carlito', bold: false, italic: false, bytes, origin: 'substitute' as const }];
}

/** An editor in a happy-dom window, with a scroller of a fixed size. */
export class ActionHarness {
  readonly host: HTMLElement;
  observe?: StepObserver;

  step<T>(key: Step, run: () => T): T {
    const end = this.observe?.(key);
    let ok = false;
    try {
      const value = run();
      ok = true;
      return value;
    } finally {
      end?.(ok);
    }
  }

  static async create(win = new Window()): Promise<ActionHarness> {
    let editor: Editor | undefined;
    try {
      editor = createXlsxEditor({ fonts: substituteFont() });
      return new ActionHarness(win, editor);
    } catch (error) {
      try {
        editor?.destroy();
      } finally {
        await win.happyDOM.close();
      }
      throw error;
    }
  }

  private constructor(
    readonly win: Window,
    readonly editor: Editor
  ) {
    const doc = this.win.document as unknown as Document;
    this.host = doc.createElement('div');
    doc.body.append(this.host);
    this.editor.attach(this.host);
    const scroller = this.scroller;
    Object.defineProperty(scroller, 'clientWidth', { get: () => 1400 });
    Object.defineProperty(scroller, 'clientHeight', { get: () => 800 });
  }

  get scroller(): HTMLElement {
    return this.host.querySelector('.xlsx-scroller') as HTMLElement;
  }

  get input(): HTMLTextAreaElement {
    return this.host.querySelector('.xlsx-cell-editor') as HTMLTextAreaElement;
  }

  /** Loads the fonts with an empty workbook, as the edit bench does before its open. */
  async warm(): Promise<void> {
    await this.editor.load(new Uint8Array(0));
  }

  /**
   * Opens a workbook and renders its first sheet, and gives the work of the open. Call
   * {@link warm} first, so the open does not load the fonts. Throws when it does not open.
   */
  async open(bytes: Uint8Array): Promise<ActionWork> {
    resetCounters();
    const end = this.observe?.('load');
    let completed = false;
    const opened = await this.editor
      .load(bytes)
      .then((value) => {
        completed = value.status === 'ready';
        return value;
      })
      .finally(() => end?.(completed));
    if (opened.status !== 'ready') throw new Error(`the workbook did not open: ${opened.status}`);
    this.paint();
    return readCounters();
  }

  key(target: EventTarget, key: string): void {
    const KeyboardEvent = this.win.KeyboardEvent as unknown as typeof globalThis.KeyboardEvent;
    target.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true }));
  }

  /**
   * Types `text` into the cell at `at` and commits it with Enter, through the keyboard route of
   * the edit bench: a key starts the edit, an input event sets the text, and Enter writes it.
   */
  commit(at: { row: number; col: number }, text: string): void {
    this.step('select', () => this.editor.select(at));
    this.step('keydown', () => this.key(this.scroller, text[0] ?? 'x'));
    const input = this.input;
    input.value = text;
    this.step('input', () =>
      input.dispatchEvent(new this.win.Event('input', { bubbles: true }) as unknown as Event)
    );
    this.step('enter', () => this.key(input, 'Enter'));
  }

  /** The content of the cell at `at`, as the snapshot shows it after a selection. */
  contentAt(at: { row: number; col: number }): string | undefined {
    this.editor.select(at);
    return this.editor.snapshot().activeCell?.content;
  }

  paint(): void {
    this.step('flush', () => flushEditor(this.editor));
  }

  async close(): Promise<void> {
    try {
      this.editor.destroy();
    } finally {
      await this.win.happyDOM.close();
    }
  }
}

/** The work of `action` and of the render after it. */
export function measureAction(h: ActionHarness, action: () => void): ActionWork {
  resetCounters();
  h.step('command', action);
  h.paint();
  return readCounters();
}

/** Each counter that exceeds its pin or that a report lacks, as text. Empty when none. */
export function workExcess(
  pinned: Partial<ActionWork>,
  actual: Partial<Record<string, number>>
): string[] {
  const out: string[] = [];
  for (const name of actionCounterNames()) {
    const limit = pinned[name];
    if (limit === undefined) continue;
    const got = actual[name];
    if (typeof got !== 'number' || !Number.isInteger(got) || got < 0)
      out.push(`${name}: missing or not a count`);
    else if (got > limit) out.push(`${name}: ${got} > ${limit}`);
  }
  return out;
}

/** The counters of `work` that are not 0, for a short pin. */
export function nonZero(work: ActionWork): Partial<ActionWork> {
  const out: Partial<Record<ActionCounter, number>> = {};
  for (const name of actionCounterNames()) if (work[name] !== 0) out[name] = work[name];
  return out;
}
