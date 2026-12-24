// The bodies of the core checks (`cases.ts`): the real engine with a formula bar field, over the
// mount of the formula tests (`formula-draft-mount.ts`), with the workbook of this group. A slot
// runs through `runToolbarCommand`, the entry point of `runSlot`.

import {
  caret,
  click,
  destroyEditors,
  draft,
  mount,
  type,
  type Mounted,
} from '../../../../packages/core/src/editor/__tests__/formula-draft-mount.ts';
import type { ChromeSlotId } from '../../../../packages/core/src/editor/chrome-controls.ts';
import { flushEditor } from '../../../../packages/core/src/editor/create-editor.ts';
import { runToolbarCommand } from '../../../../packages/core/src/editor/toolbar-commands.ts';
import { formulaBook, PICKED, START, TWO_CELLS, VALUE } from './cases.ts';

/** The first id of a number format that the workbook defines itself. */
const FIRST_CUSTOM = 164;

function createRig(m: Mounted) {
  const e = m.editor;
  const outside = m.doc.createElement('button');
  m.doc.body.append(outside);
  const first = e.snapshot().revision ?? Number.NaN;
  return {
    ...m,
    e,
    outside,
    edits: () => (e.snapshot().revision ?? Number.NaN) - first,
    select(ref: string) {
      if (!e.selectReference(ref)) throw new Error('no cell');
      flushEditor(e);
    },
    run(slot: ChromeSlotId, value?: string): string {
      const result = runToolbarCommand(e, slot, value);
      flushEditor(e);
      return result.ok ? 'ok' : result.refusal.code;
    },
    /** The number format of the active cell, with one word for each id of the workbook's own. */
    format() {
      const f = e.snapshot().activeFormat?.numberFormat;
      return f && [f.id < FIRST_CUSTOM ? f.id : 'custom', f.code];
    },
    /** Open an edit of the active cell in a field, and type `text`. */
    typeIn(where: 'bar' | 'cell', text: string) {
      if (where === 'cell') e.beginEdit('', 'enter');
      else {
        m.bar.focus();
        m.bar.setSelectionRange(0, m.bar.value.length);
      }
      type(where === 'cell' ? m.input : m.bar, text);
      flushEditor(e);
    },
    focus(): string {
      const at = m.doc.activeElement;
      return at === m.bar ? 'bar' : at === m.input ? 'cell' : at === m.scroller ? 'grid' : 'other';
    },
  };
}
type Rig = ReturnType<typeof createRig>;

const seen = (r: Rig, field: HTMLTextAreaElement) => ({
  text: draft(r),
  caret: caret(field),
  focus: r.focus(),
  edits: r.edits(),
});

const BODIES: Readonly<Record<string, (r: Rig, arg: string) => unknown>> = {
  'pick.kept'(r) {
    r.select('A1');
    return { result: r.run('number.format', 'number'), edits: r.edits(), format: r.format() };
  },
  'pick.view'(r) {
    r.select('A1');
    if (!r.e.setMode('view')) return undefined;
    return { result: r.run('number.format', 'number'), edits: r.edits(), format: r.format() };
  },
  'pick.applies'(r) {
    r.select('D1');
    return { result: r.run('number.format', 'percent'), edits: r.edits(), format: r.format() };
  },
  async 'pick.saved'(r) {
    r.select('D1');
    // A value: the saved cell then exists for its content too.
    if (!r.e.enterValue(VALUE).ok) return undefined;
    r.select('D1');
    const result = r.run('number.format', 'percent');
    const bytes = r.e.save();
    if (!bytes || (await r.e.load(bytes)).status !== 'ready') return undefined;
    r.select('D1');
    const format = r.format();
    r.select('B1');
    return { result, format, own: r.format() };
  },
  'pick.formula'(r, arg) {
    const [cell, format] = arg.split('=');
    r.select(cell!);
    r.typeIn('bar', START);
    click(r, 'B2');
    const steps = (['history.undo', 'history.redo'] as const).map((slot) => {
      r.run(slot);
      return draft(r);
    });
    const before = r.edits();
    type(r.bar, ')');
    const result = r.run('number.format', format);
    const { activeCell } = r.e.snapshot();
    return {
      steps,
      before,
      result,
      edits: r.edits(),
      content: activeCell?.content,
      format: r.format(),
    };
  },
  'focus.grid'(r) {
    r.select('D1');
    const from: string[] = [];
    const to: string[] = [];
    for (const el of [r.outside, r.bar]) {
      el.focus();
      from.push(r.focus());
      r.e.focus();
      to.push(r.focus());
    }
    return { from, to, editing: r.e.snapshot().editing, edits: r.edits() };
  },
  'focus.cell'(r) {
    r.select('D1');
    r.typeIn('cell', START);
    click(r, 'B2');
    r.outside.focus();
    const from = r.focus();
    r.e.focus();
    return { from, ...seen(r, r.input) };
  },
  'focus.bar'(r) {
    r.select('D1');
    r.typeIn('bar', TWO_CELLS);
    r.bar.setSelectionRange(START.length, PICKED.length);
    const from = r.focus();
    r.e.focus();
    const now = seen(r, r.bar);
    click(r, 'B4');
    return { from, ...now, next: draft(r) };
  },
};

/** Run one core check in a fresh editor. A failed setup observes nothing. */
export async function runCoreBody(body: string, arg: string): Promise<unknown> {
  document.body.replaceChildren();
  try {
    const m = await mount({ doc: document });
    if ((await m.editor.load(formulaBook())).status !== 'ready') return undefined;
    flushEditor(m.editor);
    return await BODIES[body]?.(createRig(m), arg);
  } finally {
    destroyEditors();
  }
}
