// The core cases of `dismissRefusal`, `selectAll` and `selectRanges` (`editor-instance.ts`), which a
// refused entry (`held-entry.ts`) and a hidden row or column (`shown-selection.ts`) changed. Most run
// on a protected sheet with a hidden row and a hidden column (`gated`, `evidence.ts`).
//
// Each `want` was written from the documented contract of the instance, not from a run.

import { editingOf } from '../../../../packages/core/src/editor/editing-registry.ts';
import type { XlsxEditorInstance } from '../../../../packages/core/src/editor/editor-instance.ts';
import { code, heard, spec, withMounted, type CoreCase } from './core-rig.ts';

const A1 = { row: 0, col: 0 };

/** The code of the refusal that shows, or `none`. */
const refusing = (e: XlsxEditorInstance) => e.snapshot().refusal?.code ?? 'none';
const activeOf = (e: XlsxEditorInstance) => e.snapshot().activeCell?.ref ?? null;
const rangesOf = (e: XlsxEditorInstance) => e.snapshot().selectionRef;

/** The number of notices of `run`. */
const notices = (e: XlsxEditorInstance, run: () => void) => heard(e, () => null, run).seen.length;

/**
 * The cases of `dismissRefusal` (`editor-instance.ts`). A typed entry that a locked cell refused
 * keeps `commitEdit('down')` in the cell until the refusal is dismissed. Under the refusal of a save,
 * the refusal of the entry shows again, and still holds.
 */
export const DISMISS_CASES: readonly CoreCase[] = [
  {
    spec: spec({
      check: 'commands.core.dismiss.entry-lets-move',
      subject: 'apiDismissRefusal',
      state: 'editable',
      role: 'positive',
      expected: 'dismissed-then-moves',
      books: ['gated'],
      input: { steps: ['select-a1', 'begin-7', 'move-down', 'dismiss', 'move-down'] },
      want: {
        typed: 'locked',
        held: 'locked',
        heldAt: 'A1',
        notices: 1,
        refusal: 'none',
        moved: 'ok',
        active: 'A3',
        revisions: 0,
      },
    }),
    run: (make) =>
      withMounted(make, 'gated', ({ e }) => {
        e.select(A1);
        const before = e.snapshot().revision;
        const typed = code(e.beginEdit('7'));
        const held = code(e.commitEdit('down'));
        const heldAt = activeOf(e);
        const count = notices(e, () => e.dismissRefusal());
        const refusal = refusing(e);
        const moved = code(e.commitEdit('down'));
        return {
          typed,
          held,
          heldAt,
          notices: count,
          refusal,
          moved,
          active: activeOf(e),
          revisions: e.snapshot().revision - before,
        };
      }),
  },
  {
    spec: spec({
      check: 'commands.core.dismiss.save-shows-entry-again',
      subject: 'apiDismissRefusal',
      state: 'editable',
      role: 'positive',
      expected: 'entry-refusal-again',
      books: ['gated'],
      input: { steps: ['select-a1', 'begin-7', 'save-fails', 'dismiss', 'move-down', 'dismiss'] },
      want: {
        typed: 'locked',
        saved: false,
        shown: 'save-failed',
        again: 'locked',
        held: 'locked',
        active: 'A1',
        refusal: 'none',
      },
    }),
    run: (make) =>
      withMounted(make, 'gated', ({ e }) => {
        e.select(A1);
        const typed = code(e.beginEdit('7'));
        const store = editingOf(e)?.target?.store;
        if (!store) throw new Error('store');
        // The copy that a save writes fails. Only the store of this case is changed.
        store.saveCopy = () => {
          throw new Error('no copy');
        };
        const saved = e.save() !== null;
        Reflect.deleteProperty(store, 'saveCopy');
        const shown = refusing(e);
        e.dismissRefusal();
        const again = refusing(e);
        const held = code(e.commitEdit('down'));
        const active = activeOf(e);
        e.dismissRefusal();
        return { typed, saved, shown, again, held, active, refusal: refusing(e) };
      }),
  },
  {
    spec: spec({
      check: 'commands.core.dismiss.nothing-silent',
      subject: 'apiDismissRefusal',
      state: 'editable',
      role: 'control',
      expected: 'silent',
      books: ['gated'],
      input: { steps: ['select-a1', 'dismiss'] },
      want: { refusal: 'none', notices: 0, active: 'A1' },
    }),
    run: (make) =>
      withMounted(make, 'gated', ({ e }) => {
        e.select(A1);
        const refusal = refusing(e);
        return { refusal, notices: notices(e, () => e.dismissRefusal()), active: activeOf(e) };
      }),
  },
];

/** The cases of `selectAll` and `selectRanges` (`editor-instance.ts`). */
export const SELECT_CASES: readonly CoreCase[] = [
  {
    spec: spec({
      check: 'commands.core.select-all.whole-sheet',
      subject: 'apiSelectAll',
      state: 'editable',
      role: 'positive',
      expected: 'whole-sheet',
      books: ['gated'],
      input: { steps: ['select-c3', 'begin-7', 'select-all'] },
      // The new selection also ends the refused entry.
      want: { typed: 'locked', notices: 1, range: 'A1:XFD1048576', active: 'A1', refusal: 'none' },
    }),
    run: (make) =>
      withMounted(make, 'gated', ({ e }) => {
        e.select({ row: 2, col: 2 });
        const typed = code(e.beginEdit('7'));
        const count = notices(e, () => e.selectAll());
        return {
          typed,
          notices: count,
          range: rangesOf(e),
          active: activeOf(e),
          refusal: refusing(e),
        };
      }),
  },
  {
    spec: spec({
      check: 'commands.core.select-all.composing-stays',
      subject: 'apiSelectAll',
      state: 'editable',
      role: 'control',
      expected: 'refused-stays',
      input: { steps: ['select-a1', 'compose-9', 'select-all'] },
      want: { began: 'ok', range: 'A1', editing: true, refusal: 'composing' },
    }),
    run: (make) =>
      withMounted(make, 'first', ({ e }) => {
        e.select(A1);
        const began = code(e.setEditText('9', { composing: true }));
        e.selectAll();
        return { began, range: rangesOf(e), editing: e.snapshot().editing, refusal: refusing(e) };
      }),
  },
  {
    spec: spec({
      check: 'commands.core.select-ranges.last-active',
      subject: 'apiSelectRanges',
      state: 'editable',
      role: 'positive',
      expected: 'ranges-selected',
      books: ['gated'],
      input: { steps: ['select-ranges-a1-c3d4'] },
      want: { selected: true, notices: 1, range: 'A1 C3:D4', active: 'C3' },
    }),
    run: (make) =>
      withMounted(make, 'gated', ({ e }) => {
        let selected = false;
        const count = notices(e, () => {
          selected = e.selectRanges([
            { anchor: A1 },
            { anchor: { row: 2, col: 2 }, focus: { row: 3, col: 3 } },
          ]);
        });
        return { selected, notices: count, range: rangesOf(e), active: activeOf(e) };
      }),
  },
  {
    spec: spec({
      check: 'commands.core.select-ranges.invalid-stays',
      subject: 'apiSelectRanges',
      state: 'editable',
      role: 'control',
      expected: 'refused-stays',
      books: ['gated'],
      input: { steps: ['select-a1', 'select-ranges-empty', 'select-ranges-not-finite'] },
      want: { empty: false, notFinite: false, notices: 0, range: 'A1', active: 'A1' },
    }),
    run: (make) =>
      withMounted(make, 'gated', ({ e }) => {
        e.select(A1);
        let empty = true;
        let notFinite = true;
        const count = notices(e, () => {
          empty = e.selectRanges([]);
          notFinite = e.selectRanges([{ anchor: { row: Number.NaN, col: 0 } }]);
        });
        return { empty, notFinite, notices: count, range: rangesOf(e), active: activeOf(e) };
      }),
  },
];
