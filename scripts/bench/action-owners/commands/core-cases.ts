// The core cases of the command fixes (`command-boundary.ts`,
// `.changeset/save-commit-listener.md`): a listener hears each command of the editor once, after
// the whole command returns, and acts on the settled state. A command that a listener calls is
// heard in the next round, never inside the round that runs. The cases run the commands and
// sites that changed: `save` and `saveInTasks`, a DOM event of the grid surface (`listener`,
// `grid-surface.ts`), a toolbar command (`runToolbarCommand`, `runToolbarCommandNow`), the input
// listener of the cell editor, which now counts each change for the delayed command stamp
// (`CellEditor.constructor`), the store change of the editor (`Editor.onStoreChange`), and the
// destroy of the instance, whose listeners hear the last edit before the workbook goes. One case
// presses End, which reads the cells with content (`Editor.facts`). `selection-cases.ts` holds the cases
// of a dismissed refusal and of the selection members.
//
// The listener of a case is a plain `subscribe` listener of the editor: the contract holds for
// every listener, so these cases need no other part of the editor. Each case runs a real editor
// in its own window (`core-rig.ts`). A value of the workbook never leaves a case: each read is
// compared in the case, as a boolean or a fixed token.
//
// Each `want` was written from the changeset and the documented contract of the instance
// (`editor-instance.ts`, `subscribe`), not from a run. The workbooks are in `evidence.ts`.

import { flushEditor } from '../../../../packages/core/src/editor/create-editor.ts';
import type { EditorSnapshot } from '../../../../packages/core/src/editor/editor-model.ts';
import type { XlsxEditorInstance } from '../../../../packages/core/src/editor/editor-instance.ts';
import { numberFormatValue } from '../../../../packages/core/src/editor/number-format-commands.ts';
import { runToolbarCommand } from '../../../../packages/core/src/editor/toolbar-commands.ts';
import { BOOKS } from './evidence.ts';
import {
  code,
  heard,
  opensWith,
  spec,
  withMounted,
  type CoreCase,
  type Mounted,
} from './core-rig.ts';
import { DISMISS_CASES, SELECT_CASES } from './selection-cases.ts';

const A1 = { row: 0, col: 0 };
const shows = (s: EditorSnapshot, text: string) =>
  s.activeCell?.ref === 'A1' && s.activeCell.content === text;
/** The notice of a save: the committed, settled state, or the workbook that a listener closed. */
const saveNotice = (s: EditorSnapshot) =>
  !s.editing && shows(s, '9') ? 'settled' : s.status === 'empty' ? 'closed' : 'other';
const formatOf = (s: EditorSnapshot) => {
  const f = s.activeFormat?.numberFormat;
  return f === undefined ? null : numberFormatValue(f, s.numberLocale);
};

/** Type `text` into the cell editor as the browser does: the value, then an `input` event. */
function typeInto(input: HTMLTextAreaElement | null, text: string): boolean {
  if (!input) return false;
  input.value = text;
  const InputEvent = input.ownerDocument.defaultView?.Event ?? Event;
  input.dispatchEvent(new InputEvent('input', { bubbles: true }));
  return true;
}

const inputOf = (m: Mounted) => m.host.querySelector<HTMLTextAreaElement>('.xlsx-cell-editor');

const draft = (e: XlsxEditorInstance) => {
  const s = e.snapshot();
  return { editing: s.editing, editText: s.editText ?? null, editChanged: s.editChanged };
};

/** The cases of `save` and `saveInTasks`. */
const SAVE_CASES: readonly CoreCase[] = [
  {
    spec: spec({
      check: 'commands.core.save.one-notice-after-commit',
      subject: 'apiSave',
      state: 'editable',
      role: 'positive',
      expected: 'committed-bytes',
      input: { steps: ['edit-a1', 'close-on-notice', 'save'] },
      want: {
        began: 'ok',
        threw: false,
        // The save's notice, then the listener's own close in the next round.
        notices: 2,
        first: 'settled',
        second: 'closed',
        nested: false,
        saved: true,
        workbook: 'empty',
        reopened: true,
      },
    }),
    run: (make) =>
      withMounted(make, 'first', async ({ e }) => {
        e.select(A1);
        const began = code(e.beginEdit('9'));
        let bytes: Uint8Array | null = null;
        let threw = false;
        const h = heard(
          e,
          saveNotice,
          () => {
            try {
              bytes = e.save();
            } catch {
              threw = true;
            }
          },
          () => e.close()
        );
        return {
          began,
          threw,
          notices: h.seen.length,
          first: h.seen[0] ?? null,
          second: h.seen[1] ?? null,
          nested: h.nested,
          saved: bytes !== null,
          workbook: e.snapshot().status,
          reopened: await opensWith(make, bytes, '9'),
        };
      }),
  },
  {
    spec: spec({
      check: 'commands.core.save.draft-waits',
      subject: 'apiSave',
      state: 'editable',
      role: 'positive',
      expected: 'draft-kept',
      input: { steps: ['edit-a1', 'draft-on-notice', 'save'] },
      want: { began: 'ok', saved: true, reopened: true, editing: true, refusal: null },
    }),
    run: (make) =>
      withMounted(make, 'first', async ({ e }) => {
        e.select(A1);
        const began = code(e.beginEdit('9'));
        let bytes: Uint8Array | null = null;
        heard(
          e,
          () => null,
          () => (bytes = e.save()),
          () => void e.beginEdit('8')
        );
        return {
          began,
          saved: bytes !== null,
          reopened: await opensWith(make, bytes, '9'),
          editing: e.snapshot().editing,
          refusal: e.snapshot().refusal?.code ?? null,
        };
      }),
  },
  {
    spec: spec({
      check: 'commands.core.save.refused-without-workbook',
      subject: 'apiSave',
      state: 'editable',
      role: 'control',
      expected: 'refused-not-editable',
      input: { steps: ['close', 'save'] },
      want: { saved: false, refusal: 'not-editable', command: 'save' },
    }),
    run: (make) =>
      withMounted(make, 'first', ({ e }) => {
        e.close();
        const bytes = e.save();
        const refusal = e.snapshot().refusal;
        return {
          saved: bytes !== null,
          refusal: refusal?.code ?? null,
          command: refusal?.command ?? null,
        };
      }),
  },
  {
    spec: spec({
      check: 'commands.core.save-in-tasks.one-notice-after-commit',
      subject: 'apiSaveInTasks',
      state: 'editable',
      role: 'positive',
      expected: 'committed-bytes',
      input: { steps: ['edit-a1', 'close-on-notice', 'save-in-tasks'] },
      want: {
        began: 'ok',
        threw: false,
        notices: 2,
        first: 'settled',
        second: 'closed',
        saved: true,
        stillOpen: false,
        workbook: 'empty',
        reopened: true,
      },
    }),
    run: (make) =>
      withMounted(make, 'first', async ({ e }) => {
        e.select(A1);
        const began = code(e.beginEdit('9'));
        let threw = false;
        let pending: ReturnType<XlsxEditorInstance['saveInTasks']> = Promise.resolve(null);
        const h = heard(
          e,
          saveNotice,
          () => (pending = e.saveInTasks()),
          () => e.close()
        );
        let saved: Awaited<ReturnType<XlsxEditorInstance['saveInTasks']>> = null;
        try {
          saved = await pending;
        } catch {
          threw = true;
        }
        return {
          began,
          threw,
          notices: h.seen.length,
          first: h.seen[0] ?? null,
          second: h.seen[1] ?? null,
          saved: saved !== null,
          stillOpen: saved?.stillOpen ?? null,
          workbook: e.snapshot().status,
          reopened: await opensWith(make, saved?.bytes ?? null, '9'),
        };
      }),
  },
  {
    spec: spec({
      check: 'commands.core.save-in-tasks.refused-without-workbook',
      subject: 'apiSaveInTasks',
      state: 'editable',
      role: 'control',
      expected: 'refused-not-editable',
      input: { steps: ['close', 'save-in-tasks'] },
      want: { saved: false, refusal: 'not-editable', command: 'save' },
    }),
    run: (make) =>
      withMounted(make, 'first', async ({ e }) => {
        e.close();
        const saved = await e.saveInTasks();
        const refusal = e.snapshot().refusal;
        return {
          saved: saved !== null,
          refusal: refusal?.code ?? null,
          command: refusal?.command ?? null,
        };
      }),
  },
];

/** The cases of a DOM event of the grid surface, in the four consumer states. */
const GRID_CASES: readonly CoreCase[] = [
  {
    spec: spec({
      check: 'commands.core.grid-event.one-notice',
      subject: 'gridListener',
      state: 'active',
      role: 'positive',
      expected: 'event-one-notice',
      input: { steps: ['edit-a1', 'key-enter'] },
      want: { began: 'ok', notices: 1, noticeSettled: true, committed: true },
    }),
    run: (make) =>
      withMounted(make, 'first', ({ host, e, key }) => {
        e.select(A1);
        const began = code(e.beginEdit('9'));
        const input = host.querySelector('.xlsx-cell-editor');
        // Enter commits the edit and moves down: one event, one notice of the settled state.
        const h = heard(
          e,
          (s) => !s.editing && s.activeCell?.ref === 'A2',
          () => key(input, 'Enter')
        );
        e.select(A1);
        return {
          began,
          notices: h.seen.length,
          noticeSettled: h.seen[0] === true,
          committed: shows(e.snapshot(), '9'),
        };
      }),
  },
  {
    spec: spec({
      check: 'commands.core.grid-event.listener-command-next-round',
      subject: 'gridListener',
      state: 'active',
      role: 'control',
      expected: 'next-round',
      input: { steps: ['key-right', 'select-c1-on-notice'] },
      want: { notices: 2, nested: false, first: 'B1', second: 'C1' },
    }),
    run: (make) =>
      withMounted(make, 'first', ({ e, scroller, key }) => {
        e.select(A1);
        const h = heard(
          e,
          (s) => s.activeCell?.ref ?? null,
          () => key(scroller(), 'ArrowRight'),
          () => void e.select({ row: 0, col: 2 })
        );
        return {
          notices: h.seen.length,
          nested: h.nested,
          first: h.seen[0] ?? null,
          second: h.seen[1] ?? null,
        };
      }),
  },
  {
    spec: spec({
      check: 'commands.core.grid-event.detached-silent',
      subject: 'gridListener',
      state: 'inactive',
      role: 'positive',
      expected: 'detached-silent',
      input: { steps: ['detach', 'key-right-old'] },
      want: { notices: 0, active: 'A1' },
    }),
    run: (make) =>
      withMounted(make, 'first', ({ e, scroller, key }) => {
        e.select(A1);
        const old = scroller();
        e.detach();
        const h = heard(
          e,
          () => null,
          () => key(old, 'ArrowRight')
        );
        return { notices: h.seen.length, active: e.snapshot().activeCell?.ref ?? null };
      }),
  },
  {
    spec: spec({
      check: 'commands.core.grid-event.reattached',
      subject: 'gridListener',
      state: 'reopened',
      role: 'positive',
      expected: 'reattached',
      input: { steps: ['detach', 'attach-new', 'key-right-old', 'key-right-new'] },
      want: { oldNotices: 0, newNotices: 1, active: 'B1' },
    }),
    run: (make) =>
      withMounted(make, 'first', ({ e, scroller, newHost, key }) => {
        e.select(A1);
        const old = scroller();
        e.detach();
        const next = newHost();
        e.attach(next);
        flushEditor(e);
        const a = heard(
          e,
          () => null,
          () => key(old, 'ArrowRight')
        );
        const b = heard(
          e,
          () => null,
          () => key(scroller(next), 'ArrowRight')
        );
        return {
          oldNotices: a.seen.length,
          newNotices: b.seen.length,
          active: e.snapshot().activeCell?.ref ?? null,
        };
      }),
  },
  {
    spec: spec({
      check: 'commands.core.grid-event.destroyed-silent',
      subject: 'gridListener',
      state: 'disposed',
      role: 'positive',
      expected: 'destroyed-silent',
      input: { steps: ['destroy', 'key-right-old'] },
      want: { threw: false, notices: 0 },
    }),
    run: (make) =>
      withMounted(make, 'first', ({ e, scroller, key }) => {
        const old = scroller();
        let notices = 0;
        e.destroy();
        const off = e.subscribe(() => (notices += 1));
        let threw = false;
        try {
          key(old, 'ArrowRight');
        } catch {
          threw = true;
        }
        off();
        return { threw, notices };
      }),
  },
];

/** The cases of the toolbar command in core: one command, one notice. */
const TOOLBAR_CASES: readonly CoreCase[] = [
  {
    spec: spec({
      check: 'commands.core.toolbar.commit-and-format-once',
      subject: 'toolbarStyles',
      state: 'active',
      role: 'positive',
      expected: 'one-notice',
      input: { steps: ['edit-a1', 'number.format=percent'] },
      // The command commits the open edit and writes the format: two revisions, one notice of
      // the settled state.
      want: { began: 'ok', result: 'ok', notices: 1, noticeSettled: true, revisions: 2 },
    }),
    run: (make) =>
      withMounted(make, 'first', ({ e }) => {
        e.select(A1);
        const began = code(e.beginEdit('9'));
        const before = e.snapshot().revision;
        let result = '';
        const h = heard(
          e,
          (s) => !s.editing && formatOf(s) === 'percent',
          () => (result = code(runToolbarCommand(e, 'number.format', 'percent')))
        );
        return {
          began,
          result,
          notices: h.seen.length,
          noticeSettled: h.seen[0] === true,
          revisions: e.snapshot().revision - before,
        };
      }),
  },
  {
    spec: spec({
      check: 'commands.core.toolbar.kept-pick-silent',
      subject: 'toolbarState',
      state: 'active',
      role: 'positive',
      expected: 'pick-kept',
      input: { steps: ['number.format=percent', 'number.format=percent'] },
      want: { first: 'ok', second: 'ok', notices: 0, revisions: 0, format: 'percent' },
    }),
    run: (make) =>
      withMounted(make, 'first', ({ e }) => {
        e.select(A1);
        const first = code(runToolbarCommand(e, 'number.format', 'percent'));
        const before = e.snapshot().revision;
        let second = '';
        const h = heard(
          e,
          () => null,
          () => (second = code(runToolbarCommand(e, 'number.format', 'percent')))
        );
        return {
          first,
          second,
          notices: h.seen.length,
          revisions: e.snapshot().revision - before,
          format: formatOf(e.snapshot()),
        };
      }),
  },
  {
    spec: spec({
      check: 'commands.core.toolbar-now.view-mode-refused',
      subject: 'toolbarNowState',
      state: 'active',
      role: 'control',
      expected: 'refused-view-mode',
      input: { steps: ['number.format=percent', 'view', 'number.format=percent'] },
      want: { first: 'ok', second: 'view-mode', revisions: 0, format: 'percent' },
    }),
    run: (make) =>
      withMounted(make, 'first', ({ e }) => {
        e.select(A1);
        const first = code(runToolbarCommand(e, 'number.format', 'percent'));
        e.setMode('view');
        const before = e.snapshot().revision;
        const second = code(runToolbarCommand(e, 'number.format', 'percent'));
        return {
          first,
          second,
          revisions: e.snapshot().revision - before,
          format: formatOf(e.snapshot()),
        };
      }),
  },
  {
    spec: spec({
      check: 'commands.core.toolbar-now.format-applied',
      subject: 'toolbarNowStyles',
      state: 'active',
      role: 'positive',
      expected: 'format-applied',
      input: { steps: ['number.format=scientific'] },
      want: { result: 'ok', notices: 1, revisions: 1, format: 'scientific' },
    }),
    run: (make) =>
      withMounted(make, 'first', ({ e }) => {
        e.select(A1);
        const before = e.snapshot().revision;
        let result = '';
        const h = heard(
          e,
          () => null,
          () => (result = code(runToolbarCommand(e, 'number.format', 'scientific')))
        );
        return {
          result,
          notices: h.seen.length,
          revisions: e.snapshot().revision - before,
          format: formatOf(e.snapshot()),
        };
      }),
  },
  {
    spec: spec({
      check: 'commands.core.toolbar-now.refused-while-loading',
      subject: 'toolbarNowStyles',
      state: 'active',
      role: 'control',
      expected: 'refused-loading',
      books: ['first', 'second'],
      input: { steps: ['load-second', 'number.format=scientific', 'settle'] },
      want: { loading: 'loading', result: 'loading', second: 'ready', format: 'general' },
    }),
    run: (make) =>
      withMounted(make, 'first', async ({ e }) => {
        const pending = e.load(BOOKS.second());
        const loading = e.snapshot().status;
        const result = code(runToolbarCommand(e, 'number.format', 'scientific'));
        const second = (await pending).status;
        e.select(A1);
        return { loading, result, second, format: formatOf(e.snapshot()) };
      }),
  },
];

/**
 * The cases of the input listener of the cell editor, in the four consumer states: an open edit
 * hears an `input` event, a closed edit takes no draft from it, a new edit hears it again, and a
 * destroyed editor hears nothing. And the store change, which reads the workbook index: a new
 * sheet shows in the snapshot.
 */
const EDITOR_CASES: readonly CoreCase[] = [
  {
    spec: spec({
      check: 'commands.core.cell-input.open-hears',
      subject: 'cellInputListener',
      state: 'active',
      role: 'positive',
      expected: 'draft-follows',
      input: { steps: ['begin-a1', 'type-x9'] },
      want: { begun: 'ok', typed: true, editing: true, editText: 'x9', editChanged: true },
    }),
    run: (make) =>
      withMounted(make, 'first', (m) => {
        m.e.select(A1);
        const begun = code(m.e.beginEdit(''));
        const typed = typeInto(inputOf(m), 'x9');
        return { begun, typed, ...draft(m.e) };
      }),
  },
  {
    spec: spec({
      check: 'commands.core.cell-input.closed-ignores',
      subject: 'cellInputListener',
      state: 'inactive',
      role: 'positive',
      expected: 'closed-ignores',
      input: { steps: ['begin-a1', 'commit', 'type-x9'] },
      want: { committed: 'ok', typed: true, editing: false, editText: null, content: '' },
    }),
    run: (make) =>
      withMounted(make, 'first', (m) => {
        m.e.select(A1);
        m.e.beginEdit('');
        const committed = code(m.e.commitEdit());
        const typed = typeInto(inputOf(m), 'x9');
        m.e.select(A1);
        return {
          committed,
          typed,
          editing: m.e.snapshot().editing,
          editText: m.e.snapshot().editText ?? null,
          content: m.e.snapshot().activeCell?.content ?? null,
        };
      }),
  },
  {
    spec: spec({
      check: 'commands.core.cell-input.new-edit-hears',
      subject: 'cellInputListener',
      state: 'reopened',
      role: 'positive',
      expected: 'draft-follows',
      input: { steps: ['begin-a1', 'cancel', 'begin-a1', 'type-x9'] },
      want: { typed: true, editing: true, editText: 'x9', editChanged: true },
    }),
    run: (make) =>
      withMounted(make, 'first', (m) => {
        m.e.select(A1);
        m.e.beginEdit('');
        m.e.cancelEdit();
        m.e.beginEdit('');
        const typed = typeInto(inputOf(m), 'x9');
        return { typed, ...draft(m.e) };
      }),
  },
  {
    spec: spec({
      check: 'commands.core.cell-input.destroyed-silent',
      subject: 'cellInputListener',
      state: 'disposed',
      role: 'positive',
      expected: 'destroyed-silent',
      input: { steps: ['begin-a1', 'destroy', 'type-x9'] },
      want: { typed: true, thrown: false, notices: 0, editing: false },
    }),
    run: (make) =>
      withMounted(make, 'first', (m) => {
        m.e.select(A1);
        m.e.beginEdit('');
        const input = inputOf(m);
        m.e.destroy();
        let notices = 0;
        const off = m.e.subscribe(() => void (notices += 1));
        let thrown = false;
        let typed = false;
        try {
          typed = typeInto(input, 'x9');
        } catch {
          thrown = true;
        }
        off();
        return { typed, thrown, notices, editing: m.e.snapshot().editing };
      }),
  },
  {
    spec: spec({
      check: 'commands.core.store-change.sheet-shows',
      subject: 'storeChange',
      state: 'active',
      role: 'positive',
      expected: 'sheet-shows',
      input: { steps: ['add-sheet', 'enter-a1'] },
      want: { added: 'ok', sheetsAfterAdd: 2, entered: 'ok', sheetsAfterValue: 2 },
    }),
    run: (make) =>
      withMounted(make, 'first', (m) => {
        // A new sheet changes the workbook index, which the store change reads; a value does not.
        const added = code(m.e.addSheet('N'));
        const sheetsAfterAdd = m.e.snapshot().sheets.length;
        const entered = code(m.e.enterValue('4', A1));
        return {
          added,
          sheetsAfterAdd,
          entered,
          sheetsAfterValue: m.e.snapshot().sheets.length,
        };
      }),
  },
];

/** Whether `s` is the empty snapshot of a destroyed editor: nothing of the workbook stays. */
const cleared = (s: EditorSnapshot) =>
  s.status === 'empty' &&
  s.sheets.length === 0 &&
  s.activeSheet === -1 &&
  s.activeCell === null &&
  s.selection === null &&
  s.selectionRef === null &&
  !s.editing &&
  s.editText === null &&
  s.refusal === null;

/**
 * Listen to `e` as a host that saves on each edit does: for each `change` with no `source`, save,
 * and read whether the notice shows the edit `9` in A1 of the open workbook.
 */
function saveOnChange(e: XlsxEditorInstance) {
  const out = {
    heard: 0,
    closes: 0,
    at: 'none',
    bytes: null as Uint8Array | null,
    rejected: 'none',
  };
  e.on('change', (change) => {
    if (change.source) {
      out.closes += 1;
      return;
    }
    out.heard += 1;
    const s = e.snapshot();
    out.at = s.status === 'ready' && !s.editing && shows(s, '9') ? 'edited' : 'other';
    out.bytes = e.save() ?? out.bytes;
  });
  e.on('rejection', (r) => void (out.rejected = r.code));
  return out;
}

/**
 * The cases of `destroy` (`editor-instance.ts`): the listeners hear the commit of the open edit,
 * or its `edit-dropped` refusal, while the workbook is still open, so a save holds the edit. Then
 * the snapshot is the empty one. A load that runs at the destroy opens nothing.
 */
const DESTROY_CASES: readonly CoreCase[] = [
  {
    spec: spec({
      check: 'commands.core.destroy.saves-last-edit',
      subject: 'apiDestroy',
      state: 'editable',
      role: 'positive',
      expected: 'edit-saved-then-empty',
      input: { steps: ['edit-a1', 'save-on-change', 'destroy'] },
      want: {
        began: 'ok',
        heard: 1,
        closes: 0,
        at: 'edited',
        rejected: 'none',
        reopened: true,
        cleared: true,
      },
    }),
    run: (make) =>
      withMounted(make, 'first', async ({ e }) => {
        e.select(A1);
        const began = code(e.setEditText('9'));
        const h = saveOnChange(e);
        e.destroy();
        return {
          began,
          heard: h.heard,
          closes: h.closes,
          at: h.at,
          rejected: h.rejected,
          reopened: await opensWith(make, h.bytes, '9'),
          cleared: cleared(e.snapshot()),
        };
      }),
  },
  {
    spec: spec({
      check: 'commands.core.destroy.drops-composing',
      subject: 'apiDestroy',
      state: 'editable',
      role: 'positive',
      expected: 'edit-dropped-then-empty',
      input: { steps: ['compose-a1', 'save-on-change', 'destroy'] },
      want: { began: 'ok', heard: 0, closes: 0, rejected: 'edit-dropped', cleared: true },
    }),
    run: (make) =>
      withMounted(make, 'first', ({ e }) => {
        e.select(A1);
        const began = code(e.setEditText('9', { composing: true }));
        const h = saveOnChange(e);
        e.destroy();
        return {
          began,
          heard: h.heard,
          closes: h.closes,
          rejected: h.rejected,
          cleared: cleared(e.snapshot()),
        };
      }),
  },
  {
    spec: spec({
      check: 'commands.core.destroy.running-load-opens-nothing',
      subject: 'apiDestroy',
      state: 'editable',
      role: 'control',
      expected: 'load-refused',
      books: ['first', 'second'],
      // Four turns: the read of the small workbook has ended, and its result waits (`loadBytes`).
      input: { steps: ['load-second', 'turns-4', 'destroy'] },
      want: { before: 'loading', answer: 'empty', same: true, notices: 0, cleared: true },
    }),
    run: (make) =>
      withMounted(make, 'first', async ({ e }) => {
        const running = e.load(BOOKS.second());
        for (let i = 0; i < 4; i++) await Promise.resolve();
        const before = e.snapshot().status;
        let notices = 0;
        e.subscribe(() => void (notices += 1));
        e.destroy();
        const answer = await running;
        return {
          before,
          answer: answer.status,
          same: answer === e.snapshot(),
          notices,
          cleared: cleared(e.snapshot()),
        };
      }),
  },
];

/** The cells with content that End reads: the last one of the row, and none in an empty row. */
const KEY_CASES: readonly CoreCase[] = (['gridFacts', 'gridFactsIndex'] as const).map(
  (subject) => ({
    spec: spec({
      check: 'commands.core.keys.end-reads-row',
      subject,
      state: 'active',
      role: 'positive',
      expected: 'last-content',
      books: ['frozen'],
      input: { steps: ['select-a2', 'key-end', 'select-b3', 'key-end'] },
      want: { filled: 'C2', empty: 'B3' },
    }),
    run: (make) =>
      withMounted(make, 'frozen', ({ e, scroller, key }) => {
        const endFrom = (row: number, col: number) => {
          e.select({ row, col });
          key(scroller(), 'End');
          return e.snapshot().activeCell?.ref ?? null;
        };
        return { filled: endFrom(1, 0), empty: endFrom(2, 1) };
      }),
  })
);

/** The fixed core cases. */
export const CORE_CASES: readonly CoreCase[] = [
  ...SAVE_CASES,
  ...GRID_CASES,
  ...TOOLBAR_CASES,
  ...EDITOR_CASES,
  ...DESTROY_CASES,
  ...KEY_CASES,
  ...DISMISS_CASES,
  ...SELECT_CASES,
];
