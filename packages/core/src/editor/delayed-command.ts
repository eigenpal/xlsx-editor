// The stamp of a delayed command: a command whose work ends after an `await`, such as Edit >
// Paste, which waits for the read of the system clipboard. The stamp holds what the command was
// issued on: the workbook, its load state, the shown sheet, the revision, the selection and its
// active cell, the mode and the count of its changes (`noteModeChange`), and the open cell edit
// (`EditTextMark`): the edit by identity, so a cancel and a new edit with the same text is
// another edit, the count of its changes, so a composition or a change and its undo counts, and
// its text with the selected range of the input. When the work ends, the command runs only if
// all of these hold then. The selection is compared when the work ends: a move away and back
// to the same selection is the same selection. Otherwise the command is refused, and nothing
// else changes: an edit on another workbook, sheet, selection or draft is never the edit that
// the user asked for. A refusal shows only while the workbook of the command still shows. A
// workbook that another open replaced, or that closed, gets no refusal from a command of the
// workbook before it.
//
// The stamp also holds the intent of the clipboard: the copy or cut that waits, by its token,
// the count of copies and cuts (`WorkbookClipboard.copies`), and the writes of the system
// clipboard that this editor started (`writeClipboard`), with each copy or cut that the browser
// wrote in a clipboard event of the grid or of a cell edit (`noteBrowserWrite`). A copy, a cut,
// or the end of one (Escape) after the issue changes the intent, also a copy and Escape
// together, so a paste never takes a copy or cut that came after its press. While a write runs
// at the issue, the last write, also one of the browser, must have ended well, with its own text
// in the read (`readHolds`): else the read can give the text of an older write, or the text from
// before them. An older write that ended after the last one ended put its own text back: a read
// of that text is refused until the next write. The last write owns the clipboard: an older
// write that fails, or a write of text that ends a copy or cut of cells, changes no intent of a
// delayed paste (`endFailedCopy`, `releasePending`), and that paste never takes those cells. A
// paste never takes a copy or cut whose write through the editor still runs or failed
// (`tokenWritten`).
//
// A write of the system clipboard (`writeClipboard`) gives its outcome: none when the window has
// no clipboard that a page can write or the write throws, else a promise that rejects when the
// browser refuses it. A cut of the text of a cell edit removes the text only after the write
// ended, and only on the edit, the text and the range of its press: a failed write or a change
// keeps the text, and the refusal says so (`clipboard-write`, `stale-revision`). A write that
// fails later shows its refusal only at the revision and with the cell edit of its command
// (`refuseCurrent`): a later draft keeps its own state.

import { editingOf } from './cell-editing.ts';
import { clipboardOf } from './clipboard.ts';
import type { EditRefusal } from './cell-input.ts';
import type { EditTextMark } from './cell-editor.ts';
import type { XlsxEditorInstance } from './xlsx-editor.ts';

/** What a delayed command was issued on (`stampOf`). */
export interface CommandStamp {
  /** The workbook document, by identity, or null when none showed. */
  readonly workbook: object | null;
  /** The state of the issue, as text, so that one comparison checks all of it. */
  readonly state: string;
  /**
   * The last write of the system clipboard that the editor started, when a write still ran at
   * the issue, or null when none ran: the write whose text the read must give.
   */
  readonly writing: ClipboardWrite | null;
  /** The text that an older write put back after the last write, or null (`readHolds`). */
  readonly stale: string | null;
  /** The revision of the workbook at the issue. */
  readonly revision: number;
  /** The open cell edit at the issue, by identity, or null (`EditTextMark.edit`). */
  readonly edit: object | null;
}

/** A write of the system clipboard that an editor started, with its text and how it ended. */
export interface ClipboardWrite {
  readonly text: string;
  /** `written` once `writeText` resolved, `failed` once it rejected. */
  state: 'running' | 'written' | 'failed';
}

/**
 * The writes of the system clipboard that each editor started: a count, those that run, the
 * last one while any runs, the text that an older write put back after the last one (`stale`),
 * and the token of the last copy or cut through the editor with the state of its write. Only a
 * write that runs, the last one while any runs, and the stale text keep a text.
 */
interface EditorWrites {
  started: number;
  readonly running: Set<ClipboardWrite>;
  last: ClipboardWrite | null;
  stale: string | null;
  copy: { readonly token: string; state: ClipboardWrite['state'] } | null;
}
const writes = new WeakMap<object, EditorWrites>();

function writesOf(editor: object): EditorWrites {
  let w = writes.get(editor);
  if (!w)
    writes.set(
      editor,
      (w = { started: 0, running: new Set(), last: null, stale: null, copy: null })
    );
  return w;
}

/**
 * Count a copy or cut that the browser wrote for `editor` in a clipboard event, with its `text`:
 * the grid's own copy or cut, or the browser's copy or cut of the text of the open cell edit
 * when its event was not canceled. The browser writes it when the event ends, so it ends well at
 * once. It is the last write: while an older write of the editor runs, a read must give `text`,
 * and a delayed paste or cut of an earlier press is refused, as after a copy through the editor.
 */
export function noteBrowserWrite(editor: object, text: string): void {
  const w = writesOf(editor);
  w.started += 1;
  w.stale = null;
  w.last = w.running.size ? { text, state: 'written' } : null;
}

/** The copy or cut of cells of each editor that a write of the text of a cell edit ended. */
const released = new WeakMap<object, string>();

/**
 * End, with no word, the copy or cut of cells `token` of `editor` while it waits: a copy or cut
 * of the text of a cell edit replaced it on the system clipboard (`WorkbookClipboard.unmark`).
 * The intent of a delayed paste that the write ran for does not change (`stateOf`): the paste
 * takes the text of that write as plain text, and never the cells. Escape, another copy or cut,
 * or a write that fails still changes it.
 */
export function releasePending(editor: object, token: string): void {
  const clipboard = clipboardOf(editor);
  if (clipboard?.pendingToken() !== token) return;
  clipboard.unmark(token);
  released.set(editor, token);
}

/** The count of the writes that `editor` started, and of the browser (`noteBrowserWrite`). */
export function writesStarted(editor: object): number {
  return writes.get(editor)?.started ?? 0;
}

/**
 * End the copy or cut of cells `token` of `editor` whose write failed. `order` is the count of
 * writes when it started (`writesStarted`). While no write started after it, its text did not
 * reach the system clipboard, and the copy or cut ends as a change of the clipboard: a delayed
 * paste of an earlier press is refused. A later write, of the editor or of the browser, owns the
 * clipboard: the failure is then no change of the intent of a delayed paste (`releasePending`),
 * which takes the text of that later write as plain text, and never these cells.
 */
export function endFailedCopy(editor: object, token: string, order: number): void {
  if (writesStarted(editor) > order) releasePending(editor, token);
  else clipboardOf(editor)?.unmark(token);
}

/** The count of the changes of mode of each editor (`noteModeChange`). */
const modeChanges = new WeakMap<object, number>();

/**
 * Count a change of the mode of `editor`. A delayed command compares the count, so a change and
 * back is refused. A `setMode` call with the mode that the editor has changes nothing and does
 * not count, although `modeRequests` counts it for the hosts.
 */
export function noteModeChange(editor: object): void {
  modeChanges.set(editor, (modeChanges.get(editor) ?? 0) + 1);
}

/**
 * Whether a paste can take the copy or cut `token`: its write through the editor, if it had
 * one, ended well. A cut whose write still runs or failed is never taken: the text that a
 * paste read is not its text, and a cut that a paste took cannot be told that its write failed.
 */
export function tokenWritten(editor: object, token: string): boolean {
  const copy = writes.get(editor)?.copy;
  return copy?.token !== token || copy.state === 'written';
}

/**
 * Write `text` to the system clipboard `clipboard` for `editor`, and keep the write until it
 * ends, so that a delayed paste can tell (`stampOf`). `starting` runs when the editor counts the
 * write, before `writeText` runs: a stamp that it takes holds the state before any code of the
 * clipboard ran. Returns null when no write started: the clipboard has no `writeText`, or it
 * threw. Else the write, which rejects when it failed.
 */
export function writeClipboard(
  editor: object,
  clipboard: Clipboard | undefined,
  text: string,
  starting?: () => void,
  token?: string
): Promise<void> | null {
  if (typeof clipboard?.writeText !== 'function') return null;
  const w = writesOf(editor);
  w.started += 1;
  const write: ClipboardWrite = { text, state: 'running' };
  w.running.add(write);
  w.last = write;
  w.stale = null;
  // The write of a copy or cut belongs to its token until it ends well (`tokenWritten`).
  const copy = token === undefined ? null : { token, state: write.state };
  if (copy) w.copy = copy;
  const end = (state: 'written' | 'failed') => () => {
    write.state = state;
    if (copy) copy.state = state;
    // An older write that ends well after the last write ended puts its own text back.
    const last = w.last;
    if (state === 'written' && last && last !== write && last.state === 'written')
      w.stale = lines(write.text) === lines(last.text) ? null : write.text;
    w.running.delete(write);
    // With no write that runs, no read needs a text: the editor keeps none.
    if (w.running.size === 0) w.last = null;
  };
  starting?.();
  let written: Promise<void>;
  try {
    written = Promise.resolve(clipboard.writeText(text));
  } catch {
    end('failed')();
    return null;
  }
  written.then(end('written'), end('failed'));
  return written;
}

function stateOf(editor: XlsxEditorInstance): string {
  const s = editor.snapshot();
  const active = s.selection?.active;
  const mark = editingOf(editor)?.textMark ?? null;
  return JSON.stringify([
    s.status,
    s.revision,
    s.activeSheet,
    s.selectionRef,
    active?.row,
    active?.col,
    s.selection?.activeRange ?? 0,
    s.mode,
    // A change of mode and back counts, as a copy and Escape counts (`copies`). A call with the
    // mode that the editor has does not (`noteModeChange`).
    modeChanges.get(editor) ?? 0,
    s.editing,
    s.editText,
    s.composing,
    mark && [mark.changes, mark.text, mark.start, mark.end],
    // A copy or cut of cells that a write of text ended still counts as the one that waited.
    clipboardOf(editor)?.pendingToken() ?? released.get(editor) ?? null,
    clipboardOf(editor)?.copies() ?? 0,
    writes.get(editor)?.started ?? 0,
  ]);
}

/** The stamp of a command that `editor` issues now. */
export function stampOf(editor: XlsxEditorInstance): CommandStamp {
  const w = writes.get(editor);
  return {
    workbook: editingOf(editor)?.target?.store ?? null,
    state: stateOf(editor),
    // The last write, also one that ended, while an older write runs: the read must give its
    // text, else it can give the text of the older write (`readHolds`). With no write that
    // runs, the editor keeps no last write, and a read can give any text.
    writing: w?.last ?? null,
    stale: w?.stale ?? null,
    revision: editor.snapshot().revision,
    edit: editingOf(editor)?.textMark?.edit ?? null,
  };
}

/** The line breaks (`\r\n`, `\r`, or `\n`) and one trailing line break do not count. */
const lines = (t: string) => t.replace(/\r\n?/g, '\n').replace(/\n$/, '');

/**
 * Whether `text`, read for the command of `stamp`, holds the last write of its issue: that write
 * ended well, and `text` is its text. A read while it still runs, or after it failed, can give
 * the text from before it, also when that text is the same, and an older write can give its own.
 * With no write at the issue, a read is refused only when it gives the text that an older write
 * put back after the last write ended (`stale`).
 */
export function readHolds(stamp: CommandStamp, text: string | undefined): boolean {
  const write = stamp.writing;
  const read = lines(text ?? '');
  if (write) return write.state === 'written' && lines(write.text) === read;
  // The text that an older write put back after the last write is not the last copy or cut.
  return stamp.stale === null || lines(stamp.stale) !== read;
}

/** Whether the state and the open cell edit of `stamp` still hold in `editor`. */
function stillHolds(editor: XlsxEditorInstance, stamp: CommandStamp): boolean {
  const edit = editingOf(editor)?.textMark?.edit ?? null;
  return edit === stamp.edit && stateOf(editor) === stamp.state;
}

/** Whether the workbook, the state and the open cell edit of `stamp` all still hold. */
export function stampHolds(editor: XlsxEditorInstance, stamp: CommandStamp): boolean {
  return workbookShows(editor, stamp) && stillHolds(editor, stamp);
}

/**
 * Whether `mark` is the mark of the open cell edit of `editor` now: the same edit, with no
 * change since, and the same text and selected range. The last check before a delayed command
 * changes the text of the edit.
 */
export function markHolds(editor: XlsxEditorInstance, mark: EditTextMark): boolean {
  const now = editingOf(editor)?.textMark;
  return (
    now !== null &&
    now !== undefined &&
    now.edit === mark.edit &&
    now.changes === mark.changes &&
    now.text === mark.text &&
    now.start === mark.start &&
    now.end === mark.end
  );
}

/** Whether the workbook of `stamp` still shows, ready, in `editor`. */
function workbookShows(editor: XlsxEditorInstance, stamp: CommandStamp): boolean {
  const workbook = editingOf(editor)?.target?.store ?? null;
  return (
    stamp.workbook !== null && workbook === stamp.workbook && editor.snapshot().status === 'ready'
  );
}

/**
 * Run `work`, the end of a delayed command, only if everything of `stamp` still holds, and the
 * command's own check `holds` (for a paste, `readHolds`). Else
 * refuse with `stale-revision` for `command`, while the workbook of the command still shows.
 */
export function runStamped(
  editor: XlsxEditorInstance,
  stamp: CommandStamp,
  command: EditRefusal['command'],
  holds: boolean,
  work: () => void
): void {
  if (holds && workbookShows(editor, stamp) && stillHolds(editor, stamp)) work();
  else refuseStamped(editor, stamp, { code: 'stale-revision', command });
}

/** Show `refusal` of a delayed command, only while the workbook of `stamp` still shows. */
export function refuseStamped(
  editor: XlsxEditorInstance,
  stamp: CommandStamp,
  refusal: EditRefusal
): void {
  if (workbookShows(editor, stamp)) editingOf(editor)?.refuse(refusal);
}

/**
 * Show `refusal` of a write that failed after its command returned, only while the workbook of
 * `stamp` shows at the revision of the stamp, with the cell edit of the stamp (or none): a
 * later edit or a later cell edit is not the command whose write failed, and keeps its own
 * state and refusal.
 */
export function refuseCurrent(
  editor: XlsxEditorInstance,
  stamp: CommandStamp,
  refusal: EditRefusal
): void {
  const edit = editingOf(editor)?.textMark?.edit ?? null;
  if (workbookShows(editor, stamp) && editor.snapshot().revision === stamp.revision)
    if (edit === stamp.edit) editingOf(editor)?.refuse(refusal);
}
