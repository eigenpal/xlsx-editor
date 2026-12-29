import type { EditorConnectionState } from '../../../packages/core/src/editor/connected-editor';
import {
  describeCommand,
  dismissQuestion,
  keptReason,
  notApplied,
  UNKNOWN_OUTCOME,
} from './recovery';

// A retained command is a local copy. Dismissing it never resubmits the
// input or undoes a change the writer might already have accepted.
// The panel follows one record by its input id, never by its position. A later
// refusal, a lost connection or a replay cannot replace the record that the reader
// sees while that record is still in the list.
export function retained(
  cancel: (id: number) => boolean,
  document: Document = globalThis.document
) {
  const panel = document.querySelector<HTMLElement>('#kept')!;
  const count = document.querySelector<HTMLElement>('#kept-count')!;
  const reason = document.querySelector<HTMLElement>('#kept-reason')!;
  const target = document.querySelector<HTMLLabelElement>('#kept-target')!;
  const value = document.querySelector<HTMLTextAreaElement>('#kept-value')!;
  const prev = document.querySelector<HTMLButtonElement>('#previous')!;
  const next = document.querySelector<HTMLButtonElement>('#next')!;
  const dismiss = document.querySelector<HTMLButtonElement>('#dismiss')!;
  const part = document.querySelector<HTMLButtonElement>('#part')!;
  type Item =
    EditorConnectionState['unconfirmed'][number] | EditorConnectionState['pending'][number];
  let commands: readonly Item[] = [];
  let draft: string | null = null;
  /** The record in view: an input id, the open draft, or null when the panel is empty. */
  let shown: number | 'draft' | null = null;
  let cell = 0;
  const keys = () => [
    ...commands.map((c) => c.inputId),
    ...(draft === null ? [] : ['draft' as const]),
  ];
  function paint() {
    const listed = keys();
    const total = listed.length;
    panel.hidden = total === 0;
    if (!total) {
      count.textContent = reason.textContent = target.textContent = value.value = '';
      return;
    }
    const index = listed.indexOf(shown!);
    const selected = commands[index];
    const entry = selected
      ? describeCommand(selected.command, cell)
      : { target: 'Open draft', input: draft!, count: 1 };
    const refused = !!selected && 'reason' in selected && notApplied(selected.reason);
    const position = 'edit ' + (index + 1) + ' of ' + total;
    count.textContent = (refused ? 'Refused ' : 'Unconfirmed ') + position;
    reason.textContent = selected
      ? 'reason' in selected
        ? keptReason(selected.reason, selected.command)
        : selected.state === 'queued'
          ? 'Waiting to send'
          : UNKNOWN_OUTCOME
      : 'Copy this text before ending the session.';
    // A disabled button loses the focus. At an end these stay focusable, and a press does nothing.
    prev.setAttribute('aria-disabled', String(index === 0));
    next.setAttribute('aria-disabled', String(index === total - 1));
    target.textContent =
      entry.target + (entry.count > 1 ? ' · Cell ' + (cell + 1) + ' of ' + entry.count : '');
    if (value.value !== entry.input) value.value = entry.input;
    value.hidden = !!selected && selected.command.kind !== 'edit';
    part.hidden = entry.count <= 1;
    dismiss.hidden = !selected || !('reason' in selected);
    part.onclick = () => {
      cell = (cell + 1) % entry.count;
      paint();
    };
    prev.onclick = () => show(listed[index - 1]);
    next.onclick = () => show(listed[index + 1]);
    dismiss.onclick = () => {
      if (!selected || !('reason' in selected)) return;
      const { inputId, reason, command } = selected;
      if (!confirm(dismissQuestion(position, reason, command))) return;
      // The record can leave while the question is open. Then there is nothing to dismiss.
      if (commands.some((c) => c.inputId === inputId && 'reason' in c)) cancel(inputId);
    };
  }
  function show(key: typeof shown | undefined) {
    if (key === undefined) return;
    shown = key;
    cell = 0;
    paint();
  }
  return (
    view: Pick<EditorConnectionState, 'unconfirmed' | 'pending'> | null,
    interrupted = false,
    text: string | null = null
  ) => {
    const before = keys();
    commands = !view ? [] : interrupted ? [...view.unconfirmed, ...view.pending] : view.unconfirmed;
    draft = text;
    const listed = keys();
    if (shown === null) {
      // A problem concerns the first edit without an answer. Otherwise start with the oldest
      // record: the cause comes before the steps that it held.
      const waits = interrupted && view?.pending.length;
      shown = listed[waits ? view.unconfirmed.length : 0] ?? null;
    } else if (!listed.includes(shown)) {
      // The record left the list. Show the one after it, or the last one.
      const prior = before.slice(0, before.indexOf(shown)).filter((k) => listed.includes(k));
      const at = prior.length ? listed.indexOf(prior.at(-1)!) + 1 : 0;
      shown = listed[Math.min(at, listed.length - 1)] ?? null;
      cell = 0;
    }
    paint();
  };
}
