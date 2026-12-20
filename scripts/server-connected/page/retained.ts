import type { EditorConnectionState } from '../../../packages/core/src/editor/connected-editor';
import { describeCommand } from './recovery';

// A retained command is a local copy. Dismissing it never resubmits the
// input or undoes a change the writer might already have accepted.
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
  let index = 0,
    cell = 0;
  function paint() {
    const total = commands.length + Number(draft !== null);
    panel.hidden = total === 0;
    if (!total) {
      count.textContent = reason.textContent = target.textContent = value.value = '';
      index = cell = 0;
      return;
    }
    index = Math.min(total - 1, Math.max(index, 0));
    const selected = commands[index];
    const entry = selected
      ? describeCommand(selected.command, cell)
      : { target: 'Open draft', input: draft!, count: 1 };
    count.textContent = 'Unconfirmed edit ' + (index + 1) + ' of ' + total;
    reason.textContent = selected
      ? 'reason' in selected
        ? 'Kept for review · ' + selected.reason.replaceAll('-', ' ')
        : selected.state === 'queued'
          ? 'Waiting to send'
          : 'The server might have applied this edit.'
      : 'Copy this text before ending the session.';
    prev.disabled = index === 0;
    next.disabled = index === total - 1;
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
    dismiss.onclick = () => {
      if (
        selected &&
        'reason' in selected &&
        confirm('Dismiss this local copy of the edit? This does not change the workbook.')
      )
        cancel(selected.inputId);
    };
  }
  prev.onclick = () => {
    index--;
    cell = 0;
    paint();
  };
  next.onclick = () => {
    index++;
    cell = 0;
    paint();
  };
  return (
    view: Pick<EditorConnectionState, 'unconfirmed' | 'pending'> | null,
    interrupted = false,
    text: string | null = null
  ) => {
    const prior = commands[index];
    commands = !view ? [] : interrupted ? [...view.unconfirmed, ...view.pending] : view.unconfirmed;
    draft = text;
    if (!prior || prior.inputId !== commands[index]?.inputId) cell = 0;
    paint();
  };
}
