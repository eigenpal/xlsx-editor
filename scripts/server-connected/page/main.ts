// The page owns the transport. Both adapters share the same edit, save and
// calculation paths. The example uses no customer data and has no file picker.
import type { XlsxEditorInstance } from '@xlsx-editor.dev/core/editor';
import {
  connectEditor,
  connectedResultsOf,
} from '../../../packages/core/src/editor/connected-editor';
import { awaitsAnswer, endQuestion, recovery, savedNotice } from './recovery';
import { keepFocus } from './keep-focus';
import { retained } from './retained';
import { followTotal } from './follow-total';
import { quantityGuide, savedCopy, showTotal } from './result';
import { BASE } from '../cases';
import { createLoopbackTransport, downloadSaved } from '../transport/browser-transport';
const root = document.querySelector<HTMLElement>('#editor')!;
const guide = document.querySelector<HTMLElement>('.guide p')!;
const phase = document.querySelector<HTMLElement>('#phase')!;
const revision = document.querySelector<HTMLElement>('#revision')!;
const message = document.querySelector<HTMLElement>('#message')!;
const total = document.querySelector<HTMLOutputElement>('#total')!;
const state = document.querySelector<HTMLElement>('#status')!;
const calculate = document.querySelector<HTMLButtonElement>('#calculate')!;
const save = document.querySelector<HTMLButtonElement>('#save')!;
const retry = document.querySelector<HTMLButtonElement>('#retry')!;
const end = document.querySelector<HTMLButtonElement>('#end')!;
const transport = createLoopbackTransport({ base: BASE, watches: true });
const manual = 'The server calculates only when you select Calculate.';
function say(text: string) {
  message.textContent = text;
}
function label(text: string) {
  return text.charAt(0).toUpperCase() + text.slice(1).replaceAll('-', ' ');
}

async function start(editor: XlsxEditorInstance) {
  await transport.attach();
  const bytes = await transport.workbook();
  await editor.load(bytes);
  const staged: { copy?: { revision: number; blob: Blob; name: string; message: string } } = {};
  let ended = false;
  /** The page waits for an answer about its edits: a stopped write can hold a retry or a reconnect. */
  let recovering = false;
  const binding = connectEditor(editor, {
    transport,
    followViewport: true,
    async save({ revision }) {
      const result = await transport.save(revision);
      if (!result.ok) {
        if (result.offers.includes('stale-save') || result.code === 'calculation-required')
          return 'calculation-required';
        return 'refused';
      }
      // Hold bytes until the editor confirms that the revision, connection
      // and current input still match after the asynchronous delivery.
      staged.copy = { revision, blob: result.blob, ...savedCopy(result.calculation) };
      return 'saved';
    },
  });
  if (!binding.ok) throw Error(binding.code);
  const session = binding.connection;
  const showKept = retained((id) => session.cancel(id));
  const panel = document.querySelector<HTMLElement>('#kept')!;
  const focus = keepFocus(root, panel, () => editor.focus());
  const followed = followTotal(transport, render);
  function render() {
    if (!ended) focus.during(update);
  }
  function update() {
    const view = session.state();
    const status = view.connection;
    const pending = view.pending.length;
    const problem = recovery(view, transport.status());
    const online = !problem && status.phase === 'online' && view.mirror === 'in-step';
    recovering = awaitsAnswer(recovering, !!problem, online, pending);
    // The editor accepts edits offline. In every other wait its draft can only be copied.
    root.inert = !!problem || (!online && status.phase !== 'offline');
    const snapshot = editor.snapshot();
    showKept(
      view,
      recovering,
      root.inert && recovering && (snapshot.composing || snapshot.editChanged)
        ? snapshot.editText
        : null
    );
    const retryWatch = !problem && transport.watchState() === 'down';
    retry.hidden = !problem?.retry && !retryWatch;
    retry.textContent = retryWatch ? 'Retry total' : 'Retry';
    const idle =
      online &&
      !pending &&
      !view.saving &&
      status.calculation !== 'queued' &&
      status.calculation !== 'calculating';
    calculate.disabled = save.disabled = !idle;
    end.disabled = online && (pending > 0 || view.saving);
    phase.textContent = pending && online ? `Sending ${pending}` : label(status.phase);
    phase.dataset.state = status.phase;
    revision.textContent = status.revision < 1 ? '' : `Revision ${status.revision}`;
    const results = connectedResultsOf(editor);
    const visible = showTotal(online, pending, status.calculation, results);
    const answer = followed.answer(status.generation, results, visible);
    total.dataset.source = answer === visible ? 'view' : 'watch';
    state.textContent = answer.tag;
    state.dataset.state = answer.tag.toLowerCase();
    total.value = answer.text;
    const instruction = quantityGuide(online, view.unconfirmed.length, answer);
    guide.hidden = !!problem || view.unconfirmed.length > 0;
    // Keep the line in place during confirmation. A click must still reach the same cell.
    guide.classList.toggle('paused', !instruction);
    if (instruction && guide.textContent !== instruction) guide.textContent = instruction;
    if (problem) say(problem.reason);
    else if (status.phase === 'offline') say('Waiting for the server. Keep this page open.');
    else if (recovering)
      say('Checking the edits with the server. If it does not answer, you can end the session.');
    else if (answer.incomplete)
      say('Calculation is incomplete. A saved copy can contain old results.');
    // The grid displays and announces local command refusals until dismissal.
    // The session keeps the last refusal even after the selection changes.
    else if (status.viewRefusal) say(label(status.viewRefusal));
    else if (status.calculationReason) say(label(status.calculationReason));
    else if (pending) say('Waiting for confirmation…');
    else if (online && status.calculation === 'stale')
      say('Select Calculate to update formula results.');
    else if (view.unconfirmed.some((u) => u.reason === 'write-capacity'))
      say('The server refused an edit. Review it below. Your confirmed edits did not change.');
    else if (answer.tag === 'Error')
      say('The total has a formula error. Check the formula and its inputs.');
    else if (answer.tag === 'Current')
      say(
        view.unconfirmed.length
          ? 'The total uses confirmed edits only. Review the edits below.'
          : 'The server confirmed this result. You can save a copy.'
      );
    else if (answer.tag === 'Entered' || answer.tag === 'Empty')
      say('D4 has no total formula. Undo the edit or enter a formula to calculate the total.');
    else if (answer.tag === 'Outside view')
      say(
        retryWatch
          ? 'The total is offline. Retry the total or return to D4.'
          : transport.watchState() === 'reopening'
            ? 'Reconnecting to the total…'
            : 'Return to D4 to read the total.'
      );
    else if (answer.tag === 'Updating') say('Waiting for the latest results…');
    else if (status.calculation === 'queued' || status.calculation === 'calculating')
      say('The server is calculating…');
    else if (online) say(manual);
  }
  const unsubscribe = session.subscribe(render);
  const stopTransport = transport.subscribe(render);
  retry.onclick = () => {
    if (ended) return;
    const problem = recovery(session.state(), transport.status());
    if (problem?.retry === 'connect' || (!problem && transport.watchState() === 'down'))
      transport.retry();
    else if (problem?.retry === 'resync') session.resync();
    render();
  };
  calculate.onclick = () => {
    const result = session.calculate();
    if (!result.ok) say(label(result.code));
  };
  save.onclick = async () => {
    if (ended || session.state().saving) return;
    const result = await session.save();
    const copy = staged.copy;
    delete staged.copy;
    if (ended) return;
    if (recovery(session.state(), transport.status())) return render();
    if (!result.ok) return say(label(result.code));
    if (result.outcome !== 'saved') return say('Calculate the workbook before you save.');
    const current = session.state();
    const snapshot = editor.snapshot();
    if (
      !copy ||
      copy.revision !== result.revision ||
      current.connection.revision !== result.revision ||
      current.connection.phase !== 'online' ||
      current.pending.length ||
      current.mirror !== 'in-step' ||
      snapshot.composing ||
      snapshot.editChanged
    )
      return say('The workbook changed. Save it again.');
    try {
      downloadSaved(document, copy.blob, copy.name);
      say(savedNotice(copy.message, copy.revision, current.unconfirmed.length));
    } catch {
      say('The download failed. Save the copy again.');
    }
  };
  for (const b of [
    save,
    end,
    calculate,
    retry,
    ...document.querySelectorAll<HTMLButtonElement>('#kept button'),
  ])
    b.onmousedown = (e) => e.preventDefault();
  const leave = () => {
    if (ended) return;
    ended = true;
    delete staged.copy;
    unsubscribe();
    stopTransport();
    followed.dispose();
    focus.dispose();
    retry.hidden = true;
    showKept(null);
    session.disconnect();
    void transport.close();
    root.inert = true;
    save.disabled = end.disabled = calculate.disabled = true;
    guide.hidden = true;
    phase.textContent = 'Session ended';
    phase.dataset.state = 'ended';
    state.textContent = 'Closed';
    state.dataset.state = 'closed';
    total.value = '—';
    say('The session is closed. Start a new session to edit again.');
  };
  end.onclick = () => {
    const snapshot = editor.snapshot();
    const view = session.state();
    const draft = snapshot.composing || snapshot.editChanged;
    // An inert editor cannot finish or cancel the draft: the question below covers it.
    if (!root.inert && draft)
      return say('Finish or cancel the cell edit before you end the session.');
    if (view.connection.phase === 'online' && !recovering && (view.saving || view.pending.length))
      return say('Wait for the server to confirm the change.');
    const question = endQuestion(view, draft);
    if (question && !confirm(question)) return;
    leave();
  };
  window.addEventListener('pagehide', leave, { once: true });
  try {
    await transport.open(session);
  } catch {
    // A failed channel still has an attached workbook and a retry path.
    if (ended) return;
    if (transport.status().state !== 'down') {
      leave();
      throw Error('open');
    }
  }
  render();
}
function ready(editor: XlsxEditorInstance) {
  void start(editor).catch(() => {
    void transport.close();
    root.inert = true;
    guide.hidden = true;
    phase.textContent = 'Unavailable';
    say(
      'The workbook could not open. Check that the local server is ready and start a new session.'
    );
  });
}

// Both adapters compose the same parts in the layout of the standard demo.
const { mount } =
  new URLSearchParams(location.search).get('adapter') === 'vue'
    ? await import('./vue-editor')
    : await import('./react-editor');
mount(root, ready);
