// The same host consumes a change while active, after unsubscribe and after a new open.
// A notification alone proves little. Each listener reads the revision and the value,
// so delivery of a stale snapshot fails even when the number of calls is correct.
//
// `readerScenario` resolves every input of the sequence, setup included, from the seed.
// The run dispatches only those steps, and the runner digests the same steps.
import { toolbarCommandState } from '../../../packages/core/src/editor/toolbar-commands.ts';
import {
  ActionHarness,
  measureAction,
  type ActionWork,
  type StepObserver,
} from '../action-cases/harness.ts';
import {
  defineScenario,
  ScenarioPlayer,
  type EditorReads,
  type Scenario,
} from '../action-cases/scenario.ts';
import { cellNumber } from '../action-cases/workbooks.ts';

export const READS = {
  'grid.commands': { caller: 'toolbar.history', outcome: 'disabled-before-edit' },
  'grid.active': { caller: 'editor.enter-value', outcome: 'current-revision' },
  'grid.warm': { caller: 'editor.snapshot', outcome: 'current-value' },
  'grid.inactive': { caller: 'editor.enter-value', outcome: 'unsubscribed' },
  'grid.read-only': { caller: 'editor.enter-value', outcome: 'view-mode' },
  'grid.reopened': { caller: 'editor.enter-value', outcome: 'new-revision' },
} as const;
export type ReadCase = keyof typeof READS;
export interface ReadObservation {
  work: ActionWork;
  notifications: number;
  reads: number;
  ok: boolean;
}

/** The inputs of the reader sequence for `seed`: one target cell in column B. */
export function readerScenario(seed: number): Scenario {
  if (!Number.isSafeInteger(seed) || seed < 0) throw new Error('The seed is not a whole number.');
  const at = { row: seed % 16, col: 1 };
  return defineScenario('readers', { seed }, [
    { label: 'open', op: 'open', args: [] },
    { label: 'grid.commands', op: 'read-snapshots', args: [1] },
    { label: 'subscribe', op: 'subscribe', args: ['change'] },
    { label: 'grid.active', op: 'enter-value', args: ['7161', at] },
    { label: 'grid.warm', op: 'read-snapshots', args: [10] },
    { label: 'unsubscribe', op: 'unsubscribe', args: [] },
    { label: 'grid.inactive', op: 'enter-value', args: ['7162', at] },
    { label: 'view mode', op: 'set-mode', args: ['view'] },
    { label: 'grid.read-only', op: 'enter-value', args: ['7163', at] },
    { label: 'close', op: 'close', args: [] },
    { label: 'edit mode', op: 'set-mode', args: ['edit'] },
    { label: 'reopen', op: 'open', args: [] },
    { label: 'resubscribe', op: 'subscribe', args: ['change'] },
    { label: 'grid.reopened', op: 'enter-value', args: ['7164', at] },
  ]);
}

export async function exerciseReaders(
  bytes: Uint8Array,
  seed: number,
  start: (id: ReadCase) => void,
  finish: (id: ReadCase, result: ReadObservation) => void,
  trace?: StepObserver,
  scenario: Scenario = readerScenario(seed)
): Promise<void> {
  const h = await ActionHarness.create();
  if (trace) h.observe = trace;
  const editor: EditorReads = h.editor;
  const play = new ScenarioPlayer(scenario, h, bytes);
  let delivered: { revision: number; content: string | undefined }[] = [];
  let reads = 0;
  const subscribe = (label: string) =>
    play.subscribe(label, ({ revision }) =>
      h.step('change', () => {
        reads++;
        delivered.push({ revision, content: editor.snapshot().activeCell?.content });
      })
    );
  const check = (id: ReadCase, action: () => boolean) => {
    delivered = [];
    reads = 0;
    start(id);
    let ok = false;
    const work = measureAction(h, () => {
      ok = action();
    });
    finish(id, { work, ok, notifications: delivered.length, reads });
  };
  const written: Partial<Record<ReadCase, string>> = {};
  const writes = (id: ReadCase, subscribed: boolean) => {
    const revision = editor.snapshot().revision + 1;
    const {
      args: [value],
      result,
    } = play.play(id, 'enter-value');
    written[id] = value;
    if (
      !result.ok ||
      editor.snapshot().revision !== revision ||
      editor.snapshot().activeCell?.content !== value
    )
      return false;
    if (!subscribed) return delivered.length === 0;
    return (
      delivered.length === 1 &&
      delivered[0]?.revision === revision &&
      delivered[0]?.content === value
    );
  };

  try {
    await h.warm();
    await play.open('open');
    // The target of the first write, read from the scenario without a dispatch.
    const [, at] = play.peek('grid.active', 'enter-value');
    const pristine = String(cellNumber(at.row, at.col));
    if (h.contentAt(at) !== pristine) throw new Error('The input has a different starting value.');
    h.paint();
    check('grid.commands', () =>
      play.readSnapshots('grid.commands', (snap) => {
        reads++;
        return (
          !toolbarCommandState(snap, 'history.undo').enabled &&
          !toolbarCommandState(snap, 'history.redo').enabled &&
          toolbarCommandState(snap, 'font.bold').enabled
        );
      })
    );
    subscribe('subscribe');
    check('grid.active', () => writes('grid.active', true));
    check('grid.warm', () =>
      play.readSnapshots('grid.warm', (snap) => {
        reads++;
        return (
          snap.activeCell?.content === written['grid.active'] &&
          toolbarCommandState(snap, 'history.undo').enabled
        );
      })
    );
    play.endSubscription('unsubscribe');
    check('grid.inactive', () => writes('grid.inactive', false));
    if (!play.play('view mode', 'set-mode').result)
      throw new Error('The reader could not enter view mode.');
    h.paint();
    check('grid.read-only', () => {
      const revision = editor.snapshot().revision;
      const { result } = play.play('grid.read-only', 'enter-value');
      const snap = editor.snapshot();
      return (
        !result.ok &&
        result.refusal?.code === 'view-mode' &&
        snap.revision === revision &&
        snap.activeCell?.content === written['grid.inactive'] &&
        !toolbarCommandState(snap, 'font.bold').enabled
      );
    });
    play.play('close', 'close');
    if (!play.play('edit mode', 'set-mode').result)
      throw new Error('The reader could not restore edit mode.');
    await play.open('reopen');
    if (h.contentAt(at) !== pristine || editor.snapshot().revision !== 0 || delivered.length)
      throw new Error('A previous value, listener or revision survived a new open.');
    h.paint();
    subscribe('resubscribe');
    check('grid.reopened', () => writes('grid.reopened', true));
    play.finish();
  } finally {
    try {
      play.release();
    } finally {
      await h.close();
    }
  }
}
