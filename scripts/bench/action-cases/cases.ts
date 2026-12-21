// The action work cases (change `workbook-action-performance`, tasks 1.2 and 4.1): one fixed
// sequence of editor actions on a generated workbook, with the work of each action and a check
// of its result. Each check runs outside the measured action, so a check does not add work.
//
// The sequence, on the first sheet, with `mid` the middle row:
// 1. `open`: from the bytes to the first painted sheet.
// 2. `commit`: a number into column B, after one unmeasured commit warms the caches.
// 3. `commitText`: a new text into column E, after one unmeasured new text.
// 4. `select`: a selection move to another cell.
// 5. `undo` and `redo` of the text commit.
// 6. `refusal` (with `arrayFormula`): a number into F2, inside the array formula range. The
//    editor refuses it, and the revision stays.
// 7. `master` (with `sharedFormulas`): a number into C1, the master of the shared formula.
// 8. `firstSwitch`, `switchBack` and `revisit` (with `otherSheets`): a switch to the second
//    sheet, back to the first, and to the second again.

// `actionScenario` resolves every input of the sequence, setup included, from the spec. The run
// dispatches only those steps, and the runner digests the same steps.

import { ActionHarness, measureAction, type ActionWork, type StepObserver } from './harness.ts';
import {
  defineScenario,
  ScenarioPlayer,
  type EditorReads,
  type Scenario,
  type ScenarioStep,
} from './scenario.ts';
import { actionWorkbook, cellNumber, type ActionWorkbookSpec } from './workbooks.ts';

export type ActionName =
  | 'open'
  | 'commit'
  | 'commitText'
  | 'select'
  | 'undo'
  | 'redo'
  | 'refusal'
  | 'master'
  | 'firstSwitch'
  | 'switchBack'
  | 'revisit';

export type CaseWork = Partial<Record<ActionName, ActionWork>>;

/** Throws when `got` is not `want`. */
function expectValue(action: string, got: unknown, want: unknown): void {
  if (got !== want)
    throw new Error(`${action}: the result is ${JSON.stringify(got)}, not ${JSON.stringify(want)}`);
}

/**
 * Sees each measured action: `start` just before the action, and `end` with its work after its
 * result check passes. Nothing else runs between the two calls. A failed action or check throws
 * before its `end`.
 */
export type ActionObserver = (name: ActionName, phase: 'start' | 'end', work?: ActionWork) => void;

/** The inputs of the sequence on a workbook of `spec`, in the order of the run. */
export function actionScenario(spec: ActionWorkbookSpec): Scenario {
  if (spec.rows < 8) throw new Error('an action case needs 8 rows or more');
  const mid = Math.floor(spec.rows / 2);
  const steps: ScenarioStep[] = [
    { label: 'open', op: 'open', args: [] },
    { label: 'warm commit', op: 'commit', args: [{ row: mid - 1, col: 1 }, '7000'] },
    { label: 'commit', op: 'commit', args: [{ row: mid, col: 1 }, '7123'] },
    { label: 'warm text', op: 'commit', args: [{ row: mid - 2, col: 4 }, 'warm text'] },
    { label: 'commitText', op: 'commit', args: [{ row: mid + 1, col: 4 }, 'new text'] },
    { label: 'select', op: 'select', args: [{ row: mid + 2, col: 2 }] },
    { label: 'undo', op: 'undo', args: [] },
    { label: 'redo', op: 'redo', args: [] },
  ];
  if (spec.arrayFormula)
    steps.push({ label: 'refusal', op: 'enter-value', args: ['5', { row: 1, col: 5 }] });
  if (spec.sharedFormulas)
    steps.push({ label: 'master', op: 'commit', args: [{ row: 0, col: 2 }, '9'] });
  if (spec.otherSheets)
    steps.push(
      { label: 'firstSwitch', op: 'set-active-sheet', args: [1] },
      { label: 'switchBack', op: 'set-active-sheet', args: [0] },
      { label: 'revisit', op: 'set-active-sheet', args: [1] }
    );
  const params: Record<string, number | boolean> = {};
  for (const [key, value] of Object.entries(spec))
    if (typeof value === 'number' || typeof value === 'boolean') params[key] = value;
  return defineScenario('actions', params, steps);
}

/**
 * Runs the sequence on a workbook of `spec`, checks each result, and gives the work. The
 * warm-up commits, the paints between actions, and the reads that a check needs before its
 * action run outside the measured actions and outside the observer calls.
 */
export async function runActionCase(
  spec: ActionWorkbookSpec,
  observer?: ActionObserver,
  trace?: StepObserver,
  scenario: Scenario = actionScenario(spec)
): Promise<CaseWork> {
  if (spec.rows < 8) throw new Error('an action case needs 8 rows or more');
  const h = await ActionHarness.create();
  if (trace) h.observe = trace;
  const out: CaseWork = {};
  const play = new ScenarioPlayer(scenario, h, actionWorkbook(spec));
  /** Measures one action, checks its result, and records its work. */
  const step = (name: ActionName, action: () => void, check: () => void): void => {
    observer?.(name, 'start');
    const work = measureAction(h, action);
    check();
    out[name] = work;
    observer?.(name, 'end', work);
  };
  /** Commits the text of a `commit` step and gives its cell and text. */
  const commit = (label: string) => play.play(label, 'commit').args;
  try {
    const editor: EditorReads = h.editor;
    await h.warm();
    observer?.('open', 'start');
    const opened = await play.open('open');
    expectValue('open', editor.snapshot().activeSheet, 0);
    out.open = opened;
    observer?.('open', 'end', opened);

    const [warmAt, warmValue] = commit('warm commit');
    h.paint();
    expectValue('warm commit', h.contentAt(warmAt), warmValue);
    h.paint();
    let written: ReturnType<typeof commit> | undefined;
    step(
      'commit',
      () => (written = commit('commit')),
      () => expectValue('commit', h.contentAt(written![0]), written![1])
    );
    h.paint();

    const [warmTextAt, warmText] = commit('warm text');
    h.paint();
    expectValue('warm text', h.contentAt(warmTextAt), warmText);
    // The text cell holds a generated shared string before the commit.
    const [textAt] = play.peek('commitText', 'commit');
    const before = h.contentAt(textAt);
    expectValue('text before', before, `s${textAt.row % 100}`);
    h.paint();
    let text: ReturnType<typeof commit> | undefined;
    step(
      'commitText',
      () => (text = commit('commitText')),
      () => expectValue('commitText', h.contentAt(textAt), text![1])
    );
    h.paint();
    const newText = text![1];

    let selected: string | undefined;
    step(
      'select',
      () => {
        const { args, result } = play.play('select', 'select');
        if (!result) throw new Error('select: refused');
        selected = `${String.fromCharCode(65 + args[0].col)}${args[0].row + 1}`;
      },
      () => expectValue('select', editor.snapshot().activeCell?.ref, selected)
    );

    step(
      'undo',
      () => {
        const r = play.play('undo', 'undo').result;
        if (!r.ok) throw new Error(`undo: refused with ${r.refusal?.code}`);
      },
      () => expectValue('undo', h.contentAt(textAt), before)
    );
    h.paint();
    step(
      'redo',
      () => {
        const r = play.play('redo', 'redo').result;
        if (!r.ok) throw new Error(`redo: refused with ${r.refusal?.code}`);
      },
      () => expectValue('redo', h.contentAt(textAt), newText)
    );
    h.paint();

    if (spec.arrayFormula) {
      const revision = editor.snapshot().revision;
      let code: string | undefined;
      let at = { row: 0, col: 0 };
      step(
        'refusal',
        () => {
          const { args, result } = play.play('refusal', 'enter-value');
          at = args[1];
          code = result.ok ? undefined : result.refusal?.code;
        },
        () => {
          expectValue('refusal', code, 'shared-formula');
          expectValue('refusal revision', editor.snapshot().revision, revision);
          const stored = String(cellNumber(at.row, 0) * 2);
          expectValue('refusal content', h.contentAt(at), stored);
        }
      );
      h.paint();
    }

    if (spec.sharedFormulas) {
      let master: ReturnType<typeof commit> | undefined;
      step(
        'master',
        () => (master = commit('master')),
        () => expectValue('master', h.contentAt(master![0]), master![1])
      );
      h.paint();
    }

    if (spec.otherSheets) {
      const show = (name: ActionName) => {
        let sheet = -1;
        step(
          name,
          () => {
            const { args, result } = play.play(name, 'set-active-sheet');
            sheet = args[0];
            if (!result) throw new Error(`${name}: sheet ${sheet} did not show`);
          },
          () => expectValue(name, editor.snapshot().activeSheet, sheet)
        );
      };
      show('firstSwitch');
      show('switchBack');
      show('revisit');
    }
    play.finish();
    return out;
  } finally {
    await h.close();
  }
}
