// The core checks of `dismissRowNotice` (`cases.ts`, `API_ROUTE`): a real editor in a DOM window
// of its own (`scripts/bench/action-cases/harness.ts`), with every work counter of the action
// cases. They run on every call. Each expected result follows from the documented contract:
// - One call with a notice gives one notification. A call with none gives no notification.
// - A close is no edit. It keeps the revision, the selection and the saved bytes. It reads no
//   sheet index and builds none: each counter but those of the painted window is 0.
// - The window paints the same cells when the worksheet has 500 more rows outside it.
// - Undo and redo do not bring closed steps back. A closed row keeps its notice closed for its next
//   amounts. A cleared row that gets an amount again is new, so its notice shows.

import {
  ActionHarness,
  measureAction,
  nonZero,
  type ActionWork,
} from '../../action-cases/harness.ts';
import { API_ROUTE, OWNER, noticeWorkbook, type NoticeName } from './cases.ts';

/** `none`: the call does nothing. `other`: it closes the other notice. `undo`: it undoes instead. */
export type CoreFault = 'none' | 'other' | 'undo';

type Notice = 'insertSteps' | 'rowsBelowFilter';
const API: Readonly<Record<NoticeName, Notice>> = {
  steps: 'insertSteps',
  below: 'rowsBelowFilter',
};

interface Closed {
  readonly left: string;
  readonly notifications: number;
  /** Every counter that is not 0, without those of the painted window. */
  readonly work: Partial<ActionWork>;
  readonly revision: number;
  readonly selection: string | null;
  readonly bytesSame: boolean;
}

const C6 = { row: 5, col: 2 };
const D6 = { row: 5, col: 3 };
const B3 = { row: 2, col: 1 };

class Rig {
  constructor(
    readonly h: ActionHarness,
    readonly fault: CoreFault | null
  ) {}

  static async run<T>(farRows: number, fault: CoreFault | null, body: (r: Rig) => T): Promise<T> {
    const h = await ActionHarness.create();
    try {
      await h.warm();
      await h.open(noticeWorkbook(farRows));
      return body(new Rig(h, fault));
    } finally {
      await h.close();
    }
  }

  /** The notices of the snapshot. */
  left(): string {
    const s = this.h.editor.snapshot();
    return [s.insertSteps && 'steps', s.rowsBelowFilter && 'below'].filter(Boolean).join();
  }

  /** The refused insert above row 4, and the amount below the filter. Then B3 is selected. */
  makeBoth(): void {
    const { editor } = this.h;
    editor.select({ row: 3, col: 0 });
    if (editor.insertRows().ok) throw new Error('no refusal');
    this.h.commit(C6, '500');
    editor.select(B3);
    this.h.paint();
    if (this.left() !== 'steps,below') throw new Error('no notices');
  }

  private act(name: NoticeName): void {
    const { editor } = this.h;
    if (this.fault === 'none') return;
    if (this.fault === 'undo') return void editor.undo();
    const other = name === 'steps' ? 'below' : 'steps';
    editor.dismissRowNotice(API[this.fault === 'other' ? other : name]);
  }

  /** Closes a notice, and gives the result and the cells that the paint after it looked at. */
  close(name: NoticeName): Closed & { readonly painted: number } {
    const { h } = this;
    const { editor } = h;
    const before = editor.save()!;
    const { revision } = editor.snapshot();
    let notifications = 0;
    const off = editor.subscribe(() => (notifications += 1));
    const work = measureAction(h, () => this.act(name));
    off();
    const s = editor.snapshot();
    return {
      left: this.left(),
      notifications,
      work: Object.fromEntries(
        Object.entries(nonZero(work)).filter(([counter]) => !counter.startsWith('layout'))
      ),
      revision: s.revision - revision,
      selection: s.selectionRef,
      bytesSame: Buffer.from(before).equals(editor.save()!),
      painted: work.layoutLooked,
    };
  }
}

const strip = ({ painted: _, ...rest }: ReturnType<Rig['close']>): Closed => rest;

/** The result of a call that changes no workbook data, in the field order of `Closed`. */
const closed = (left: string, notifications: 0 | 1, selection = 'B3'): Closed => ({
  left,
  notifications,
  work: {},
  revision: 0,
  selection,
  bytesSame: true,
});
const FAR_ROWS = 500;

export interface CoreCheck {
  readonly check: string;
  readonly subject: string;
  readonly state: 'editable';
  /** The input beside the workbook, for the digest. */
  readonly input: readonly unknown[];
  readonly expected: unknown;
  readonly faults: readonly CoreFault[];
  readonly body: (fault: CoreFault | null) => Promise<unknown>;
}

const check = (
  name: string,
  rest: Pick<CoreCheck, 'input' | 'expected' | 'faults' | 'body'>
): CoreCheck => ({
  check: `${OWNER}.api.${name}`,
  subject: API_ROUTE,
  state: 'editable',
  ...rest,
});

export const CORE_CHECKS: readonly CoreCheck[] = [
  check('steps', {
    input: ['both', 'close-steps', 'close-steps', 'undo', 'redo'],
    expected: {
      first: closed('below', 1),
      again: closed('below', 0),
      undone: { ok: true, steps: false },
      redone: { ok: true, steps: false },
    },
    faults: ['none', 'other', 'undo'],
    body: (fault) =>
      Rig.run(0, fault, (r) => {
        r.makeBoth();
        const [first, again] = [strip(r.close('steps')), strip(r.close('steps'))];
        const { editor } = r.h;
        const after = (step: { readonly ok: boolean }) => ({
          ok: step.ok,
          steps: editor.snapshot().insertSteps !== null,
        });
        return { first, again, undone: after(editor.undo()), redone: after(editor.redo()) };
      }),
  }),
  check('below', {
    input: ['both', 'close-below', 'close-below', 'D6=650', 'clear-C6:D6', 'C6=700'],
    expected: {
      first: closed('steps', 1),
      again: closed('steps', 0),
      sameRow: 'steps',
      newRecord: 'steps,below',
    },
    faults: ['none', 'other', 'undo'],
    body: (fault) =>
      Rig.run(0, fault, (r) => {
        r.makeBoth();
        const [first, again] = [strip(r.close('below')), strip(r.close('below'))];
        r.h.commit(D6, '650');
        const sameRow = r.left();
        for (const at of [C6, D6]) {
          r.h.editor.select(at);
          if (!r.h.editor.clearValues().ok) throw new Error('no clear');
        }
        r.h.commit(C6, '700');
        return { first, again, sameRow, newRecord: r.left() };
      }),
  }),
  check('no-notice', {
    input: ['close-steps', 'close-below', 'C6=500'],
    expected: {
      steps: closed('', 0, 'A1'),
      below: closed('', 0, 'A1'),
      later: 'below',
    },
    // The other two faults also do nothing when no notice shows.
    faults: ['undo'],
    body: (fault) =>
      Rig.run(0, fault, (r) => {
        r.h.editor.select({ row: 0, col: 0 });
        const [steps, below] = [strip(r.close('steps')), strip(r.close('below'))];
        r.h.commit(C6, '500');
        return { steps, below, later: r.left() };
      }),
  }),
  check('window-only', {
    input: ['both', 'close-below', FAR_ROWS],
    expected: {
      small: closed('steps', 1),
      large: closed('steps', 1),
      paints: true,
      samePaint: true,
    },
    faults: ['none', 'other', 'undo'],
    body: async (fault) => {
      const once = (farRows: number) =>
        Rig.run(farRows, fault, (r) => {
          r.makeBoth();
          return r.close('below');
        });
      const [small, large] = [await once(0), await once(FAR_ROWS)];
      return {
        small: strip(small),
        large: strip(large),
        // A count of 0 would show a lost counter.
        paints: small.painted > 0,
        samePaint: small.painted === large.painted,
      };
    },
  }),
];

export interface CoreRow {
  readonly check: CoreCheck;
  readonly actual: unknown;
  readonly faults: Readonly<Record<string, unknown>>;
}

/** Runs one check. A check that throws observes nothing. */
async function observe(k: CoreCheck, fault: CoreFault | null): Promise<unknown> {
  try {
    return await k.body(fault);
  } catch {
    return undefined;
  }
}

/** Runs every core check, and again with each of its faults. */
export async function runCoreChecks(): Promise<CoreRow[]> {
  const out: CoreRow[] = [];
  for (const k of CORE_CHECKS) {
    const faults: Record<string, unknown> = {};
    for (const fault of k.faults) faults[fault] = await observe(k, fault);
    out.push({ check: k, actual: await observe(k, null), faults });
  }
  return out;
}
