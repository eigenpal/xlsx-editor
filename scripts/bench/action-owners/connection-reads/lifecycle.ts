// The same editor can reconnect with identical generation, revision, view and run numbers.
// Exercise the old callback, timer, receipt and page after the new publication.
import { sheetIndex, xmlPartOf } from '../../../../packages/core/src/store/index.ts';
import { GEN } from '../../../../packages/core/src/editor/connection/__tests__/harness.ts';
import { sheetIndexTestRecorder } from '../../../../packages/core/src/store/workbook/sheet-index.ts';
import { connectedResultsOf } from '../../../../packages/core/src/editor/connected-editor.ts';
import { countLookups, type Probe } from './case.ts';
import { B1, CURRENT, RANGE, book, loaded } from './fixture.ts';
import { start, publish, snapshot, stressRetired, queue, type Session } from './subscription.ts';
import type { State } from './sites.ts';

type Subject = Awaited<ReturnType<typeof loaded>>;
type Retired = { session: Session; timer: () => void };
type Fault = 'retain' | 'wake' | null;
const scripts = ['disconnect', 'replace'] as const;
type Script = (typeof scripts)[number];
const FIRST = '12.25';

function observe(
  h: Subject,
  session: Session,
  retired: Retired | null,
  refreshes: () => number,
  fault: Fault,
  original: object,
  parts: ReadonlySet<Subject['part']>
) {
  const { editor } = h;
  const target = retired?.session ?? session;
  const { slot } = target;
  const leaked = retired ? slot.callback : () => slot.callback();
  if (fault === 'retain') slot.owner.add(leaked);

  const recorder = sheetIndexTestRecorder();
  const prior = editor.snapshot();
  const previous = connectedResultsOf(editor)?.identity;
  const counters = target.counters();
  const start = refreshes();
  const keys: number[] = [];
  const restores = [...parts].map((p) => countLookups(sheetIndex(p).cells, keys));
  recorder.reset();
  try {
    const forced = retired ? stressRetired(target, retired.timer) : null;
    if (!retired) target.scheduler.advance(1);
    // A callback that still reads the retired workbook. Its return value is irrelevant.
    if (fault === 'wake') sheetIndex(h.part).cells.get(0);
    const now = target.counters();
    const identity = connectedResultsOf(editor)?.identity;
    const quiet = {
      reads: keys.length,
      refreshes: refreshes() - start,
      builds: recorder.builds,
      cells: recorder.cells,
      unchanged: prior === editor.snapshot(),
      stable: identity === previous,
      callbacks: now.callbacks - counters.callbacks,
      notices: now.notices - counters.notices,
      sends: now.sends - counters.sends,
      timers: now.timers - counters.timers,
      retained: slot.owner.size,
      forced,
    };
    return {
      snapshot: snapshot(editor, session),
      quiet,
      refreshes: refreshes(),
      original: identity === original,
      retired: retired?.session.connection.state().ended ?? null,
    };
  } finally {
    for (const restore of restores) restore();
    recorder.reset();
    if (fault === 'retain') slot.owner.delete(leaked);
  }
}

function goal(state: State, script: Script, fault: Fault) {
  const replaced = script === 'replace';
  const active = state === 'active';
  const reopened = state === 'reopened';
  const alive = active || reopened;
  const pending = active && replaced;
  const retired = replaced ? 'document-replaced' : 'disconnected';
  const ended = alive ? null : retired;
  const count = alive ? 5 + Number(pending) : 7;
  // One notification per controller call. The open runs before the public listener.
  // Submission refreshes the editor once more after the controller accepts the input.
  const snapshot = {
    callbacks: count + Number(!alive),
    notices: count - 1,
    ends: Number(!alive),
    sends: count,
    timers: Number(pending),
    listeners: Number(alive) + Number(fault === 'retain' && !reopened),
    registered: alive || fault === 'retain',
    phase: alive ? 'online' : 'disposed',
    ended,
    pending: Number(pending),
    kept: alive ? [] : [1],
    revision: 1,
    released: alive ? [1] : [1, 2],
    ack: [2],
    view: alive ? 2 : null,
    status: state === 'disposed' ? 'empty' : 'ready',
    edit: 0,
    stale: pending,
    current: alive ? !pending : null,
    text: active ? FIRST : reopened ? (replaced ? '27.25' : '31.5') : null,
  };
  const quiet = {
    reads: Number(fault === 'wake'),
    refreshes: 0,
    builds: 0,
    cells: 0,
    unchanged: true,
    stable: true,
    callbacks: Number(!active),
    notices: 0,
    sends: 0,
    timers: 0,
    retained: Number(active) + Number(fault === 'retain'),
    forced: active ? null : { afterEnd: 0, stable: true },
  };
  const close = 7 + Number(!replaced);
  const refreshes = active
    ? 5 + 2 * Number(pending)
    : reopened
      ? close + 5
      : state === 'disposed'
        ? close * 2
        : close;
  return { snapshot, quiet, refreshes, original: active, retired: active ? null : retired };
}

async function scenario(script: Script, books: Uint8Array[], fault: Fault) {
  const replace = script === 'replace';
  const h = await loaded(books[0]!);
  const { edits, editor } = h;
  const refresh = edits.refresh;
  let refreshes = 0;
  edits.refresh = () => {
    refreshes++;
    refresh.call(edits);
  };
  try {
    const first = start(editor);
    publish(first, FIRST);
    const original = connectedResultsOf(editor)?.identity;
    if (!original) throw new Error('publication');
    const parts = new Set([h.part]);
    const capture = (session: Session, retired: Retired | null) =>
      observe(h, session, retired, () => refreshes, fault, original, parts);
    const pending = replace ? queue(editor, first) : null;
    const active = capture(first, null);
    const old = { session: first, timer: pending ?? queue(editor, first) };
    if (replace) await editor.load(books[1]!);
    else first.connection.disconnect();
    const current = edits.target;
    const part = current && xmlPartOf(current.pkg, current.entry.partName);
    if (!part || replace === (part === h.part)) throw new Error('replacement');
    parts.add(part);
    const inactive = capture(first, old);
    const second = start(editor);
    publish(second, replace ? '27.25' : '31.5');
    const reopened = capture(second, old);
    const last = { session: second, timer: queue(editor, second) };
    if (!replace) second.connection.disconnect();
    editor.destroy();
    const disposed = capture(second, last);
    return { active, inactive, reopened, disposed };
  } finally {
    edits.refresh = refresh;
    editor.destroy();
  }
}

export async function lifecycleCases(): Promise<Probe[]> {
  const cases: Probe[] = [];
  for (const script of scripts) {
    const books = script === 'replace' ? [book(), book('other')] : [book()];
    const states = ['active', 'inactive', 'reopened', 'disposed'] as const;
    const targets = states.map((state) => goal(state, script, null));
    const actual = await scenario(script, books, null);
    const retain = await scenario(script, books, 'retain');
    const wake = await scenario(script, books, 'wake');
    for (const [i, state] of states.entries()) {
      cases.push({
        site: 'listen',
        state,
        variant: script,
        books,
        args: {
          script,
          state,
          range: RANGE,
          current: CURRENT,
          edit: { point: B1, value: '6' },
          first: FIRST,
          second: script === 'replace' ? '27.25' : '31.5',
          generation: GEN,
          viewId: 2,
          runId: 1,
          revision: 1,
          held: { text: '88', sequence: 0 },
          advance: 30000,
        },
        expected: targets[i]!,
        actual: actual[state],
        controls: [
          { name: 'retain', expected: goal(state, script, 'retain'), actual: retain[state] },
          { name: 'wake', expected: goal(state, script, 'wake'), actual: wake[state] },
        ],
      });
    }
  }
  return cases;
}
