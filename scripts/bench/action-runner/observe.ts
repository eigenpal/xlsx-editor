import type { CaseState } from '../action/schema.ts';
import type { ActionCollector } from '../action/collector.ts';
import { counterId } from '../action/reads.ts';
import type { Phase, ActionReport } from '../action/schema.ts';
import type { ActionWork, Step, StepObserver } from '../action-cases/harness.ts';
import { counters, type Case, type Metric } from './catalog.ts';

const PHASE: Record<Step, Phase> = {
  load: 'open',
  select: 'input',
  keydown: 'input',
  input: 'draft',
  enter: 'transact',
  command: 'dispatch',
  change: 'notify',
  flush: 'layout',
};

// The entire action owns the fixed counter deltas. Only the subscription counts
// belong to the change handler. A detached listener cannot pay for an edit.
export function chargedTo(row: Case, key: Metric['key']) {
  if (key === 'notifications') return 'editor.change';
  if (key === 'reads') return row.caller === 'editor.enter-value' ? 'editor.change' : row.caller;
  return row.caller + '.total';
}

export function stateOf(row: Case): CaseState {
  return row.outcome === 'locked'
    ? 'protected'
    : row.id === 'grid.read-only'
      ? 'read-only'
      : 'editable';
}
export const isRefused = (row: Case) => stateOf(row) !== 'editable' || row.id === 'grid.refusal';

export function observe(
  collector: ActionCollector,
  row: Case,
  events: boolean,
  callers: Set<string>
) {
  const action = collector.startAction(row.id);
  const spans = new Map<string, number>();
  const totals = counters(row).map((metric) => {
    const { owner, phase, key } = metric;
    const caller = chargedTo(row, key);
    const group = caller + '.' + owner + '.' + phase;
    let span = spans.get(group);
    if (span === undefined) {
      span = collector.openSpan(action, { owner, caller, phase, mode: 'committed' });
      spans.set(group, span);
      callers.add(caller);
    }
    return { metric, span };
  });
  const stack: number[] = [];
  let previous: number | undefined;
  const step: StepObserver = (name) => {
    if (!events) return;
    const caller = 'dispatch.' + name;
    callers.add(caller);
    const phase = PHASE[name];
    const cause = stack.at(-1) ?? previous;
    const span = collector.openSpan(action, {
      owner: 'editor',
      phase,
      caller,
      mode: phase === 'draft' ? 'draft' : 'committed',
      causes: cause === undefined ? [] : [cause],
    });
    stack.push(span);
    const start = performance.now();
    return (ok) => {
      const durationMs = performance.now() - start;
      if (stack.pop() !== span) collector.gap('unpaired-event');
      collector.work(span, 'dispatches', 'call', 1, { durationMs });
      collector.closeSpan(span, ok ? 'completed' : 'failed');
      previous = span;
    };
  };
  return {
    id: row.id,
    step,
    finish(ok: boolean, work?: ActionWork, host?: { reads: number; notifications: number }) {
      if (work)
        for (const {
          metric: { key, read, unit },
          span,
        } of totals) {
          const value = key === 'reads' || key === 'notifications' ? host?.[key] : work[key];
          if (value === undefined || !Number.isSafeInteger(value) || value < 0) {
            collector.gap('unmeasured-read');
            continue;
          }
          collector.work(span, counterId(key), unit, value, { read });
        }
      for (const span of spans.values()) collector.closeSpan(span, ok ? 'completed' : 'failed');
      const refused = isRefused(row);
      collector.endAction(action, !ok ? 'failed' : refused ? 'refused' : 'completed');
    },
  };
}

function expectedDispatches(row: Case): Step[] {
  if (row.caller === 'editor.load') return ['load', 'flush'];
  if (row.caller === 'keyboard.enter')
    return ['select', 'keydown', 'input', 'enter', 'command', 'flush'];
  if (row.listener?.notifications) return ['change', 'command', 'flush'];
  return ['command', 'flush'];
}

/** Match a measurement to the trusted route and the exact definitions it exercises.
 * Reading the caller name from the report alone would allow an unrelated handler
 * to claim the check. Check the sequence and each sample, including measured zeros. */
export function identityGaps(report: ActionReport, rows: readonly Case[]): string[] {
  const errors = new Set<string>();
  const registry = new Map(rows.map((row) => [row.id, row]));
  const traced = report.run.instrumentation === 'events';
  if (
    !report.run.fixture.digest ||
    report.run.profile !== 'happy-dom' ||
    report.run.viewport?.width !== 1400 ||
    report.run.viewport.height !== 800 ||
    report.run.capabilities.length ||
    (!traced && report.run.instrumentation !== 'counters')
  )
    errors.add('unexpected input profile');
  const actions = new Map<number, (typeof report.work)[number][]>();
  const completed = new Set<number>();
  for (const event of report.lifecycle) {
    if (event.span === null) continue;
    if (event.state === 'completed') completed.add(event.span);
    else if (event.state !== 'started') errors.add('unexpected span outcome');
  }
  for (const w of report.work) {
    const list = actions.get(w.action);
    if (list) list.push(w);
    else actions.set(w.action, [w]);
  }
  if (
    report.cases.length !== rows.length ||
    report.actions.length !== rows.length * report.run.samples
  )
    errors.add('unexpected sample count');
  for (const record of report.cases) {
    const row = registry.get(record.case);
    if (
      !row ||
      record.route !== row.caller ||
      record.expected !== row.outcome ||
      record.checks.length !== 1 ||
      record.checks[0] !== row.id + '.result' ||
      record.state !== stateOf(row) ||
      record.variant !== report.run.fixture.id ||
      record.adapter !== 'core'
    ) {
      errors.add('unexpected case identity');
      continue;
    }
    const contract = new Map(counters(row).map((m) => [counterId(m.key), m]));
    const samples = report.actions.filter((a) => a.kind === row.id);
    const expectedState = isRefused(row) ? 'refused' : 'completed';
    const callers = new Set<string>();
    const fail = (reason: string) => errors.add(row.id + ' ' + reason);
    if (samples.length !== report.run.samples) fail('sample count');
    for (const action of samples) {
      const expected = traced ? expectedDispatches(row) : [];
      if (
        action.parent !== null ||
        action.contributors.length ||
        action.state !== expectedState ||
        action.outstanding
      )
        fail('action outcome');
      const seen = new Set<string>();
      const observed = actions.get(action.id) ?? [];
      // Each local sample starts with a fresh input. Its nested input steps
      // and the following paint share the command (or load) as their cause.
      const dispatch = row.caller === 'editor.load' ? 'dispatch.load' : 'dispatch.command';
      const parent = observed.find((w) => w.caller === dispatch)?.span;
      for (const work of observed) {
        callers.add(work.caller);
        if (!completed.has(work.span)) fail('unfinished work');
        if (work.generation !== 0) fail('unexpected input generation');
        const child = work.counter === 'dispatches' && work.caller !== dispatch;
        if (
          child ? work.causes.length !== 1 || work.causes[0] !== parent : work.causes.length !== 0
        )
          fail('unexpected dispatch cause');
        if (work.counter === 'dispatches') {
          const name = expected.shift();
          if (
            !name ||
            work.caller !== 'dispatch.' + name ||
            work.owner !== 'editor' ||
            work.phase !== PHASE[name] ||
            work.mode !== (name === 'input' ? 'draft' : 'committed') ||
            work.unit !== 'call' ||
            work.read !== null ||
            work.count !== 1 ||
            work.durationMs === null
          )
            fail('dispatch mismatch');
          continue;
        }
        const metric = contract.get(work.counter);
        if (
          !metric ||
          work.caller !== chargedTo(row, metric.key) ||
          work.owner !== metric.owner ||
          work.phase !== metric.phase ||
          work.read !== metric.read ||
          work.unit !== metric.unit ||
          work.mode !== 'committed' ||
          seen.has(work.counter)
        )
          fail('counter identity');
        seen.add(work.counter);
      }
      if (expected.length || seen.size !== contract.size) fail('missing observations');
    }
    if (callers.size !== record.callers.length || record.callers.some((c) => !callers.has(c)))
      fail('caller list');
  }
  return [...errors];
}
