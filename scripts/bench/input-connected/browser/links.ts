import { strict as assert } from 'node:assert';
import { checkWorkerTrace } from '../check';
import type { JoinedTrace } from '../trace';

const steps = {
  warm: 1,
  pending: 2,
  stale: 2,
  calculating: 3,
  key: 4,
  current: 3,
  newer: 7,
  late: 5,
};
export type Step = keyof typeof steps;
export type Observed = Partial<Record<Step, { start: number; end: number }>>;

// Trace and FrameStream use the observer clock. Admission and browser clocks stay separate.
export function links(t: JoinedTrace, observed: Observed) {
  const point = (step: Step) => {
    const p = observed[step];
    assert(p && Number.isFinite(p.end) && p.start >= 0 && p.start <= p.end, 'missing observation');
    return p;
  };
  function op(job: number, kind: 'calculate' | 'write' | 'view', step: Step, id: number) {
    const o = t.operations[job - 1];
    assert(
      o && o.job === job && o.kind === kind && o.action === steps[step] && o.id === id,
      'incorrect job link'
    );
    return o;
  }
  function at(kind: 'receipt' | 'page' | 'held' | 'rejected', id: number) {
    const rows = t.deliveries.filter(
      (d) => d.kind === kind && (d.kind === 'receipt' ? d.request : d.view) === id
    );
    assert.equal(rows.length, 1, 'missing or duplicate handoff');
    const row = rows[0];
    if (row.kind === 'receipt') assert.equal(row.revision, id + 1, 'wrong receipt');
    else {
      const run = id === 2 ? 1 : id === 8 ? 3 : 2;
      assert(
        row.kind !== 'current' && row.run === run && row.sequence === 0,
        'wrong result generation'
      );
      if (row.kind === 'page') assert.equal(row.revision, run, 'wrong page revision');
    }
    return row.at;
  }
  const warm = point('warm'),
    pending = point('pending'),
    stale = point('stale'),
    calculating = point('calculating'),
    key = point('key'),
    current = point('current'),
    newer = point('newer'),
    late = point('late');
  checkWorkerTrace(t, calculating.end);
  const run = op(6, 'calculate', 'calculating', 2);
  const second = t.operations[9];
  assert(
    second.job === 10 &&
      second.action === 6 &&
      second.kind === 'write' &&
      second.id === 2 &&
      second.revision === 2,
    'second edit'
  );
  const times = [
    warm.start,
    op(2, 'calculate', 'warm', 1).sent,
    at('page', 2),
    warm.end,
    pending.start,
    op(4, 'write', 'pending', 1).sent,
    pending.end,
    stale.start,
    at('receipt', 1),
    stale.end,
    calculating.start,
    run.sent,
    run.entered,
    calculating.end,
    key.start,
    key.end,
    current.start,
    run.left,
    at('page', 4),
    current.end,
    op(9, 'view', 'late', 6).sent,
    at('held', 6),
    second.sent,
    at('receipt', 2),
    newer.start,
    op(12, 'calculate', 'newer', 3).sent,
    at('page', 8),
    newer.end,
    late.start,
    at('rejected', 6),
    late.end,
  ];
  for (let i = 1; i < times.length; i++) assert(times[i] >= times[i - 1], 'reversed handoff ' + i);
  return (Object.keys(steps) as Step[]).map((step) => ({
    step,
    action: steps[step],
    start: point(step).start,
    end: point(step).end,
  }));
}
