import { expect, test } from 'bun:test';
import { checkReport } from '../action/reconcile';
import { checkLate, runConnected } from './run';

test('input.connected keeps one result and the same work across empty rows and columns', async () => {
  for (const variant of ['near', 'sparse', 'edge'] as const) {
    const report = await runConnected(variant);
    expect(checkReport(report).ok).toBe(true);
    expect(report.complete).toBe(true);
    // Losing the decoded page of the second calculation breaks the event sequence.
    const missing = report.work.filter((w) => w.counter !== 'decoded-pages' || w.generation !== 2);
    expect(checkReport({ ...report, work: missing }).ok).toBe(false);
    const counts = (name: string) =>
      report.work.filter((w) => w.counter === name).map((w) => w.count);
    expect(counts('evaluations')).toEqual([3, 2, 2]);
    expect(counts('receipts')).toEqual([1, 1]);
    expect(counts('pending-layouts')).toEqual([1, 1]);
    expect(counts('publications')).toEqual([1, 1, 1]);
    expect(counts('result-layouts')).toEqual([1, 1, 1]);
    expect(counts('accepted-layouts')).toEqual([1, 1]);
    expect(counts('requests')).toEqual([1, 1, 1]);
    expect(counts('rejected-pages')).toEqual([1]);
    expect(counts('page-acks')).toEqual([7]);
    expect(counts('pages')).toEqual([8]);
    expect(counts('cells')).toEqual([92]);
    expect(counts('errors')).toEqual([0]);
    expect(counts('held-pages')).toEqual([1]);
    expect(counts('reused')).toEqual([2]);
    expect(counts('cells-looked-up')).toEqual([6]);
    expect(counts('page-bytes')).toEqual([2224]);
    const revisions = (name: string) =>
      report.work.filter((w) => w.counter === name).map((w) => w.generation);
    expect(revisions('evaluations')).toEqual([1, 2, 3]);
    expect(revisions('commands')).toEqual([1, 2]);
    expect(revisions('rejected-pages')).toEqual([2]);
    expect(counts('notifications')).toEqual([0]);
    expect(counts('warm-rebuilds')).toEqual([0]);
    const overlap = report.actions.find((a) => a.nextInput !== null)!;
    const key = report.actions.find((a) => a.kind === 'keyboard.next')!;
    const delayed = report.actions.find((a) => a.kind === 'viewport.return')!;
    expect(delayed.contributors).toEqual([overlap.id]);
    expect(delayed.end!).toBeGreaterThanOrEqual(report.actions.at(-1)!.end!);
    expect(key.start).toBeGreaterThanOrEqual(overlap.nextInput!);
    expect(key.end!).toBeLessThanOrEqual(overlap.end!);
    for (const action of report.actions) {
      expect(action.firstResponse).toBeNull();
      expect(action.outstanding).toBe(0);
    }
    for (const work of report.work.filter((w) => w.action !== 0)) {
      expect(work.durationMs).toBeNumber();
      expect(work.durationMs!).toBeGreaterThanOrEqual(0);
    }
  }
});

for (const fault of ['publication', 'display', 'acknowledgement'] as const)
  test('the late page probe detects a stale ' + fault, async () => {
    const first = {};
    const old = {};
    let late = false;
    await expect(
      checkLate({
        identity: () => (late && fault === 'publication' ? old : first),
        current: () => !late || fault !== 'display',
        acknowledged: () => late && fault === 'acknowledgement',
        async deliver() {
          late = true;
        },
      })
    ).rejects.toThrow('stale ' + fault);
  });
