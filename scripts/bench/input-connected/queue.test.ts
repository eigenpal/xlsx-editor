import { expect, test } from 'bun:test';
import { calculationWriterHost } from '../../../packages/server/src/supervisor/__tests__/calculation-writer-host';
import {
  AREA_ALL,
  WRITER_KEY,
} from '../../../packages/server/src/supervisor/__tests__/writer-host';
import { recordingSink } from '../../../packages/server/src/supervisor/__tests__/fakes';
import { supervisorClean } from '../../server-calculation/evidence';
import { admission } from './join';
import { quantity, session } from './session';

test('admission charges only the second view for time spent behind the first', async () => {
  const hold = Promise.withResolvers<void>();
  let calls = 0;
  const h = calculationWriterHost({
    extra: (w) => ({
      async view(ctx) {
        if (++calls === 1) await hold.promise;
        return w.view(ctx);
      },
    }),
  });
  try {
    expect((await h.open(quantity('near'))).ok).toBe(true);
    const view = () =>
      h.supervisor.submit({
        kind: 'view',
        ...WRITER_KEY,
        request: h.nextRequest(),
        revision: 1,
        query: { revision: 1, generation: 0, sheet: 0, area: AREA_ALL, maxCells: 64, after: null },
        sink: { ...recordingSink().sink, view: () => {} },
      });
    expect(view().ok).toBe(true);
    await h.exec.flush();
    expect(calls).toBe(1);
    expect(view().ok).toBe(true);
    await h.advance(17);
    expect(calls).toBe(1);
    hold.resolve();
    await h.exec.flush();
    expect(calls).toBe(2);
    const jobs = h.supervisor.records();
    const [running, waiting] = jobs.map(admission);
    expect(jobs).toHaveLength(2);
    expect(running).toMatchObject({ job: 1, waitMs: 0, runMs: 17 });
    expect(waiting).toMatchObject({
      job: 2,
      waitMs: 17,
      runMs: 0,
      queueIn: running!.queueIn,
      queueOut: running!.done,
    });
    expect(h.events.filter((e) => e.kind === 'operation-began').map((e) => e.waitMs)).toEqual([
      0, 0, 0,
    ]);
    expect(() => admission({ ...jobs[1]!, queueWaitMs: 0 })).toThrow('job time');
  } finally {
    hold.resolve();
    try {
      await h.settle(h.supervisor.closeSession(WRITER_KEY.session));
    } finally {
      expect(supervisorClean({ ...(await h.settle(h.supervisor.close())) })).toBe(true);
    }
  }
});
test('a retained slot prevents completion even after both close requests settle', async () => {
  const s = await session('near', undefined, undefined, 'unverified-cleanup');
  const a = s.close();
  expect(a).toBe(s.close());
  await expect(a).rejects.toThrow('session cleanup');
  expect(s.host.events.filter((e) => e.kind === 'worker-retired')).toHaveLength(1);
});
