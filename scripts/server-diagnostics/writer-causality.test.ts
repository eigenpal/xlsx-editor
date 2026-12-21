// Each call below passes the real command and the public result to independent observers.
// Losing confirmation must not make an older receipt depend on the order of later commands.
import { test, expect } from 'bun:test';
import {
  writerBook,
  editCommand,
  undoCommand,
  cellsOf,
} from '../../packages/server/src/supervisor/__tests__/writer-host.ts';
import { observedWriter } from './observed-writer.ts';
import { testRecorder } from './test-support.ts';
import { collect } from './recorder.ts';
import { reconcile } from './reconcile.ts';
import { supervisorSink, residencySink } from './sinks.ts';
import { ownerEvidence } from './owner.ts';
import { writerHarness } from './writer-trace.ts';

async function setup() {
  const { recorder, namespace } = testRecorder();
  const h = observedWriter({
    onTrace: supervisorSink(recorder).sink,
    onRes: residencySink(recorder).sink,
  });
  const witness = testRecorder().recorder;
  const bridge = writerHarness(witness, h.observations, supervisorSink(witness).sink);
  const opened = await h.open(writerBook());
  if (!opened.ok) throw Error('open');
  const generation = opened.value.writerGeneration!;
  const write = async (input: Uint8Array) => {
    const answer = await h.write(input, generation);
    bridge.write(answer);
    return answer;
  };
  const command = (requestId: number, baseRevision: number, value: number) =>
    editCommand({ requestId, baseRevision, generation, cells: [['B2', value]] });
  const edit = (requestId: number, baseRevision: number, value: number) =>
    write(command(requestId, baseRevision, value));
  const undo = (requestId: number, baseRevision: number) =>
    write(undoCommand({ requestId, baseRevision, generation }));
  const stop = async () => {
    await h.settle(h.supervisor.close());
    await h.advance(100);
    bridge.flush();
    const owner = ownerEvidence(h.supervisor.counters(), h.supervisor.records(), namespace);
    const tape = collect(recorder);
    return { direct: reconcile(tape, { owner }), control: reconcile(collect(witness)), tape };
  };
  const drop = () => {
    const sync = h.store.sync.bind(h.store);
    h.store.sync = async () => {
      await sync();
      h.store.sync = sync;
      h.exec.workers.at(-1)!.crash();
    };
  };
  return { command, edit, undo, generation, h, stop, bridge, drop };
}
for (const abort of [true, false]) {
  test('a cancelled write before execution has no elapsed operation, abort=' + abort, async () => {
    const { h, generation, command, stop } = await setup();
    const c = new AbortController();
    const result = await h.write(command(1, 1, 7), generation, {
      signal: c.signal,
      checkExecution() {
        if (abort) c.abort();
        return false;
      },
    });
    expect(result).toMatchObject({ ok: false, reason: 'aborted' });
    const { direct, tape } = await stop();
    expect(direct.findings).toEqual([]);
    const skipped = tape.events.filter((e) => e.kind === 'operation-skipped');
    expect(skipped).toHaveLength(1);
    expect(skipped[0]).toMatchObject({ code: 'write', operation: null, value: null });
    expect(skipped[0]?.job).toBeGreaterThan(0);
    expect(direct.totals.writerWork).toMatchObject({ attempts: 1, stopped: 1, mutations: 0 });
  });
}
const committed = { ok: true, answer: { kind: 'committed' } },
  dup = { ok: true, answer: { kind: 'duplicate' } };
const uncertain = { ok: false, reason: 'uncertain' };

for (const same of [true, false])
  for (const path of [
    'simple',
    'new then retry',
    'prior duplicate then retry',
    'undo then retry',
    'prior refused then retry',
    'force flush then retry',
  ]) {
    test(path + ' same=' + same, async () => {
      const { edit, undo, h, stop, drop, bridge } = await setup();
      expect(await edit(1, 1, 7)).toMatchObject(committed);
      drop();
      const after = same ? 7 : 11;
      expect(await edit(2, 2, after)).toMatchObject(uncertain);
      expect(await h.open()).toMatchObject({ ok: true, value: { mode: 'recover' } });
      const rv = same ? 2 : 3;
      if (path === 'new then retry') expect(await edit(3, rv, 18)).toMatchObject(committed);
      if (path === 'prior duplicate then retry') expect(await edit(1, 1, 7)).toMatchObject(dup);
      if (path === 'prior refused then retry')
        expect(await edit(1, 1, 27)).toMatchObject({ ok: true, answer: { kind: 'refused' } });
      if (path === 'undo then retry') expect(await undo(3, rv)).toMatchObject(committed);
      if (path === 'force flush then retry') bridge.flush();
      expect(await edit(2, 2, after)).toMatchObject(dup);
      const updated = path === 'new then retry' || path === 'undo then retry';
      const cells = cellsOf((await h.view(rv + Number(updated))).page);
      expect(cells.B2).toBe(
        path === 'new then retry' ? 18 : path === 'undo then retry' ? (same ? 2 : 7) : after
      );
      const { direct, control } = await stop();

      expect(direct.complete).toBe(true);
      expect(control.complete).toBe(true);
    });
  }
