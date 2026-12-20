import { describe, expect, test } from 'bun:test';

import {
  declassify,
  disclosureCount,
  exportRun,
  exportSchema,
  exportSpecs,
  type Schema,
} from './declassify.ts';
import { manualClocks, driveScenario } from './oracle.ts';
import { createRunNamespace } from './namespace.ts';
import {
  isolationSpec,
  projectIsolation,
  projectSupervisor,
  supervisorSpecs,
} from './projection.ts';
import { supervisorSink } from './sinks.ts';
import { supervisorCounters } from './test-owners.ts';
import { collect, createRecorder, type EventInput } from './recorder.ts';
import { reconcile } from './reconcile.ts';
import { SECRET, standardScenario } from './test-support.ts';

const SPECS = exportSpecs(2);

const SECRETS = {
  strings: [SECRET.text, SECRET.path, 'zq-secret-error', 'zq-secret-code', 'zq-secret-field'],
  numbers: [
    SECRET.tenant,
    SECRET.workbook,
    ...SECRET.jobs,
    ...SECRET.attempts,
    ...SECRET.workers,
    SECRET.handoffBase,
  ],
};

/**
 * A run with secrets everywhere: raw identities in every record, malformed requests that carry
 * secret text, a clock that throws a secret error, and counter snapshots with secret fields.
 * Returns every output that a harness could print.
 */
async function runWithSecrets(): Promise<{ outputs: string[]; exported: string }> {
  const base = manualClocks();
  let throwing = false;
  const clocks = {
    ...base.clocks,
    worker: () => {
      if (throwing) throw new Error('zq-secret-error');
      return base.clocks.worker();
    },
  };
  const namespace = createRunNamespace();
  const recorder = createRecorder({ clocks, namespace });
  driveScenario(standardScenario(), recorder, { clocks, advance: base.advance });
  const outputs: string[] = [];
  const malformed: unknown[] = [
    { author: 'admission', kind: 'refuse', code: 'zq-secret-code', job: SECRET.jobs[0] },
    { author: 'admission', kind: 'admit', job: SECRET.text, attempt: SECRET.attempts[0] },
    { author: 'admission', kind: 'admit', job: -SECRET.tenant, attempt: 1 },
    { author: 'admission', kind: 'admit', job: SECRET.workbook + 0.5, attempt: 1 },
    { author: SECRET.path, kind: 'admit', job: 1, attempt: 1 },
    { author: 'admission', kind: 'admit', job: 1, attempt: 1, causes: [SECRET.tenant] },
    { author: 'isolation', kind: 'cpu', job: 1, attempt: 1, value: SECRET.text },
  ];
  for (const m of malformed) outputs.push(JSON.stringify(recorder.record(m as EventInput)));
  throwing = true;
  outputs.push(
    JSON.stringify(
      recorder.record({
        author: 'worker',
        kind: 'phase',
        code: 'loaded',
        job: SECRET.jobs[0],
        attempt: SECRET.attempts[0],
      })
    )
  );
  // A supervisor event with an extra secret field, and an event of a secret kind.
  const sink = supervisorSink<unknown>(recorder);
  sink.sink({
    kind: 'job-ended',
    atMs: 1,
    job: SECRET.jobs[2],
    cause: 'completed',
    contributors: 1,
    shutdown: false,
    note: SECRET.text,
  });
  sink.sink({ kind: SECRET.path });
  outputs.push(JSON.stringify(recorder.stats()), JSON.stringify(sink.stats()));
  const trace = collect(recorder);
  outputs.push(JSON.stringify(trace));
  const reconciliation = reconcile(trace);
  outputs.push(JSON.stringify(reconciliation));

  // A counter snapshot that carries a secret field refuses; a clean one projects.
  const leaky = projectIsolation(
    { launchRequests: 1, 'zq-secret-field': SECRET.tenant },
    { maxWorkers: 2 }
  );
  outputs.push(JSON.stringify(leaky));
  const isolation = projectIsolation({ launchRequests: 3, releases: 2 }, { maxWorkers: 2 });
  const { counters, records } = await supervisorCounters();
  const supervisor = projectSupervisor(counters, records, { maxWorkers: 2 });
  outputs.push(JSON.stringify(isolation), JSON.stringify(supervisor));
  const result = exportRun(SPECS, {
    reconciliation,
    loss: trace.loss,
    isolation,
    supervisor,
    sinks: sink.stats(),
  });
  if (!result.ok) throw new Error(`export refused: ${result.reason}`);
  outputs.push(result.json);
  return { outputs, exported: result.json };
}

describe('zero disclosure', () => {
  test('no output of a run carries a planted secret', async () => {
    const { outputs, exported } = await runWithSecrets();
    for (const text of outputs) expect(disclosureCount(text, SECRETS)).toBe(0);
    const parsed = JSON.parse(exported);
    expect(parsed.complete).toBe(false);
    expect(parsed.loss.refused).toBe(8);
    expect(parsed.sinks).toEqual({ events: 1, unreadable: 1, overflow: 0 });
    expect(parsed.loss.unclocked).toBe(1);
    expect(parsed.findings.map((f: { code: string }) => f.code)).toEqual(
      expect.arrayContaining(['records-refused', 'clock-regression'])
    );
  });

  test('the scanner finds a planted secret (positive control)', () => {
    const leaked = JSON.stringify({ job: SECRET.jobs[2], note: `x${SECRET.text}y` });
    expect(disclosureCount(leaked, SECRETS)).toBe(2);
    expect(disclosureCount('', SECRETS)).toBe(0);
  });
});

describe('the export schema', () => {
  const baseRun = () => {
    const clocks = manualClocks();
    const recorder = createRecorder({ clocks: clocks.clocks });
    driveScenario(standardScenario(), recorder, clocks);
    const trace = collect(recorder);
    return { reconciliation: reconcile(trace), loss: trace.loss };
  };

  test('a complete run exports in schema order within one page', () => {
    const run = baseRun();
    const isolation = projectIsolation(
      {
        launchRequests: 0,
        releases: 0,
        slotsInUse: 0,
        slotsPeak: 0,
        quarantinedSlots: 0,
        cancelRequests: 0,
        cancelAcks: 0,
        cancelAckMsMax: 0,
        stdoutBytes: 0,
        stderrBytesDiscarded: 0,
        cpuMicrosTotal: 0,
        memoryPeakMaxBytes: 0,
        refusals: {},
        exits: {},
        kills: {},
        cleanups: {},
        reaps: {},
        jobs: [],
      },
      { maxWorkers: 2 }
    );
    // Empty tables leave every key missing: the projection is partial and the export incomplete.
    expect(isolation.status).toBe('partial');
    const result = exportRun(SPECS, { ...run, isolation, supervisor: null });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.bytes).toBeLessThanOrEqual(64 * 1024);
    const parsed = JSON.parse(result.json);
    expect(Object.keys(parsed)).toEqual([
      'version',
      'complete',
      'loss',
      'findings',
      'moreFindings',
      'jobs',
      'moreJobs',
      'totals',
      'projections',
      'sinks',
    ]);
    expect(parsed.complete).toBe(false);
    const clean = exportRun(SPECS, { ...run, isolation: null, supervisor: null });
    expect(clean.ok && JSON.parse(clean.json).complete).toBe(true);
  });

  test('refuses unknown fields, foreign codes, getters, class instances and holes', () => {
    const schema: Schema = {
      t: 'object',
      fields: {
        n: { t: 'count' },
        c: { t: 'code', codes: ['a', 'b'] },
        l: { t: 'list', cap: 2, of: { t: 'count' } },
        m: { t: 'map', keys: ['x', 'y'], of: { t: 'count' } },
      },
    };
    const ok = { n: 1, c: 'a', l: [1], m: { y: 2, x: 1 } };
    expect(declassify(schema, ok)).toEqual({
      ok: true,
      json: '{"n":1,"c":"a","l":[1],"m":{"x":1,"y":2}}',
      bytes: 41,
    });
    const refusal = (value: unknown): string | null => {
      const r = declassify(schema, value);
      return r.ok ? null : r.reason;
    };
    expect(refusal({ ...ok, extra: SECRET.text })).toBe('unknown-field');
    expect(refusal({ ...ok, [Symbol('s')]: 1 })).toBe('unknown-field');
    expect(refusal({ ...ok, c: SECRET.text })).toBe('invalid-value');
    expect(refusal({ ...ok, m: { z: 1 } })).toBe('unknown-field');
    expect(refusal({ n: 1, c: 'a', l: [1] })).toBe('missing-field');
    expect(refusal({ ...ok, l: [1, 2, 3] })).toBe('over-cap');
    expect(refusal({ ...ok, l: [, 1] })).toBe('invalid-value');
    expect(refusal({ ...ok, n: Number.NaN })).toBe('invalid-value');
    expect(refusal({ ...ok, n: 2 ** 53 })).toBe('invalid-value');
    const getter = { ...ok };
    Object.defineProperty(getter, 'n', { get: () => SECRET.tenant, enumerable: true });
    expect(refusal(getter)).toBe('invalid-value');
    class Report {
      n = 1;
      c = 'a';
      l = [1];
      m = {};
    }
    expect(refusal(new Report())).toBe('not-object');
    for (const r of ['unknown-field', 'invalid-value']) expect(disclosureCount(r, SECRETS)).toBe(0);
  });

  test('refuses an export past one page', () => {
    const schema: Schema = { t: 'list', cap: 100_000, of: { t: 'count' } };
    const r = declassify(
      schema,
      Array.from({ length: 20_000 }, () => 123_456)
    );
    expect(r).toEqual({ ok: false, reason: 'too-large' });
  });

  test('a projection that names a rule or a field outside its spec refuses', async () => {
    const run = baseRun();
    const { counters, records } = await supervisorCounters();
    const supervisor = projectSupervisor(counters, records, { maxWorkers: 2 });
    if (supervisor.status === 'refused') throw new Error('fixture refused');
    expect(exportRun(SPECS, { ...run, isolation: null, supervisor }).ok).toBe(true);
    const forged = {
      ...supervisor,
      cross: [
        { id: 'zq-secret-field', outcome: 'pass', failures: 0 },
        ...supervisor.cross.slice(1),
      ],
    };
    const r = exportRun(SPECS, { ...run, isolation: null, supervisor: forged as never });
    expect(r).toEqual({ ok: false, reason: 'invalid-value' });
    const wrongSpec = exportRun(
      {
        isolation: isolationSpec(2),
        supervisor: { ...supervisorSpecs(2), admission: isolationSpec(2) },
      },
      { ...run, isolation: null, supervisor }
    );
    expect(wrongSpec.ok).toBe(false);
  });

  test('a counter of milliseconds exports its fraction; a forged fraction elsewhere refuses', async () => {
    const run = baseRun();
    const { counters, records } = await supervisorCounters();
    const timed = {
      ...counters,
      admission: {
        ...counters.admission,
        events: { ...counters.admission.events, queueWaitMs: 2.75 },
      },
    };
    const supervisor = projectSupervisor(timed, records, { maxWorkers: 2 });
    if (supervisor.status === 'refused') throw new Error('fixture refused');
    const out = exportRun(SPECS, { ...run, isolation: null, supervisor });
    if (!out.ok) throw new Error(out.reason);
    expect(
      JSON.parse(out.json).projections.supervisor.parts.admission.tables.events.queueWaitMs
    ).toBe(2.75);
    const admission = supervisor.parts.admission;
    if (admission.status === 'refused') throw new Error('fixture refused');
    // The schema keeps the unit: a fraction in a whole-number counter refuses the export.
    const forged = {
      ...supervisor,
      parts: {
        ...supervisor.parts,
        admission: {
          ...admission,
          tables: { ...admission.tables, events: { ...admission.tables.events, admitted: 0.5 } },
        },
      },
    };
    expect(exportRun(SPECS, { ...run, isolation: null, supervisor: forged }).ok).toBe(false);
  });

  test('a sink loss or an owner loss rule makes the export incomplete', async () => {
    const run = baseRun();
    const { counters, records } = await supervisorCounters();
    const lost = projectSupervisor(
      { ...counters, residency: { ...counters.residency, diagnosticFailures: 1 } },
      records,
      { maxWorkers: 2 }
    );
    const owner = exportRun(SPECS, { ...run, isolation: null, supervisor: lost });
    expect(owner.ok && JSON.parse(owner.json).complete).toBe(false);
    const overflow = exportRun(SPECS, {
      ...run,
      isolation: null,
      supervisor: null,
      sinks: { events: 3, unreadable: 0, overflow: 1 },
    });
    expect(overflow.ok && JSON.parse(overflow.json).complete).toBe(false);
  });

  test('an export of the wrong version refuses', () => {
    const run = baseRun();
    const good = exportRun(SPECS, { ...run, isolation: null, supervisor: null });
    if (!good.ok) throw new Error('fixture refused');
    const parsed = JSON.parse(good.json);
    expect(declassify(exportSchema(SPECS), parsed).ok).toBe(true);
    expect(declassify(exportSchema(SPECS), { ...parsed, version: 2 })).toEqual({
      ok: false,
      reason: 'invalid-value',
    });
  });
});
