// The study form of the merge (server-workbook-calculation task 1.4): the evidence of one limits
// study and the launcher report of its run. Every input is generated in `fixtures.ts`. Each
// control changes one field and must refuse with its own gap; nothing is written on a refusal.
import { afterEach, beforeEach, describe, expect, test } from 'bun:test';
import { mkdtempSync, readFileSync, rmSync, writeFileSync, existsSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { CASE_OWNERS } from './cases';
import { checkEvidence, type JsonRead } from './evidence';
import {
  cleanReap,
  context,
  completeSummary,
  loweredReading,
  interruptedSummary,
  interruptionRecord,
  launcherReport,
  studyEvidence,
} from './fixtures';
import { mergeStudy, parseMergeArgs, runMerge } from './merge';
import { mergeParts } from './part';

type Rec = Record<string, any>;
const read = (value: unknown): JsonRead => ({ ok: true, value });

function codes(study: unknown, report: unknown): string[] {
  const r = mergeStudy(read(study), read(report));
  return r.ok ? [] : r.gaps.map((g) => g.code);
}

function fields(study: unknown, report: unknown): string[] {
  const r = mergeStudy(read(study), read(report));
  return r.ok ? [] : r.gaps.map((g) => `${g.code}:${g.case ?? g.field ?? ''}`);
}

describe('merge of one study', () => {
  test('a passing study and its report make evidence that the full check accepts', () => {
    const r = mergeStudy(read(studyEvidence()), read(launcherReport()));
    if (!r.ok) throw new Error(JSON.stringify(r.gaps));
    expect((r.evidence.cases as Rec[]).map((c) => c.id)).toEqual([
      'memory',
      'cpu',
      'cancel-ack',
      'cancel-timeout',
      'queue',
      'second-session',
      'cleanup',
      'refusal',
      'capacity',
    ]);
    expect((r.evidence.runs as Rec[]).map((x) => [x.owner, x.reapClean])).toEqual([
      ['limits-producer', true],
      ['failure-producer', true],
    ]);
    expect(checkEvidence(r.evidence, context()).gaps).toEqual([]);
  });

  test('an unreadable input refuses', () => {
    expect(mergeStudy({ ok: false, reason: 'too-large' }, read(launcherReport())).ok).toBe(false);
    expect(mergeStudy(read(studyEvidence()), { ok: false, reason: 'missing' }).ok).toBe(false);
    expect(codes(null, launcherReport())).toContain('schema-mismatch');
    expect(codes(studyEvidence(), null)).toEqual(['report-unreadable']);
  });
});

describe('the study header', () => {
  const controls: [string, (s: Rec) => void, string][] = [
    ['schema', (s) => (s.schema = 'server-limits-evidence/0'), 'schema-mismatch'],
    ['profile id', (s) => (s.profile.id = 'server-limits/design-6/0'), 'profile-mismatch'],
    ['profile digest', (s) => (s.profile.sha256 = '0'.repeat(64)), 'profile-mismatch'],
    ['profile extra', (s) => (s.profile.note = 'x'), 'profile-mismatch'],
    ['profile absent', (s) => delete s.profile, 'profile-unpinned'],
    ['pins absent', (s) => delete s.pins, 'pins-missing'],
    ['pin malformed', (s) => (s.pins.node = 'v22.1.0'), 'pins-missing'],
    ['one part', (s) => s.parts.pop(), 'schema-mismatch'],
    ['three parts', (s) => s.parts.push(s.parts[0]), 'schema-mismatch'],
    ['parts absent', (s) => delete s.parts, 'schema-mismatch'],
    ['owner twice', (s) => (s.parts[1] = structuredClone(s.parts[0])), 'part-owner'],
    ['part pins', (s) => (s.parts[1].pins.imageId = `sha256:${'c'.repeat(64)}`), 'part-conflict'],
    ['part profile', (s) => (s.parts[0].profile.sha256 = 'f'.repeat(64)), 'part-conflict'],
  ];
  for (const [name, change, code] of controls) {
    test(`refuses: ${name}`, () => {
      const s = studyEvidence() as Rec;
      change(s);
      expect(codes(s, launcherReport())).toContain(code);
    });
  }

  test('header pins that differ from the report refuse', () => {
    const s = studyEvidence() as Rec;
    const pin = `sha256:${'d'.repeat(64)}`;
    s.pins.imageId = pin;
    for (const p of s.parts) p.pins.imageId = pin;
    expect(fields(s, launcherReport())).toEqual(['pins-mismatch:report.pins']);
  });
});

describe('the launcher report', () => {
  const controls: [string, (r: Rec) => void, string][] = [
    ['kind', (r) => (r.kind = 'faults'), 'report-failed:report.kind'],
    ['namespace', (r) => (r.namespace = 'in-use'), 'report-failed:report.namespace'],
    ['error', (r) => (r.error = 'image build failed'), 'report-failed:report.error'],
    ['profile', (r) => (r.profile.sha256 = '0'.repeat(64)), 'report-failed:report.profile'],
    ['pins absent', (r) => delete r.pins, 'pins-mismatch:report.pins'],
    ['pin differs', (r) => (r.pins.gateBundleSha256 = 'e'.repeat(64)), 'pins-mismatch:report.pins'],
    ['pin extra', (r) => (r.pins.extra = 'x'), 'pins-mismatch:report.pins'],
    [
      'parent envelope',
      (r) => (r.envelope.parent = 'mismatch'),
      'report-failed:report.envelope.parent',
    ],
    [
      'work envelope',
      (r) => (r.envelope.work = 'unreadable'),
      'report-failed:report.envelope.work',
    ],
    ['envelope absent', (r) => delete r.envelope, 'report-failed:report.envelope.parent'],
    ['supervisor exit', (r) => (r.supervisorExit = 1), 'report-failed:report.supervisorExit'],
    ['supervisor killed', (r) => (r.supervisorExit = null), 'report-failed:report.supervisorExit'],
    ['results', (r) => (r.results = 'missing'), 'report-failed:report.results'],
    ['evidence', (r) => (r.evidence = 'pins'), 'report-failed:report.evidence'],
    ['store', (r) => (r.storeRemoved = false), 'report-failed:report.storeRemoved'],
    ['outputs', (r) => (r.unexpectedOutputs = 1), 'report-failed:report.unexpectedOutputs'],
    ['outputs absent', (r) => delete r.unexpectedOutputs, 'report-failed:report.unexpectedOutputs'],
    ['check failed', (r) => (r.check.ok = false), 'report-failed:report.check'],
    ['check reason', (r) => (r.check.reason = 'case-failed'), 'report-failed:report.check'],
    ['check short', (r) => (r.check.expected = 8), 'report-failed:report.check'],
    ['check absent', (r) => (r.check = null), 'report-failed:report.check'],
    ['passed', (r) => (r.passed = 8), 'report-failed:report.passed'],
    ['case failed', (r) => (r.cases[3].pass = false), 'report-failed:report.cases'],
    ['case missing', (r) => r.cases.pop(), 'report-failed:report.cases'],
    ['case order', (r) => r.cases.reverse(), 'report-failed:report.cases'],
    [
      'case names only',
      (r) => (r.cases = r.cases.map((c: Rec) => c.case)),
      'report-failed:report.cases',
    ],
    [
      'case extra',
      (r) => r.cases.push({ case: 'memory', pass: true }),
      'report-failed:report.cases',
    ],
    ['reap absent', (r) => delete r.reap, 'reap-unclean:reap'],
    ['reap unclean', (r) => (r.reap.clean = false), 'reap-unclean:reap.clean'],
    ['cgroup left', (r) => (r.reap.cgroupGone = false), 'reap-unclean:reap.cgroupGone'],
    ['units left', (r) => (r.reap.unitsLeft = true), 'reap-unclean:reap.unitsLeft'],
    ['containers left', (r) => (r.reap.containersLeft = true), 'reap-unclean:reap.containersLeft'],
    ['image left', (r) => (r.reap.imageLeft = true), 'reap-unclean:reap.imageLeft'],
    ['transient left', (r) => (r.reap.transientLeft = 1), 'reap-unclean:reap.transientLeft'],
    ['transient unread', (r) => (r.reap.transientLeft = -1), 'reap-unclean:reap.transientLeft'],
    [
      'removed count',
      (r) => (r.reap.removedContainers = '3'),
      'reap-unclean:reap.removedContainers',
    ],
    ['siblings absent', (r) => delete r.reap.siblings, 'reap-unclean:reap.siblings'],
    ['sibling extra', (r) => (r.reap.siblings.v = cleanReap()), 'reap-unclean:reap.siblings'],
    [
      'sibling renamed',
      (r) => (r.reap.siblings = { v: cleanReap() }),
      'reap-unclean:reap.siblings',
    ],
    ['sibling unclean', (r) => (r.reap.siblings.u.clean = false), 'reap-unclean:reap.u.clean'],
    [
      'sibling cgroup',
      (r) => (r.reap.siblings.u.cgroupGone = false),
      'reap-unclean:reap.u.cgroupGone',
    ],
    ['sibling units', (r) => (r.reap.siblings.u.unitsLeft = true), 'reap-unclean:reap.u.unitsLeft'],
  ];
  for (const [name, change, gap] of controls) {
    test(`refuses: ${name}`, () => {
      const r = launcherReport() as Rec;
      change(r);
      expect(fields(studyEvidence(), r)).toContain(gap);
    });
  }
});

describe('the merged cases', () => {
  test('a case that fails its own checks refuses, whatever the report says', () => {
    const s = studyEvidence() as Rec;
    s.parts[0].cases.find((c: Rec) => c.id === 'queue').external.bodyBytesPulled = 1;
    expect(fields(s, launcherReport())).toContain('case-failed:queue');
    const t = studyEvidence() as Rec;
    t.parts[1].cases.find((c: Rec) => c.id === 'memory').outcome = 'fail';
    expect(fields(t, launcherReport())).toContain('case-failed:memory');
    const u = studyEvidence() as Rec;
    u.parts[1].cases.find((c: Rec) => c.id === 'cpu').diagnostics.pass = true;
    expect(fields(u, launcherReport())).toContain('diagnostics-incomplete:cpu');
  });

  test('an interrupted memory trace merges only with its valid interruption record', () => {
    const s = studyEvidence() as Rec;
    const memory = s.parts[1].cases.find((c: Rec) => c.id === 'memory');
    memory.diagnostics = interruptedSummary();
    delete memory.interruption;
    expect(fields(s, launcherReport())).toContain('diagnostics-incomplete:memory');
    memory.interruption = interruptionRecord('memory-limit', 'worker-lost');
    expect(fields(s, launcherReport())).toContain('diagnostics-incomplete:memory');
    memory.interruption = interruptionRecord('memory-limit', 'memory-limit');
    const r = mergeStudy(read(s), read(launcherReport()));
    if (!r.ok) throw new Error(JSON.stringify(r.gaps));
    const checked = checkEvidence(r.evidence, context());
    expect(checked.gaps).toEqual([]);
    expect(checked.cases.map((c) => c.diagnostics)).toEqual([
      'interrupted',
      'interrupted',
      'complete',
      'interrupted',
      'complete',
      'interrupted',
      'complete',
      'none',
      'complete',
    ]);
  });

  test('a missing case, a case of the wrong owner and a part gap refuse', () => {
    const s = studyEvidence() as Rec;
    s.parts[0].cases = s.parts[0].cases.filter((c: Rec) => c.id !== 'cleanup');
    expect(fields(s, launcherReport())).toContain('case-missing:cleanup');
    const t = studyEvidence() as Rec;
    t.parts[0].cases.push(t.parts[1].cases.pop());
    expect(codes(t, launcherReport())).toContain('part-case-owner');
    const u = studyEvidence() as Rec;
    u.parts[0].supervisorReap = 'unclean';
    expect(codes(u, launcherReport())).toContain('reap-unclean');
    const v = studyEvidence() as Rec;
    v.parts[0].pinCheck.node = 'mismatch';
    expect(codes(v, launcherReport()).length).toBeGreaterThan(0);
  });
});

describe('merge refusals', () => {
  test('an invalid owner stops the merge before any owner value is used', () => {
    for (const owner of ['synthetic-note', { toString: 'synthetic-note' }, null, ['x'], 7]) {
      const s = studyEvidence() as Rec;
      s.parts[1].owner = owner;
      delete s.parts[1].pins;
      let r: ReturnType<typeof mergeStudy> | undefined;
      expect(() => {
        r = mergeStudy(read(s), read(launcherReport()));
      }).not.toThrow();
      expect(r).toEqual({ ok: false, gaps: [{ code: 'part-owner', field: 'parts' }] });
      expect(JSON.stringify(r)).not.toContain('synthetic');
    }
  });

  // Each change makes a merged study that the full check must refuse.
  const controls: [string, (st: Rec) => void, string][] = [
    [
      'failed step',
      (st) => (st.parts[1].cases.find((c: Rec) => c.id === 'cpu').steps[0].pass = false),
      'case-failed:cpu:steps.0',
    ],
    [
      'wrong limits',
      (st) =>
        (st.parts[1].cases.find((c: Rec) => c.id === 'cpu').observedLimits = [
          {
            memoryMaxBytes: null,
            swapMaxBytes: 1,
            cpuQuotaMicros: 100000,
            cpuPeriodMicros: 100000,
            pidsMax: 64,
          },
        ]),
      'preflight-mismatch:cpu:observedLimits.0.memoryMaxBytes',
    ],
    [
      'missing failure preflight',
      (st) => delete st.parts[1].preflight,
      'preflight-missing::preflight',
    ],
    [
      'conflicting memory',
      (st) => (st.parts[1].preflight.worker.memoryMax = String(64 * 1024 * 1024)),
      'preflight-mismatch:memory:external.memoryMaxBytes',
    ],
    [
      'missing trace operation',
      (st) => {
        const row = st.parts[1].cases.find((c: Rec) => c.id === 'cpu');
        row.supervisor.endCause = 'cpu-limit';
        row.diagnostics = { ...interruptedSummary(), workerElapsedMeasured: 0, workerRecords: 1 };
        row.interruption = interruptionRecord('cpu-limit', 'cpu-budget');
      },
      'diagnostics-incomplete:cpu:summary',
    ],
  ];
  for (const [name, change, gap] of controls) {
    test(`refuses: ${name}`, () => {
      const st = studyEvidence() as Rec;
      change(st);
      const r = mergeStudy(read(st), read(launcherReport()));
      const gaps = r.ok ? checkEvidence(r.evidence, context()).gaps : r.gaps;
      expect(gaps.map((g) => `${g.code}:${g.case ?? ''}:${g.field ?? ''}`)).toContain(gap);
    });
  }

  test('the same study without a change merges and is accepted', () => {
    const r = mergeStudy(read(studyEvidence()), read(launcherReport()));
    if (!r.ok) throw new Error(JSON.stringify(r.gaps));
    expect(checkEvidence(r.evidence, context()).accepted).toBe(true);
  });
});

describe('producer rows, steps and measured operations', () => {
  type Variant = (st: Rec, rp: Rec) => void;
  const row = (st: Rec, id: string): Rec =>
    st.parts
      .find((p: Rec) => p.owner === CASE_OWNERS[id as keyof typeof CASE_OWNERS])
      .cases.find((r: Rec) => r.id === id);
  /** The gaps of the study merge, or of the full check of the merged evidence. */
  const gapsOf = (change: Variant): string[] => {
    const st = studyEvidence() as Rec;
    const rp = launcherReport() as Rec;
    change(st, rp);
    const r = mergeStudy(read(st), read(rp));
    const gaps = r.ok ? checkEvidence(r.evidence, context()).gaps : r.gaps;
    return gaps.map((g) => `${g.code}:${g.case ?? ''}:${g.field ?? ''}`);
  };

  test('the clean study merges and the full check accepts it', () => {
    expect(gapsOf(() => {})).toEqual([]);
  });

  // Each change alters one part of a producer row: a worker reading, a guard, a reap, a summary
  // count, a step or a memory peak.
  const controls: [string, Variant, string][] = [
    [
      'second worker reading missing',
      (st) => row(st, 'second-session').observedLimits.pop(),
      'field-invalid:second-session:observedLimits',
    ],
    [
      'third worker reading',
      (st) => row(st, 'second-session').observedLimits.push(loweredReading()),
      'field-invalid:second-session:observedLimits',
    ],
    [
      'no unread reply',
      (st) => (row(st, 'cpu').supervisor.bufferedReplyBytes = 0),
      'case-failed:cpu:supervisor.bufferedReplyBytes',
    ],
    [
      'unread reply unknown',
      (st) => delete row(st, 'cpu').supervisor.bufferedReplyBytes,
      'field-missing:cpu:supervisor.bufferedReplyBytes',
    ],
    [
      'unread reply above the bound',
      (st) => (row(st, 'cpu').supervisor.bufferedReplyBytes = 16 * 1024 * 1024 + 1),
      'threshold-exceeded:cpu:supervisor.bufferedReplyBytes',
    ],
    ['tools guard false', (_, rp) => (rp.guards.tools = false), 'report-failed::report.guards'],
    ['idle guard false', (_, rp) => (rp.guards.idle = false), 'report-failed::report.guards'],
    ['idle guard missing', (_, rp) => delete rp.guards.idle, 'report-failed::report.guards'],
    ['guards absent', (_, rp) => delete rp.guards, 'report-failed::report.guards'],
    [
      'study reap unclean',
      (_, rp) => Object.assign(rp.reap, { cgroupGone: false, imageLeft: true }),
      'reap-unclean::reap.cgroupGone',
    ],
    [
      'sibling reap unclean',
      (_, rp) => (rp.reap.siblings.u.unitsLeft = true),
      'reap-unclean::reap.u.unitsLeft',
    ],
    [
      'no measured operation',
      (st) => {
        const cpu = row(st, 'cpu');
        cpu.supervisor.endCause = 'cpu-limit';
        cpu.diagnostics = {
          ...interruptedSummary(),
          workerElapsedMeasured: 0,
          workerRecords: 1,
          operationsTraced: 1,
          operationsCounted: 1,
          elapsedRecords: 1,
        };
        cpu.interruption = interruptionRecord('cpu-limit', 'cpu-budget');
      },
      'diagnostics-incomplete:cpu:summary',
    ],
    [
      'steps cut to one',
      (st) => (row(st, 'cpu').steps = [{ name: 'open new', pass: true }]),
      'case-failed:cpu:steps.names',
    ],
    [
      'unread release step missing',
      (st) =>
        (row(st, 'cpu').steps = row(st, 'cpu').steps.filter(
          (x: Rec) => x.name !== 'unread reply released after termination'
        )),
      'case-failed:cpu:steps.names',
    ],
    [
      'steps reordered',
      (st) => row(st, 'memory').steps.reverse(),
      'case-failed:memory:steps.names',
    ],
    [
      'step added',
      (st) => row(st, 'cancel-ack').steps.push({ name: 'extra', pass: true }),
      'case-failed:cancel-ack:steps.names',
    ],
    [
      'step renamed',
      (st) => (row(st, 'second-session').steps[6].name = 'outside oom kill rose'),
      'case-failed:second-session:steps.names',
    ],
    ...(['memory', 'cpu', 'cancel-ack', 'cancel-timeout'] as const).map(
      (id): [string, Variant, string] => [
        `${id}: a second worker reading`,
        (st) => row(st, id).observedLimits.push({ ...row(st, id).observedLimits[0] }),
        `field-invalid:${id}:observedLimits`,
      ]
    ),
    [
      'second-session: a third worker reading',
      (st) =>
        row(st, 'second-session').observedLimits.push({
          ...row(st, 'second-session').observedLimits[0],
        }),
      'field-invalid:second-session:observedLimits',
    ],
    [
      'cpu: recover step failed',
      (st) => (row(st, 'cpu').steps.find((x: Rec) => x.name === 'recover').pass = false),
      'case-failed:cpu:steps.6',
    ],
    [
      'cpu: recover step missing',
      (st) =>
        (row(st, 'cpu').steps = row(st, 'cpu').steps.filter((x: Rec) => x.name !== 'recover')),
      'case-failed:cpu:steps.names',
    ],
    [
      'cpu: recover step twice',
      (st) => row(st, 'cpu').steps.splice(6, 0, { name: 'recover', pass: true }),
      'case-failed:cpu:steps.names',
    ],
    [
      'cpu: recover and interruption steps swapped',
      (st) => {
        const steps = row(st, 'cpu').steps;
        [steps[6], steps[7]] = [steps[7], steps[6]];
      },
      'case-failed:cpu:steps.names',
    ],
    [
      'impossible memory peak',
      (st) => (row(st, 'cpu').diagnostics.memoryPeakMaxBytes = 1024 ** 3),
      'preflight-mismatch:cpu:diagnostics.memoryPeakMaxBytes',
    ],
  ];
  for (const [name, change, gap] of controls) {
    test(`refuses: ${name}`, () => {
      expect(gapsOf(change)).toContain(gap);
    });
  }

  // The measured operations of each case: one fewer is a gap, the count passes. Every producer
  // but memory runs exactly that many, so one more is a gap too; the memory case can run a
  // second idle checkpoint, so its count is a minimum.
  const exact = new Set([
    'cpu',
    'cancel-ack',
    'cancel-timeout',
    'second-session',
    'queue',
    'capacity',
    'cleanup',
  ]);
  const minimum: [string, number][] = [
    ['memory', 7],
    ['cpu', 2],
    ['cancel-ack', 2],
    ['cancel-timeout', 0],
    ['second-session', 2],
    ['queue', 10],
    ['capacity', 8],
    ['cleanup', 200],
  ];
  for (const [id, min] of minimum) {
    test(`${id}: ${exact.has(id) ? 'exactly' : 'at least'} ${min} measured operations`, () => {
      const interrupted = ['memory', 'cpu', 'cancel-timeout', 'second-session'].includes(id);
      const summary = (measured: number): Rec => {
        const k = interrupted ? 1 : 0;
        const ops = measured + k;
        const base = interrupted ? interruptedSummary() : completeSummary();
        return {
          ...base,
          operationsTraced: ops,
          operationsCounted: ops,
          elapsedRecords: ops,
          workerElapsedMeasured: measured,
          workerRecords: 2 * measured + k,
          records: 2 * measured + k + 23 + 9 + ops + 30,
        };
      };
      const job: Record<string, [string, string]> = {
        memory: ['memory-limit', 'memory-limit'],
        cpu: ['cpu-limit', 'cpu-budget'],
        'cancel-timeout': ['terminated', 'cancel-timeout'],
        'second-session': ['memory-limit', 'memory-limit'],
      };
      const set = (measured: number) => (st: Rec) => {
        row(st, id).diagnostics = summary(measured);
        if (interrupted) row(st, id).interruption = interruptionRecord(...job[id]!);
      };
      expect(gapsOf(set(min))).toEqual([]);
      const gap = `diagnostics-incomplete:${id}:${interrupted ? 'summary' : ''}`;
      if (min > 0) expect(gapsOf(set(min - 1))).toContain(gap);
      if (exact.has(id)) expect(gapsOf(set(min + 1))).toContain(gap);
      else expect(gapsOf(set(min + 1))).toEqual([]);
    });
  }

  test('a complete memory trace still counts the allocation', () => {
    const complete = (ops: number) => (st: Rec) => {
      const r = row(st, 'memory');
      delete r.interruption;
      r.diagnostics = completeSummary(ops, 2 * ops);
    };
    expect(gapsOf(complete(7))).toContain('diagnostics-incomplete:memory:operationsTraced');
    expect(gapsOf(complete(8))).toEqual([]);
  });

  // Without worker records, the supervisor still traces the measured operations of the case and
  // the lost one. Both merge paths check it.
  for (const [id, min, exactly] of [
    ['memory', 7, false],
    ['cancel-timeout', 0, true],
  ] as const) {
    test(`${id}: absent worker records keep the supervisor count`, () => {
      const absent = (traced: number) => (st: Rec) => {
        const r = row(st, id);
        delete r.interruption;
        r.diagnostics = {
          ...completeSummary(traced, 0),
          unsupported: ['worker-records-absent'],
          workerElapsedMeasured: 0,
          records: 40 + traced,
        };
      };
      const both = (change: Variant): string[] => {
        const st = studyEvidence() as Rec;
        const rp = launcherReport() as Rec;
        change(st, rp);
        const parts = mergeParts(
          st.parts.map((p: Rec) => ({ part: read(p), reap: read(rp.reap) }))
        );
        const separate = parts.ok ? checkEvidence(parts.evidence, context()).gaps : parts.gaps;
        return [
          ...gapsOf(change),
          ...separate.map((g) => `${g.code}:${g.case ?? ''}:${g.field ?? ''}`),
        ];
      };
      expect(both(absent(min + 1))).toEqual([]);
      const gap = `diagnostics-incomplete:${id}:`;
      expect(
        both((st) => {
          absent(min + 1)(st);
          row(st, id).diagnostics.workerWorkUnits = 1;
        })
      ).toEqual([gap, gap]);
      for (const traced of [0, min, ...(exactly ? [min + 2, 50] : [])]) {
        expect([traced, both(absent(traced))]).toEqual([traced, [gap, gap]]);
      }
      if (!exactly) expect(both(absent(min + 2))).toEqual([]);
    });
  }
});

describe('the command', () => {
  let dir = '';
  beforeEach(() => {
    dir = mkdtempSync(join(tmpdir(), 'server-limits-merge-'));
  });
  afterEach(() => {
    rmSync(dir, { recursive: true, force: true });
  });

  test('study arguments, and every mixed or partial form refuses', () => {
    expect(parseMergeArgs(['--study', 'a', '--report', 'b', '--out', 'c'])).toEqual({
      ok: true,
      mode: 'study',
      study: 'a',
      report: 'b',
      out: 'c',
    });
    for (const argv of [
      ['--study', 'a', '--out', 'c'],
      ['--report', 'b', '--out', 'c'],
      ['--study', 'a', '--report', 'b'],
      ['--study', 'a', '--study', 'a', '--report', 'b', '--out', 'c'],
      ['--study', 'a', '--report', 'b', '--report', 'b', '--out', 'c'],
      ['--study', 'a', '--report', 'b', '--part', 'p', '--reap', 'r', '--out', 'c'],
      ['--study', '--report', 'b', '--out', 'c'],
      ['--study', 'a', '--report', 'b', '--out', ''],
    ]) {
      expect(parseMergeArgs(argv)).toEqual({ ok: false });
    }
  });

  test('writes the merged evidence once, private, and never overwrites', () => {
    const study = join(dir, 'evidence.json');
    const report = join(dir, 'report.json');
    const out = join(dir, 'merged.json');
    writeFileSync(study, JSON.stringify(studyEvidence()));
    writeFileSync(report, JSON.stringify(launcherReport()));
    const args = { ok: true as const, mode: 'study' as const, study, report, out };
    expect(runMerge(args).code).toBe(0);
    const merged = JSON.parse(readFileSync(out, 'utf8'));
    expect(checkEvidence(merged, context()).accepted).toBe(true);
    expect(Bun.file(out).size).toBeGreaterThan(0);
    const before = readFileSync(out, 'utf8');
    const again = runMerge(args);
    expect(again.code).toBe(1);
    expect(again.output).toContain('output-exists');
    expect(readFileSync(out, 'utf8')).toBe(before);
  });

  test('a refused merge writes nothing', () => {
    const study = join(dir, 'evidence.json');
    const report = join(dir, 'report.json');
    const out = join(dir, 'merged.json');
    writeFileSync(study, JSON.stringify(studyEvidence()));
    const r = launcherReport();
    r.supervisorExit = 1;
    writeFileSync(report, JSON.stringify(r));
    const result = runMerge({ ok: true, mode: 'study', study, report, out });
    expect(result.code).toBe(1);
    expect(result.output).toContain('report.supervisorExit');
    expect(existsSync(out)).toBe(false);
    expect(runMerge({ ok: true, mode: 'study', study, report: join(dir, 'none'), out }).code).toBe(
      1
    );
    expect(existsSync(out)).toBe(false);
  });
});
