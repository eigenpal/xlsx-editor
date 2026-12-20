// The formula benchmark command line and its study entries (workbook-formulas task 7.1).
// Test-only. It runs the tiny work check in process, checks synthetic study outputs, and bundles
// the two study entries into a new temporary directory to check that they import only
// built-in modules, as the launcher requires. Nothing runs at the caps and nothing starts a process.
import { describe, expect, test } from 'bun:test';
import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { STUDY_SIBLINGS as LAUNCHER_SIBLINGS, studyGuards } from '../server-isolation/study';
import { fakeHost } from '../server-isolation/fake-host';
import { STUDY_KINDS } from '../server-isolation/study-envelope';
import { STUDY_GUARDS, STUDY_SIBLINGS } from '../server-limits/case-check';
import { CASE_IDS as LIMITS_CASE_IDS } from '../server-limits/cases';
import { reportGaps } from '../server-limits/merge';
import * as limitsProfile from '../server-limits/profile';
import {
  type Checkout,
  acceptBench,
  formulaReportGaps,
  parseBenchArgs,
  runWork,
} from './calc-graph-bench';
import { CASE_IDS } from './calc-graph/cases';
import { DOUBLE_WORKLOADS } from './calc-graph/doubles';
import { PROFILE_ID, profileSha256 } from './calc-graph/profile';
import { PINS, goodEvidence, goodPass, goodReport } from './calc-graph/test-fixtures';
import { BENCH_WORKLOADS } from './calc-graph/workload-table';

describe('the benchmark command line', () => {
  test('parses strictly', () => {
    expect(parseBenchArgs(['--mode', 'work'])).toEqual({ mode: 'work' });
    expect(parseBenchArgs(['--mode', 'accept', '--evidence', 'e', '--report', 'r'])).toEqual({
      mode: 'accept',
      evidence: 'e',
      report: 'r',
    });
    for (const bad of [
      [],
      ['--mode'],
      ['--mode', 'caps'],
      ['--mode', 'work', '--evidence', 'e'],
      ['--mode', 'accept', '--evidence', 'e'],
      ['--mode', 'work', '--mode', 'work'],
      ['--size', 'caps'],
      ['--mode', '--evidence'],
    ])
      expect(parseBenchArgs(bad)).toBeNull();
  });

  test('runs the tiny work check and fails a wrong count or a broken table', () => {
    const out = runWork();
    expect(out.pass).toBe(true);
    expect(out.profile).toEqual({ id: PROFILE_ID, sha256: profileSha256() });
    expect(out.workloads.map((w) => [w.id, w.work])).toEqual(
      BENCH_WORKLOADS.map((w) => [w.id, 'ok'])
    );
    const wrong = DOUBLE_WORKLOADS.map((w, i) =>
      i === 1 ? { ...w, prepare: (s: 'tiny' | 'caps') => ({ ...w.prepare(s), units: 125 }) } : w
    );
    const failed = runWork(wrong);
    expect(failed.pass).toBe(false);
    expect(failed.workloads[1]!.work).toBe('units-mismatch');
    const throwing = [
      {
        ...DOUBLE_WORKLOADS[0]!,
        prepare: () => {
          throw new Error('x');
        },
      },
    ];
    expect(runWork(throwing).workloads[0]!.work).toBe('prepare-failed');
    expect(runWork([])).toMatchObject({ pass: false, table: 'table-empty' });
  });

  test('accepts a complete run: a clean report, the same pins, the commit and a clean checkout', () => {
    const clean: Checkout = { commit: PINS.commit, dirty: false };
    const out = acceptBench(goodEvidence(), goodReport(), clean);
    expect(out.gaps).toEqual([]);
    expect(out.accepted).toBe(true);
  });

  test('refuses a run for every launcher report field, the commit and a changed checkout', () => {
    const clean: Checkout = { commit: PINS.commit, dirty: false };
    const evidence = goodEvidence();
    const fields = (report: unknown, c = clean) => {
      const out = acceptBench(evidence, report, c);
      expect(out.accepted).toBe(false);
      return out.gaps.map((g) => ('field' in g && g.field ? `${g.code}:${g.field}` : g.code));
    };
    const with_ = (edit: (r: Record<string, any>) => void) => {
      const r = goodReport() as Record<string, any>;
      edit(r);
      return r;
    };
    expect(fields(null)).toContain('report-unreadable:report');
    // The commit alone is not the pins of the study.
    expect(fields(with_((r) => (r.pins = { commit: PINS.commit })))).toEqual(
      expect.arrayContaining(['pins-mismatch:report.pins', 'pins-mismatch'])
    );
    expect(fields(with_((r) => (r.pins = { ...PINS, node: 'v24.2.0' })))).toEqual(
      expect.arrayContaining(['pins-mismatch:report.pins', 'pins-mismatch'])
    );
    const cases: [string, (r: Record<string, any>) => void][] = [
      ['report-failed:report.kind', (r) => (r.kind = 'limits')],
      ['report-failed:report.namespace', (r) => (r.namespace = 'reused')],
      ['report-failed:report.guards', (r) => (r.guards.idle = false)],
      ['report-failed:report.guards', (r) => delete r.guards.socket],
      ['report-failed:report.guards', (r) => (r.guards.extra = true)],
      ['report-failed:report.error', (r) => (r.error = 'x')],
      [
        'report-failed:report.profile',
        (r) => (r.profile = { id: PROFILE_ID, sha256: '0'.repeat(64) }),
      ],
      ['report-failed:report.envelope.parent', (r) => delete r.envelope],
      ['report-failed:report.envelope.work', (r) => (r.envelope.work = 'unverified')],
      ['report-failed:report.supervisorExit', (r) => (r.supervisorExit = 1)],
      ['report-failed:report.results', (r) => (r.results = 'missing')],
      ['report-failed:report.evidence', (r) => (r.evidence = 'malformed')],
      ['report-failed:report.storeRemoved', (r) => (r.storeRemoved = false)],
      ['report-failed:report.unexpectedOutputs', (r) => (r.unexpectedOutputs = 1)],
      ['report-failed:report.check', (r) => (r.check.passed = 1)],
      ['report-failed:report.check', (r) => (r.check.reason = 'x')],
      ['report-failed:report.passed', (r) => (r.passed = 1)],
      ['report-failed:report.cases', (r) => (r.cases[1].pass = false)],
      ['report-failed:report.cases', (r) => r.cases.reverse()],
      ['reap-unclean:reap.unitsLeft', (r) => (r.reap.unitsLeft = true)],
      ['reap-unclean:reap.removedContainers', (r) => (r.reap.removedContainers = -1)],
      ['reap-unclean:reap.u.clean', (r) => (r.reap.siblings.u.clean = false)],
      ['reap-unclean:reap.u.transientLeft', (r) => (r.reap.siblings.u.transientLeft = 1)],
      ['reap-unclean:reap.siblings', (r) => delete r.reap.siblings],
      ['reap-unclean:reap.siblings', (r) => (r.reap.siblings.v = r.reap.siblings.u)],
    ];
    for (const [gap, edit] of cases) expect(fields(with_(edit))).toContain(gap);
    expect(fields(goodReport(), { commit: 'd'.repeat(40), dirty: false })).toContain(
      'commit-mismatch'
    );
    expect(fields(goodReport(), { commit: null, dirty: false })).toContain('commit-mismatch');
    expect(fields(goodReport(), { commit: PINS.commit, dirty: true })).toContain('tree-dirty');
    // A failed evidence check refuses the run, whatever the report says.
    const late = goodEvidence(
      goodPass('normal', { sample: (s, i) => (i === 0 ? { ...s, wallMicros: 250_001 } : s) })
    );
    expect(acceptBench(late, goodReport(), clean)).toMatchObject({ accepted: false });
  });
});

describe('the shared launcher report check', () => {
  const header = () => ({
    profile: { id: PROFILE_ID, sha256: profileSha256() },
    pins: { ...PINS },
  });
  const fieldsOf = (gaps: readonly { code: string; field?: string }[]) =>
    gaps.map((g) => `${g.code}:${g.field ?? ''}`);

  test('differs from a formula report only in the kind and the case list', () => {
    expect(fieldsOf(reportGaps(goodReport(), header()))).toEqual(
      ['report.kind', 'report.check', 'report.passed', 'report.cases'].map(
        (f) => `report-failed:${f}`
      )
    );
    expect(formulaReportGaps(goodReport(), header())).toEqual([]);
  });

  test('keeps every shared field strict and refuses a limits report', () => {
    const r = goodReport() as Record<string, any>;
    r.reap.siblings.u.imageLeft = true;
    r.guards.idle = false;
    expect(fieldsOf(formulaReportGaps(r, header()))).toEqual([
      'report-failed:report.guards',
      'reap-unclean:reap.u.imageLeft',
    ]);
    // A complete report of the limits study, with its kind, its case list and its profile.
    const limits = goodReport() as Record<string, any>;
    const n = LIMITS_CASE_IDS.length;
    Object.assign(limits, {
      kind: 'limits',
      profile: { id: limitsProfile.PROFILE_ID, sha256: limitsProfile.profileSha256() },
      cases: LIMITS_CASE_IDS.map((id) => ({ case: id, pass: true })),
      check: { ok: true, reason: null, passed: n, total: n, expected: n },
      passed: n,
      total: n,
    });
    expect(reportGaps(limits, { ...header(), profile: limits.profile })).toEqual([]);
    expect(fieldsOf(formulaReportGaps(limits, header()))).toEqual([
      'report-failed:report.kind',
      'report-failed:report.profile',
      'report-failed:report.check',
      'report-failed:report.passed',
      'report-failed:report.cases',
    ]);
    // The formula kind with the limits profile is refused as well.
    const swapped = { ...goodReport(), profile: limits.profile };
    expect(fieldsOf(formulaReportGaps(swapped, header()))).toEqual([
      'report-failed:report.profile',
    ]);
  });

  test('names the same profile, guards and siblings as the launcher', () => {
    expect(STUDY_KINDS.formula.profileId).toBe(PROFILE_ID);
    expect([...STUDY_KINDS.formula.cases]).toEqual([...CASE_IDS]);
    expect(STUDY_KINDS.formula.available).toBe(true);
    expect(PROFILE_ID).not.toBe(limitsProfile.PROFILE_ID);
    expect(profileSha256()).not.toBe(limitsProfile.profileSha256());
    const root = mkdtempSync(join(tmpdir(), 'bench-guards-'));
    try {
      expect(Object.keys(studyGuards(fakeHost({ root }).port)).sort()).toEqual(
        [...STUDY_GUARDS].sort()
      );
    } finally {
      rmSync(root, { recursive: true, force: true });
    }
    expect([...LAUNCHER_SIBLINGS]).toEqual([...STUDY_SIBLINGS]);
  });
});

describe('the study entries', () => {
  test('bundle with built-in modules only, and the payload exports run', async () => {
    const out = mkdtempSync(join(tmpdir(), 'bench-bundles-'));
    try {
      for (const name of ['payload', 'study']) {
        const r = await Bun.build({
          entrypoints: [join(import.meta.dir, 'calc-graph', `${name}.ts`)],
          target: 'node',
          format: 'esm',
          minify: { syntax: true, whitespace: false, identifiers: false },
          define: { __XLSX_TEST_METER__: 'true' },
          naming: `${name}.mjs`,
          outdir: out,
        });
        expect(r.success).toBe(true);
        const text = readFileSync(join(out, `${name}.mjs`), 'utf8');
        const specs = [
          ...text.matchAll(/(?:^|[;\s])(?:import|export)\s[^'"]*?from\s*['"]([^'"]+)['"]/gm),
          ...text.matchAll(/\bimport\(\s*['"]([^'"]+)['"]\s*\)/g),
        ].map((m) => m[1]!);
        expect(specs.filter((s) => !s.startsWith('node:'))).toEqual([]);
      }
      const mod = (await import(join(out, 'payload.mjs'))) as { run?: unknown };
      expect(typeof mod.run).toBe('function');
    } finally {
      rmSync(out, { recursive: true, force: true });
    }
  });
});
