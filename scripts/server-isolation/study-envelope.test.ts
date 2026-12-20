// The study kinds and the per-run study configuration (server-workbook-calculation task 1.4).
// Test-only. It checks tables and configuration objects, and reads tiny files in a new directory
// under the system temporary directory.
import { describe, expect, test } from 'bun:test';
import { mkdtempSync, rmSync, symlinkSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import {
  DESIGN_ENVELOPE,
  MAX_STUDY_CONFIG_BYTES,
  SEALED_EVIDENCE_KINDS,
  STUDY_KINDS,
  type StudyConfigProblem,
  type StudyPins,
  availableKind,
  checkStudyConfig,
  checkStudyEvidence,
  checkStudyResults,
  expectedSliceFiles,
  isStudyKind,
  makeStudyConfig,
  readStudyConfig,
  caseRefusal,
  selectCases,
} from './study-envelope';

const limits = STUDY_KINDS.limits;
const NS = 'xstuabc123';
const WORK = `/srv/local/triage/server-isolation/${NS}`;
const PINS: StudyPins = {
  commit: 'c'.repeat(40),
  seccompSha256: '1'.repeat(64),
  gateBundleSha256: '2'.repeat(64),
  payloadBundleSha256: '3'.repeat(64),
  imageId: `sha256:${'4'.repeat(64)}`,
  node: 'v24.1.0',
};
const executor = {
  namespace: NS,
  containerTool: '/usr/bin/docker',
  serviceTool: '/usr/bin/systemctl',
  busTool: '/usr/bin/busctl',
  containerSocket: '/run/user/1000/docker.sock',
  userRuntimeDir: '/run/user/1000',
  cgroupRoot: '/sys/fs/cgroup/user.slice/user-1000.slice/user@1000.service',
  stateDir: `${WORK}/state`,
  imageId: PINS.imageId,
  seccompProfile: { path: '/pin/seccomp.json', sha256: PINS.seccompSha256 },
  gateBundle: { path: `${WORK}/bundles/gate.mjs`, sha256: PINS.gateBundleSha256 },
  payloadBundle: { path: `${WORK}/bundles/payload.mjs`, sha256: PINS.payloadBundleSha256 },
};
const reading = (part: 'parent' | 'work', unit: string) => ({
  unit,
  limits: { ...DESIGN_ENVELOPE[part] },
  files: expectedSliceFiles(DESIGN_ENVELOPE[part]),
});
const config = () =>
  makeStudyConfig({
    kind: 'limits',
    spec: limits,
    cases: ['memory', 'cleanup'],
    executor,
    profile: { id: limits.profileId, sha256: 'f'.repeat(64) },
    pins: PINS,
    envelope: {
      parent: reading('parent', `${NS}.slice`),
      work: reading('work', `${NS}-work.slice`),
    },
    work: WORK,
  });
const clone = () => JSON.parse(JSON.stringify(config()));

describe('the study kinds', () => {
  test('are a frozen allowlist for all registered studies', () => {
    expect(Object.keys(STUDY_KINDS)).toEqual([
      'limits',
      'formula',
      'workbook',
      'writer',
      'connected',
      'quantity',
    ]);
    expect(
      Object.isFrozen(STUDY_KINDS) && Object.isFrozen(limits) && Object.isFrozen(limits.cases)
    ).toBe(true);
    expect(availableKind('limits')).toBe(limits);
    expect(availableKind('formula')).toBe(STUDY_KINDS.formula);
    expect(availableKind('workbook')).toBe(STUDY_KINDS.workbook);
    expect(availableKind('writer')).toBe(STUDY_KINDS.writer);
    // The writer study keeps the pinned profile of the workbook study, with its own payload.
    expect(STUDY_KINDS.writer).toMatchObject({
      supervisor: 'scripts/server-writer/study.ts',
      payload: 'packages/server/src/supervisor/payload-writer.ts',
      profileModule: STUDY_KINDS.workbook.profileModule,
      profileId: STUDY_KINDS.workbook.profileId,
      evidenceSchema: 'server-writer-evidence/2',
      timeoutMs: STUDY_KINDS.workbook.timeoutMs,
      testMeter: false,
    });
    expect(Object.isFrozen(STUDY_KINDS.writer.cases)).toBe(true);
    expect(availableKind('connected')).toMatchObject({
      cases: ['connected-manual'],
      completeCases: true,
      testMeter: false,
      supervisor: 'scripts/server-connected/study.ts',
      payload: 'packages/server/src/supervisor/payload-writer.ts',
      evidenceSchema: 'server-connected-session/1',
    });
    expect(availableKind('quantity')).toMatchObject({
      payload: STUDY_KINDS.writer.payload,
      profileModule: STUDY_KINDS.writer.profileModule,
      profileId: STUDY_KINDS.writer.profileId,
      cases: ['quantity-manual', 'quantity-recover'],
      testMeter: false,
      completeCases: true,
      evidenceSchema: 'server-quantity-evidence/1',
    });
    expect(SEALED_EVIDENCE_KINDS).toEqual(['workbook', 'writer', 'quantity']);
    expect(Object.isFrozen(SEALED_EVIDENCE_KINDS)).toBe(true);
    expect(limits).toMatchObject({
      supervisor: 'scripts/server-limits/study.ts',
      payload: 'scripts/server-limits/payload.ts',
      evidenceSchema: 'server-limits-evidence/1',
      timeoutMs: 900_000,
      testMeter: true,
    });
    for (const name of ['', 'Limits', '../limits', '/x/study.ts', '__proto__', 'constructor', 1])
      expect(isStudyKind(name)).toBe(false);
  });

  test('select known cases in catalog order', () => {
    expect(selectCases(limits, [])).toEqual([...limits.cases]);
    expect(selectCases(limits, ['cleanup', 'memory'])).toEqual(['memory', 'cleanup']);
    expect(selectCases(limits, ['memory', 'memory'])).toBeNull();
    expect(selectCases(limits, ['memory', 'stress'])).toBeNull();
    expect(caseRefusal(limits, ['memory'])).toBeNull();
  });

  test('refuse a subset of a kind that needs every case', () => {
    const formula = STUDY_KINDS.formula;
    expect(formula.completeCases).toBe(true);
    expect(selectCases(formula, [])).toEqual(['normal', 'slowdown-4x']);
    expect(selectCases(formula, ['slowdown-4x', 'normal'])).toEqual(['normal', 'slowdown-4x']);
    for (const one of ['normal', 'slowdown-4x']) {
      expect(caseRefusal(formula, [one])).toBe('cases-incomplete');
      expect(selectCases(formula, [one])).toBeNull();
    }
    expect(caseRefusal(formula, ['normal', 'normal'])).toBe('cases-unknown');
    expect(caseRefusal(formula, ['normal', 'stress'])).toBe('cases-unknown');
    expect('completeCases' in STUDY_KINDS.limits).toBe(false);
  });

  test('expect the exact kernel files of a slice', () => {
    expect(expectedSliceFiles(DESIGN_ENVELOPE.parent)).toEqual({
      'memory.max': '4294967296',
      'memory.swap.max': '0',
      'cpu.max': '400000 100000',
      'pids.max': '512',
    });
    expect(expectedSliceFiles(DESIGN_ENVELOPE.work)['cpu.max']).toBe('200000 100000');
  });
});

describe('the study configuration', () => {
  test('accepts what the launcher builds', () => {
    const r = checkStudyConfig(config());
    expect(r.ok).toBe(true);
  });

  test('refuses every changed or loosened part', () => {
    const tamper: [StudyConfigProblem, (c: Record<string, any>) => void][] = [
      ['malformed', (c) => (c.extra = 1)],
      ['malformed', (c) => delete c.limits],
      ['schema', (c) => (c.schema = 'server-study-config/2')],
      ['cases', (c) => (c.kind = 'formula')],
      ['kind', (c) => (c.kind = '__proto__')],
      ['cases', (c) => (c.cases = [])],
      ['cases', (c) => (c.cases = ['cleanup', 'memory'])],
      ['cases', (c) => (c.cases = ['stress'])],
      ['executor', (c) => (c.executor.seccompProfile = { path: '/x', sha256: 'z' })],
      ['executor', (c) => (c.executor.plugin = '/x.ts')],
      ['namespace', (c) => (c.executor.namespace = 'xisoabc123')],
      ['profile', (c) => (c.profile.id = 'other/1')],
      ['profile', (c) => (c.profile.sha256 = 'F'.repeat(64))],
      ['pins', (c) => (c.pins.node = 'v22.0.0')],
      ['pins', (c) => (c.pins.gateBundleSha256 = '9'.repeat(64))],
      ['pins', (c) => (c.pins.imageId = `sha256:${'5'.repeat(64)}`)],
      ['pins', (c) => delete c.pins.commit],
      ['envelope', (c) => (c.envelope.parent.files['memory.max'] = 'max')],
      ['envelope', (c) => (c.envelope.work.limits.tasks = 1000)],
      ['envelope', (c) => (c.envelope.work.unit = 'xstuother1-work.slice')],
      ['outputs', (c) => (c.outputs.results = '/tmp/results.json')],
      ['outputs', (c) => (c.outputs.store = `${WORK}/store.bin`)],
      ['outputs', (c) => (c.outputs.evidence = `${WORK}/../evidence.json`)],
      ['limits', (c) => (c.limits.evidenceBytes = 2 ** 30)],
      ['limits', (c) => (c.limits.timeoutMs = 1)],
    ];
    for (const [reason, change] of tamper) {
      const c = clone();
      change(c);
      expect(checkStudyConfig(c)).toEqual({ ok: false, reason });
    }
    for (const bad of [null, [], 'x', 1]) expect(checkStudyConfig(bad).ok).toBe(false);
  });

  test('reads only a bounded regular file', () => {
    const dir = mkdtempSync(join(tmpdir(), 'study-config-'));
    try {
      const file = join(dir, 'study-config.json');
      writeFileSync(file, JSON.stringify(config()));
      expect(readStudyConfig(file).ok).toBe(true);
      const link = join(dir, 'link.json');
      symlinkSync(file, link);
      expect(readStudyConfig(link)).toEqual({ ok: false, reason: 'unreadable' });
      expect(readStudyConfig(join(dir, 'absent.json'))).toEqual({
        ok: false,
        reason: 'unreadable',
      });
      const big = join(dir, 'big.json');
      writeFileSync(big, ' '.repeat(MAX_STUDY_CONFIG_BYTES + 1));
      expect(readStudyConfig(big)).toEqual({ ok: false, reason: 'unreadable' });
      const bad = join(dir, 'bad.json');
      writeFileSync(bad, '{');
      expect(readStudyConfig(bad)).toEqual({ ok: false, reason: 'malformed' });
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});

describe('study outputs', () => {
  const expected = { schema: limits.evidenceSchema, profile: config().profile, pins: PINS };
  test('evidence must quote the schema, the profile and every pin of the run', () => {
    expect(checkStudyEvidence({ ...expected, cases: [] }, expected)).toEqual({ ok: true });
    expect(checkStudyEvidence(null, expected)).toEqual({ ok: false, reason: 'malformed' });
    expect(checkStudyEvidence({ ...expected, schema: 'x' }, expected)).toEqual({
      ok: false,
      reason: 'schema',
    });
    expect(checkStudyEvidence({ ...expected, profile: null }, expected)).toEqual({
      ok: false,
      reason: 'profile',
    });
    for (const k of Object.keys(PINS) as (keyof StudyPins)[]) {
      const pins: Record<string, string> = { ...PINS };
      delete pins[k];
      expect(checkStudyEvidence({ ...expected, pins }, expected)).toEqual({
        ok: false,
        reason: 'pins',
      });
    }
  });

  test('results must be exactly the requested cases, in order, each passed', () => {
    const rows = (names: string[], fail = '') => names.map((c) => ({ case: c, pass: c !== fail }));
    expect(checkStudyResults(rows(['memory', 'cleanup']), ['memory', 'cleanup'])).toMatchObject({
      ok: true,
    });
    expect(
      checkStudyResults(rows(['memory', 'cleanup'], 'cleanup'), ['memory', 'cleanup'])
    ).toMatchObject({
      ok: false,
      reason: 'case-failed',
      passed: 1,
    });
    for (const names of [['cleanup', 'memory'], ['memory'], ['memory', 'cleanup', 'cpu'], []])
      expect(checkStudyResults(rows(names), ['memory', 'cleanup']).reason).toBe('cases-mismatch');
  });
});
