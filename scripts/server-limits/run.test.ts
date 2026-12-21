// The orchestrator decision (server-workbook-calculation task 1.4). Arguments are strict, pure
// mode never claims acceptance, and accept mode needs complete evidence. The report builder is
// pure, so these tests start no run, no git command and no process.
import { describe, expect, test } from 'bun:test';
import { CASE_IDS } from './cases';
import { checkEvidence } from './evidence';
import { context, validEvidence } from './fixtures';
import { buildReport, parseRunArgs } from './run';
import type { SyntheticResult } from './synthetic';

const synthetic: SyntheticResult[] = CASE_IDS.map((id) => ({
  id,
  pass: true,
  checks: [{ name: 'x', pass: true }],
}));
const controls = CASE_IDS.map((id) => ({ id, detected: true }));

describe('arguments', () => {
  test('accepted forms', () => {
    expect(parseRunArgs([])).toEqual({ ok: true, value: { mode: 'pure' } });
    expect(parseRunArgs(['--mode', 'pure'])).toEqual({ ok: true, value: { mode: 'pure' } });
    const accept = [
      '--mode',
      'accept',
      '--evidence',
      'e.json',
      '--probe-report',
      'a',
      '--probe-report',
      'b',
      '--probe-report',
      'c',
    ];
    expect(parseRunArgs(accept)).toEqual({
      ok: true,
      value: { mode: 'accept', evidence: 'e.json', probeReports: ['a', 'b', 'c'] },
    });
  });

  test('refused forms', () => {
    for (const argv of [
      ['--mode'],
      ['--mode', 'all'],
      ['--mode', 'pure', '--mode', 'pure'],
      ['--mode', 'pure', '--evidence', 'e.json'],
      ['--mode', 'accept'],
      ['--mode', 'accept', '--evidence', 'e.json', '--probe-report', 'a'],
      ['--mode', 'accept', '--evidence', '--probe-report'],
      ['--mode', 'pure', '--skip', 'memory'],
      [
        '--mode',
        'accept',
        '--evidence',
        'e',
        '--probe-report',
        'a',
        '--probe-report',
        'b',
        '--probe-report',
        'c',
        '--probe-report',
        'd',
      ],
    ]) {
      expect(parseRunArgs(argv)).toEqual({ ok: false });
    }
  });
});

describe('decision', () => {
  test('pure mode passes on synthetic results but never accepts', () => {
    const r = buildReport('pure', synthetic, controls, null);
    expect(r.pass).toBe(true);
    expect(r.accepted).toBe(false);
    expect(r.live).toEqual({ status: 'absent', gaps: [{ code: 'live-evidence-absent' }] });
  });

  test('a failed scenario, a missing scenario or an undetected control fails', () => {
    const failed = synthetic.map((s, i) => (i === 0 ? { ...s, pass: false } : s));
    expect(buildReport('pure', failed, controls, null).pass).toBe(false);
    expect(buildReport('pure', synthetic.slice(1), controls, null).pass).toBe(false);
    const blind = controls.map((c, i) => (i === 3 ? { ...c, detected: false } : c));
    const r = buildReport('pure', synthetic, blind, null);
    expect(r.pass).toBe(false);
    expect(r.live.gaps).toContainEqual({ code: 'synthetic-failed', field: 'controls' });
  });

  test('accept mode needs accepted evidence and the synthetic results', () => {
    const live = checkEvidence(validEvidence(), context());
    const r = buildReport('accept', synthetic, controls, live);
    expect(r).toMatchObject({ accepted: true, pass: true, live: { status: 'accepted', gaps: [] } });
    const failed = synthetic.map((s, i) => (i === 2 ? { ...s, pass: false } : s));
    expect(buildReport('accept', failed, controls, live).pass).toBe(false);
    const gap = checkEvidence(validEvidence(), context({ treeDirty: true }));
    expect(buildReport('accept', synthetic, controls, gap)).toMatchObject({
      accepted: false,
      pass: false,
      live: { status: 'gap' },
    });
    expect(buildReport('accept', synthetic, controls, null).pass).toBe(false);
  });
});
