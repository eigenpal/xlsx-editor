// Evidence parts and their merge (server-workbook-calculation task 1.4). Every input is generated
// in `fixtures.ts`. The merge refuses each broken part with its own gap code, and a clean merge
// passes the full evidence check.
import { describe, expect, test } from 'bun:test';
import { checkEvidence, type JsonRead } from './evidence';
import {
  cleanReap,
  context,
  loweredPreflight,
  samplePreflight,
  studyReap,
  validPart,
} from './fixtures';
import { parseMergeArgs } from './merge';
import { type PartInput, mergeParts, partGaps, partPassed, resultRows } from './part';

type Rec = Record<string, unknown>;
const clean: JsonRead = { ok: true, value: studyReap() };
const input = (part: Rec, reap: JsonRead = clean): PartInput => ({
  part: { ok: true, value: part },
  reap,
});
const both = (): PartInput[] => [
  input(validPart('limits-producer')),
  input(validPart('failure-producer')),
];

function codes(inputs: PartInput[]): string[] {
  const r = mergeParts(inputs);
  return r.ok ? [] : r.gaps.map((g) => g.code);
}

describe('merge', () => {
  test('two valid parts make evidence that the full check accepts', () => {
    const r = mergeParts(both());
    if (!r.ok) throw new Error(JSON.stringify(r.gaps));
    expect(checkEvidence(r.evidence, context()).gaps).toEqual([]);
    expect(r.evidence.runs).toEqual([
      {
        owner: 'limits-producer',
        reapClean: true,
        supervisorReap: 'clean',
        preflight: samplePreflight(),
      },
      {
        owner: 'failure-producer',
        reapClean: true,
        supervisorReap: 'clean',
        preflight: loweredPreflight(),
      },
    ]);
  });

  test('one part alone is not complete evidence', () => {
    const r = mergeParts([input(validPart('limits-producer'))]);
    if (!r.ok) throw new Error('merge');
    const check = checkEvidence(r.evidence, context());
    expect(check.accepted).toBe(false);
    expect(check.gaps.map((g) => g.code)).toEqual(
      expect.arrayContaining(['case-missing', 'run-missing'])
    );
  });

  test('a part alone never passes the full check', () => {
    expect(checkEvidence(validPart('limits-producer'), context()).accepted).toBe(false);
  });

  test('unreadable, unknown, repeated or full documents are refused', () => {
    expect(codes([{ part: { ok: false, reason: 'too-large' }, reap: clean }])).toEqual([
      'part-unreadable',
    ]);
    expect(codes([input({ ...validPart('limits-producer'), owner: 'other' })])).toEqual([
      'part-owner',
    ]);
    expect(
      codes([input(validPart('limits-producer')), input(validPart('limits-producer'))])
    ).toEqual(['part-owner']);
    expect(codes([input({ ...validPart('limits-producer'), runs: [] })])).toEqual([
      'schema-mismatch',
    ]);
    expect(codes([])).toEqual(['part-unreadable']);
  });

  test('a case of another owner or a repeated case is refused', () => {
    const p = validPart('failure-producer');
    (p.cases as Rec[]).push({ ...(validPart('limits-producer').cases as Rec[])[0] });
    expect(codes([input(validPart('limits-producer')), input(p)])).toEqual(['part-case-owner']);
    const q = validPart('limits-producer');
    (q.cases as Rec[]).push({ ...(q.cases as Rec[])[0] });
    expect(codes([input(q)])).toEqual(['case-repeated']);
  });

  test('different pins or a pin that does not match its reading are refused', () => {
    const p = validPart('failure-producer');
    (p.pins as Rec).commit = 'f'.repeat(40);
    expect(codes([input(validPart('limits-producer')), input(p)])).toEqual(['part-conflict']);
    const q = validPart('failure-producer');
    (q.pinCheck as Rec).payloadBundleSha256 = 'mismatch';
    expect(codes([input(validPart('limits-producer')), input(q)])).toEqual(['pins-mismatch']);
    const r = validPart('limits-producer');
    delete r.pinCheck;
    expect(codes([input(r)]).every((c) => c === 'pins-mismatch')).toBe(true);
  });

  test('both reaps must be clean', () => {
    const dirty = codes([
      input(validPart('limits-producer'), { ok: true, value: { clean: false } }),
    ]);
    expect(dirty.length).toBeGreaterThan(1);
    expect(new Set(dirty)).toEqual(new Set(['reap-unclean']));
    expect(codes([input(validPart('limits-producer'), { ok: false, reason: 'missing' })])).toEqual([
      'reap-unclean',
    ]);
    expect(codes([input({ ...validPart('limits-producer'), supervisorReap: 'unclean' })])).toEqual([
      'reap-unclean',
    ]);
  });

  test('separate parts: each reap needs every clean field, never `clean` alone', () => {
    const split = (reap: unknown) =>
      codes(both().map((i) => ({ ...i, reap: { ok: true, value: reap } })));
    const fields = (reap: unknown) => {
      const r = mergeParts(both().map((i) => ({ ...i, reap: { ok: true as const, value: reap } })));
      return r.ok ? [] : r.gaps.map((g) => g.field);
    };
    // A clean main reap, alone or with its clean sibling, merges.
    for (const reap of [cleanReap(), studyReap()]) {
      const r = mergeParts(both().map((i) => ({ ...i, reap: { ok: true as const, value: reap } })));
      if (!r.ok) throw new Error(JSON.stringify(r.gaps));
      expect(checkEvidence(r.evidence, context()).gaps).toEqual([]);
    }
    expect(fields({ ...cleanReap(), cgroupGone: false, imageLeft: true })).toEqual([
      'limits-producer.reap.cgroupGone',
      'limits-producer.reap.imageLeft',
      'failure-producer.reap.cgroupGone',
      'failure-producer.reap.imageLeft',
    ]);
    expect(new Set(split({ clean: true }))).toEqual(new Set(['reap-unclean']));
    expect(split({ clean: true }).length).toBe(12);
    // Named siblings must be exactly `u`, clean in every field.
    expect(fields({ ...cleanReap(), siblings: { u: { clean: true } } })).toContain(
      'limits-producer.reap.u.cgroupGone'
    );
    expect(fields({ ...cleanReap(), siblings: {} })).toContain('limits-producer.reap.siblings');
    expect(fields({ ...cleanReap(), siblings: { u: cleanReap(), v: cleanReap() } })).toContain(
      'failure-producer.reap.siblings'
    );
  });

  test('the limits part needs the design preflight; another part may run lowered workers', () => {
    const p = validPart('limits-producer');
    delete p.preflight;
    expect(codes([input(p)])).toEqual(['preflight-missing']);
    const lowered: Rec = samplePreflight();
    lowered.worker = { ...(lowered.worker as Rec), memoryMax: String(256 * 1024 * 1024) };
    expect(codes([input({ ...validPart('limits-producer'), preflight: lowered })])).toEqual([
      'preflight-mismatch',
    ]);
    const r = mergeParts([
      input(validPart('limits-producer')),
      input({ ...validPart('failure-producer'), preflight: lowered }),
    ]);
    if (!r.ok) throw new Error(JSON.stringify(r.gaps));
    expect(checkEvidence(r.evidence, context()).gaps).toEqual([]);
  });

  test('a changed profile is refused', () => {
    expect(
      codes([input({ ...validPart('limits-producer'), profile: { id: 'x', sha256: 'y' } })])
    ).toEqual(['profile-mismatch']);
  });
});

describe('part verdicts', () => {
  test('a complete limits part passes, and rows follow the requested order', () => {
    const p = validPart('limits-producer');
    expect(partGaps(p)).toEqual([]);
    expect(partPassed(p)).toBe(true);
    expect(resultRows(p, ['refusal', 'queue', 'memory'])).toEqual([
      { case: 'refusal', pass: true },
      { case: 'queue', pass: true },
      { case: 'memory', pass: false },
    ]);
  });

  test('one failed case or a part gap fails every row', () => {
    const p = validPart('limits-producer');
    (p.cases as Rec[])[0].outcome = 'fail';
    expect(partPassed(p)).toBe(false);
    const q = validPart('limits-producer');
    q.supervisorReap = 'unclean';
    expect(resultRows(q, ['queue']).every((r) => !r.pass)).toBe(true);
  });
});

describe('merge arguments', () => {
  test('pairs of part and reap, then one output', () => {
    expect(parseMergeArgs(['--part', 'a', '--reap', 'b', '--out', 'c'])).toEqual({
      ok: true,
      mode: 'parts',
      parts: [{ part: 'a', reap: 'b' }],
      out: 'c',
    });
    for (const argv of [
      [],
      ['--part', 'a', '--out', 'c'],
      ['--part', 'a', '--reap', 'b'],
      ['--reap', 'b', '--part', 'a', '--out', 'c'],
      ['--part', 'a', '--reap', '--out', 'c'],
      ['--part', 'a', '--reap', 'b', '--out', 'c', '--out', 'd'],
    ]) {
      expect(parseMergeArgs(argv)).toEqual({ ok: false });
    }
  });
});
