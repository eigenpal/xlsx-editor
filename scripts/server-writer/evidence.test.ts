// The evidence check of the writer study, over fixed synthetic records only. Each fault control
// changes one value of a passing record and expects exactly the gap of that value, so a check
// that stops comparing a value fails here.
import { describe, expect, test } from 'bun:test';
import { TELEMETRY_KEYS } from '../server-calculation/telemetry';
import {
  CASE_IDS,
  CASE_PLAN,
  CASE_STEPS,
  COUNT_KEYS,
  OUTCOME_CODES,
  type WriterCaseId,
  expectedCounts,
} from './cases';
import {
  BOUNDARY_CASE,
  type Gap,
  boundaryPlanMatches,
  checkCase,
  checkWriterEvidence,
  evaluateWriterEvidence,
  reopenIndices,
} from './evidence';
import { writerStudyRecords } from './study-run';
import { PINS, goodBytes, goodEvidence, goodRecord } from './test-fixtures';

const codes = (gaps: readonly Gap[]) =>
  gaps.map((g) => (g.field ? `${g.code}:${g.field}` : g.code));
const json = (v: unknown) => JSON.parse(JSON.stringify(v));

describe('the writer evidence', () => {
  test('accepts every passing case, and the saved verdicts', () => {
    for (const id of CASE_IDS)
      expect({ id, gaps: checkCase(goodRecord(id)) }).toEqual({ id, gaps: [] });
    expect(checkWriterEvidence(json(goodEvidence()), PINS)).toEqual({ accepted: true, gaps: [] });
  });

  test('keeps the boundary plan of each case equal to its workbook case', () => {
    for (const id of CASE_IDS) expect(boundaryPlanMatches(id)).toBe(true);
    expect(new Set(Object.values(BOUNDARY_CASE))).toEqual(new Set(['stored-values', 'recover']));
  });

  test('refuses each count that is one more or one less', () => {
    // The bytes of the copies have three observers: the exercise, the facade and the reopened
    // worker. A change of the exercise count fails against the others.
    const byteGaps = (id: WriterCaseId, k: string): string[] => {
      const p = CASE_PLAN[id];
      if (k === 'copyBytes')
        return [
          'counts-mismatch:bytesDelivered',
          ...(p.saves === 0 ? ['copy-bytes:copyBytes'] : []),
          ...(p.reopens > 0 ? ['copy-bytes:reopenBytes'] : []),
        ];
      return [
        ...reopenIndices(id).map((i) => `reopen-work:${i}:compressedBytes`),
        'counts-mismatch:uploadBytes',
        'copy-bytes:reopenBytes',
      ];
    };
    for (const id of CASE_IDS) {
      const want = expectedCounts(id, goodBytes(id));
      for (const k of COUNT_KEYS) {
        for (const d of [1, -1]) {
          if (want[k] + d < 0) continue;
          const r = goodRecord(id);
          const changed = {
            ...r,
            exercise: { ...r.exercise!, counts: { ...want, [k]: want[k] + d } },
          };
          expect({ id, k, d, gaps: codes(checkCase(changed)) }).toEqual({
            id,
            k,
            d,
            gaps:
              k === 'copyBytes' || k === 'reopenBytes' ? byteGaps(id, k) : [`counts-mismatch:${k}`],
          });
        }
      }
    }
  });

  test('refuses a missing, an extra or a renamed count', () => {
    const r = goodRecord('edit-receipts');
    const { cells: _cells, ...missing } = expectedCounts('edit-receipts');
    expect(codes(checkCase({ ...r, exercise: { ...r.exercise!, counts: missing } }))).toEqual([
      'counts-invalid',
      'counts-mismatch:cells',
    ]);
    const extra = { ...expectedCounts('edit-receipts'), evaluated: 0 };
    expect(codes(checkCase({ ...r, exercise: { ...r.exercise!, counts: extra } }))).toEqual([
      'counts-invalid',
    ]);
  });

  test('refuses each event summary key that differs', () => {
    for (const id of CASE_IDS) {
      for (const k of TELEMETRY_KEYS) {
        const r = goodRecord(id);
        const changed = { ...r, telemetry: { ...r.telemetry, [k]: r.telemetry[k]! + 1 } };
        const got = codes(checkCase(changed));
        const loss = k === 'retired.lost' || k === 'retired.connection-closed';
        const want = [`telemetry-mismatch:${loss ? 'retired.loss' : k}`];
        if (k === 'workersReady') want.push('telemetry-mismatch:launches');
        expect({ id, k, got }).toEqual({ id, k, got: want });
      }
    }
  });

  test('names the step and the cause of a failed step', () => {
    for (const id of CASE_IDS) {
      const steps = CASE_STEPS[id];
      for (const cause of OUTCOME_CODES.filter((c) => c !== 'ok')) {
        const r = goodRecord(id);
        const failed = steps.map((step, i) => ({ step, outcome: i === 2 ? cause : 'ok' }));
        const got = codes(
          checkCase({ ...r, exercise: { ...r.exercise!, steps: failed, pass: false } })
        );
        expect(got).toEqual([`outcome-failed:${steps[2]}:${cause}`, 'exercise-failed']);
      }
    }
    // An unknown cause, a missing step and a step out of order fail the step list.
    const r = goodRecord('history');
    const steps = r.exercise!.steps;
    for (const changed of [
      steps.map((s, i) => (i === 1 ? { ...s, outcome: 'failed' } : s)),
      steps.slice(1),
      [steps[1]!, steps[0]!, ...steps.slice(2)],
    ])
      expect(codes(checkCase({ ...r, exercise: { ...r.exercise!, steps: changed } }))).toContain(
        'steps-mismatch'
      );
  });

  test('refuses an exercise of another case and a failed verdict', () => {
    const r = goodRecord('history');
    expect(codes(checkCase({ ...r, exercise: { ...r.exercise!, case: 'recover' } }))).toEqual([
      'steps-mismatch',
    ]);
    expect(codes(checkCase({ ...r, exercise: { ...r.exercise!, pass: false } }))).toEqual([
      'exercise-failed',
    ]);
    expect(codes(checkCase({ ...r, exercise: null }))).toEqual(['exercise-missing']);
  });

  test('keeps the boundary checks of the workbook study, under the writer case', () => {
    const id: WriterCaseId = 'edit-receipts';
    const r = goodRecord(id);
    const sample = { ...r.samples[1]!, memoryPeakBytes: null };
    const cases = [
      [{ samples: [r.samples[0]!, sample] }, ['sample-unread:1:before-close']],
      [{ samples: [r.samples[0]!] }, ['sample-steps']],
      [{ activationFaults: 1 }, ['activation-unpaired']],
      [{ fault: 'deadline' }, ['case-fault:deadline']],
      [{ fault: 'no such fault' }, ['case-fault:unknown']],
      [{ eventsDropped: 1 }, ['events-dropped']],
      [{ preflight: null }, ['preflight-failed']],
      [{ reap: 'failed' }, ['cleanup-failed']],
      [{ storeRemoved: false }, ['cleanup-failed']],
      [{ workerGroupsLeft: 1 }, ['cleanup-failed']],
      [{ supervisorClose: { ...r.supervisorClose!, residents: 1 } }, ['supervisor-unclean']],
      [{ activations: [{ ...r.activations[0]!, mode: 'recover' as const }] }, ['activation-modes']],
      [
        { activations: [{ ...r.activations[0]!, work: { ...r.activations[0]!.work, cells: 12 } }] },
        ['open-work-mismatch:0:cells'],
      ],
      [{ activations: [{ ...r.activations[0]!, views: 1 }] }, ['views-mismatch:0']],
      [{ launches: 2 }, ['launches-mismatch', 'telemetry-mismatch:launches']],
    ] as const;
    for (const [edit, want] of cases) {
      const got = checkCase({ ...r, ...edit } as typeof r);
      expect({ edit, got: codes(got) }).toEqual({ edit, got: [...want] });
      // Every gap names the writer case, never the workbook case of the boundary.
      expect(got.every((g) => g.case === id)).toBe(true);
    }
  });

  test('refuses a recover record without its recovery open', () => {
    const r = goodRecord('recover');
    const got = codes(checkCase({ ...r, activations: r.activations.slice(0, 1) }));
    expect(got).toEqual(['activation-modes']);
    expect(CASE_PLAN.recover.losses).toBe(1);
  });

  test('reads each record strictly and checks the file as a whole', () => {
    const valid = goodEvidence();
    const withCases = (cases: unknown[]) => {
      const v = { ...valid, cases };
      return { ...v, verdicts: evaluateWriterEvidence(v, PINS) };
    };
    const extra = withCases(valid.cases.map((c, i) => (i === 0 ? { ...c, note: 'x' } : c)));
    expect(codes(checkWriterEvidence(json(extra), PINS).gaps)).toEqual(['record-invalid:record']);
    const typed = withCases(valid.cases.map((c, i) => (i === 1 ? { ...c, launches: '1' } : c)));
    expect(codes(checkWriterEvidence(json(typed), PINS).gaps)).toEqual(['record-invalid:launches']);
    const swapped = withCases([valid.cases[1], valid.cases[0], ...valid.cases.slice(2)]);
    expect(codes(checkWriterEvidence(json(swapped), PINS).gaps)).toEqual(['case-order']);
    const short = withCases(valid.cases.slice(0, -1));
    expect(codes(checkWriterEvidence(json(short), PINS).gaps)).toEqual(['case-missing']);
    const twice = withCases([...valid.cases.slice(0, -1), valid.cases[0]]);
    expect(codes(checkWriterEvidence(json(twice), PINS).gaps)).toEqual([
      'case-unknown',
      'case-missing',
    ]);
    // A workbook case name is not a writer case.
    const foreign = withCases([
      { ...valid.cases[0], case: 'stored-values' },
      ...valid.cases.slice(1),
    ]);
    expect(codes(checkWriterEvidence(json(foreign), PINS).gaps)).toEqual([
      'case-unknown',
      'case-missing',
    ]);
    const long = withCases([...valid.cases, valid.cases[0]]);
    expect(codes(checkWriterEvidence(json(long), PINS).gaps)).toEqual(['schema-mismatch:cases']);
  });

  test('keeps the rows of an ordered subset and refuses it as incomplete', () => {
    const subsets: readonly (readonly WriterCaseId[])[] = [
      ['edit-receipts'],
      ['history'],
      ['recover'],
      ['edit-receipts', 'recover'],
      ['owner-refusal', 'revocation'],
    ];
    for (const ids of subsets) {
      const out = writerStudyRecords(
        goodEvidence(),
        ids,
        ids.map((id) => goodRecord(id))
      );
      const missing = CASE_IDS.filter((id) => !ids.includes(id));
      expect({ ids, gaps: out.evidence.verdicts.gaps }).toEqual({
        ids,
        gaps: missing.map((id) => ({ code: 'case-missing', case: id })),
      });
      expect(out.rows).toEqual(ids.map((id) => ({ case: id, pass: true })));
      expect(out.accepted).toBe(false);
    }
    // Out of catalog order: every row fails.
    const ids = ['history', 'edit-receipts'] as const;
    const out = writerStudyRecords(
      goodEvidence(),
      ids,
      ids.map((id) => goodRecord(id))
    );
    expect(codes(out.evidence.verdicts.gaps)).toContain('case-order');
    expect(out.rows.every((r) => !r.pass)).toBe(true);
    expect(out.accepted).toBe(false);
  });

  test('refuses another schema, profile, pins or saved verdict', () => {
    const valid = goodEvidence();
    expect(
      codes(checkWriterEvidence({ ...valid, schema: 'server-calculation-evidence/5' }, PINS).gaps)
    ).toContain('schema-mismatch');
    expect(
      codes(
        checkWriterEvidence({ ...valid, profile: { id: 'x', sha256: valid.profile.sha256 } }, PINS)
          .gaps
      )
    ).toContain('profile-mismatch');
    expect(codes(checkWriterEvidence(valid, { ...PINS, node: 'v24.0.0' }).gaps)).toContain(
      'pins-mismatch'
    );
    expect(codes(checkWriterEvidence({ ...valid, extra: 1 }, PINS).gaps)).toContain(
      'schema-mismatch:top'
    );
    const saved = { ...valid, verdicts: { accepted: true, gaps: [{ code: 'case-order' }] } };
    expect(codes(checkWriterEvidence(saved, PINS).gaps)).toEqual(['verdict-mismatch:verdicts']);
    const { verdicts: _v, ...unsaved } = valid;
    expect(codes(checkWriterEvidence(unsaved, PINS).gaps)).toEqual(['verdict-mismatch:verdicts']);
  });
});
