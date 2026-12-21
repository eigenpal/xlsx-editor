// The production exercise of the writer study, run in process (server-workbook-calculation task
// 2.3). Test-only. The real exercise, supervisor of editable sessions, grant boundary
// (`attachWorkbookEdits`), admission, residency, journal, receipt window, transport, capsule and
// writer handlers run over the supervisor test executor double, which keeps every worker in this
// process. The input is the committed 3 KiB fixture. No process, worker, unit or container
// starts, and no signal is sent.
import { describe, expect, test } from 'bun:test';
import { statSync } from 'node:fs';
import { join } from 'node:path';
import { FIXTURE_OPEN_WORK } from '../server-calculation/cases';
import { PROFILE_ID, WORKBOOK_PROFILE, profileSha256 } from '../server-calculation/profile';
import { LOSS_CAUSES } from '../server-calculation/telemetry';
import {
  MAX_STUDY_EVIDENCE_BYTES,
  MAX_STUDY_RESULTS_BYTES,
} from '../server-isolation/study-envelope';
import {
  ACTIVATION_PLAN,
  CASE_IDS,
  CASE_PLAN,
  UPLOAD_BYTES,
  expectedCounts,
  expectedLaunches,
} from './cases';
import { type Gap, checkCase, checkWriterEvidence, reopenIndices } from './evidence';
import { expectedTelemetry } from './events';
import { INPUT_PATH, exercise } from './exercise';
import type { WriterExercise } from './exercise-types';
import { runWriterCase, writerStudyRecords } from './study-run';
import { PINS, inProcessParts } from './test-fixtures';

const root = join(import.meta.dir, '../..');
const codes = (gaps: readonly Gap[]) =>
  gaps.map((g) => (g.field ? `${g.code}:${g.field}` : g.code));
const BOUNDS = { ...WORKBOOK_PROFILE, caseDeadlineMs: 20_000 };
const header = { profile: { id: PROFILE_ID, sha256: profileSha256() }, pins: { ...PINS } };

describe('the writer exercise in process', () => {
  test('passes every case with the exact counts and event summary of its workload', async () => {
    expect(statSync(join(root, INPUT_PATH)).size).toBe(UPLOAD_BYTES);
    const records = [];
    for (const id of CASE_IDS) {
      const r = await runWriterCase(id, inProcessParts(id), exercise, BOUNDS);
      expect({ id, fault: r.fault, gaps: checkCase(r) }).toEqual({ id, fault: null, gaps: [] });
      // The bytes of the copies are those of the run. The other counts are exact.
      const counts = r.exercise!.counts;
      const bytes = { copyBytes: counts.copyBytes!, reopenBytes: counts.reopenBytes! };
      expect(counts).toEqual({ ...expectedCounts(id, bytes) });
      expect(bytes.copyBytes > 0).toBe(CASE_PLAN[id].saves > 0);
      expect(bytes.reopenBytes > 0).toBe(CASE_PLAN[id].reopens > 0);
      expect(r.exercise!.steps.every((s) => s.outcome === 'ok')).toBe(true);
      expect(r.launches).toBe(expectedLaunches(id));
      // One cold open; one recovery open after the loss, with the same work: the journal
      // replays over the checkpoint, and the input is never uploaded again.
      expect(r.activations.map((a) => [a.mode, a.views])).toEqual(
        ACTIVATION_PLAN[id].map((a) => [a.mode, a.views])
      );
      // A reopen reads the delivered copy: its bytes, every part and every cell of the input.
      const reopens = reopenIndices(id);
      r.activations.forEach((a, i) => {
        if (!reopens.includes(i)) expect({ ...a.work }).toEqual({ ...FIXTURE_OPEN_WORK });
        else
          expect([a.work.compressedBytes, a.work.entries, a.work.xmlParts, a.work.cells]).toEqual([
            bytes.reopenBytes,
            FIXTURE_OPEN_WORK.entries,
            FIXTURE_OPEN_WORK.xmlParts,
            FIXTURE_OPEN_WORK.cells,
          ]);
      });
      // The double retires a lost worker as `connection-closed`; production may say `lost`.
      const summary: Record<string, number> = { ...r.telemetry };
      summary[LOSS_CAUSES[1]] = 0;
      expect(summary).toEqual({ ...expectedTelemetry(id) });
      records.push(r);
    }
    const out = writerStudyRecords(header, CASE_IDS, records);
    expect(out.rows.every((row) => row.pass)).toBe(true);
    expect(out.accepted).toBe(true);
    // The written file reads back to the same verdict, within the bounds of the launcher.
    const bytes = Buffer.from(JSON.stringify(out.evidence));
    expect(bytes.byteLength).toBeLessThan(MAX_STUDY_EVIDENCE_BYTES / 8);
    expect(Buffer.from(JSON.stringify(out.rows)).byteLength).toBeLessThan(MAX_STUDY_RESULTS_BYTES);
    expect(checkWriterEvidence(JSON.parse(bytes.toString()), PINS)).toEqual({
      accepted: true,
      gaps: [],
    });
  }, 60_000);

  test('refuses a recover case whose worker is not lost', async () => {
    const r = await runWriterCase(
      'recover',
      inProcessParts('recover', { loss: false }),
      exercise,
      BOUNDS
    );
    const got = codes(checkCase(r));
    // The step names its cause: the executor launched no second worker.
    expect(got).toContain('outcome-failed:worker-lost:counter-mismatch');
    expect(got).toContain('exercise-failed');
    expect(got).toContain('launches-mismatch');
    expect(got).toContain('activation-modes');
    expect(got.some((g) => g.startsWith('telemetry-mismatch:'))).toBe(true);
  }, 60_000);

  test('refuses a loss in any case but recover', async () => {
    const lossy: WriterExercise = async (rig) => {
      const out = await exercise({
        ...rig,
        get events() {
          return rig.events;
        },
        get residencyEvents() {
          return rig.residencyEvents;
        },
        async sample(step) {
          // Try to lose the worker before the last reading.
          if (step === 'before-close') await rig.loseWorker().catch(() => undefined);
          return rig.sample(step);
        },
      });
      return out;
    };
    const r = await runWriterCase('history', inProcessParts('history'), lossy, BOUNDS);
    // The gate refused the loss: the case still passes, on one worker.
    expect({ fault: r.fault, gaps: checkCase(r) }).toEqual({ fault: null, gaps: [] });
    expect(r.launches).toBe(1);
  }, 60_000);

  test('refuses an exercise that reports a pass for the wrong case', async () => {
    // A misleading exercise: it runs the history workload under the edit-receipts name.
    const misleading: WriterExercise = async (rig) => {
      const out = await exercise({ ...rig, caseId: 'history' });
      return { ...out, case: rig.caseId };
    };
    const r = await runWriterCase(
      'edit-receipts',
      inProcessParts('edit-receipts'),
      misleading,
      BOUNDS
    );
    const got = codes(checkCase(r));
    expect(r.exercise!.pass).toBe(true);
    expect(got).toContain('steps-mismatch');
    expect(got.some((g) => g.startsWith('counts-mismatch:'))).toBe(true);
    expect(got.some((g) => g.startsWith('telemetry-mismatch:'))).toBe(true);
    // The worker served the history work, not the planned writes: the reading window fails.
    expect(got).toContain('activation-unpaired');
  }, 60_000);

  test('keeps only allowlisted step codes of a result', async () => {
    // A result with a step that a hostile exercise renamed becomes '' in the record.
    const renamed: WriterExercise = async (rig) => {
      const out = await exercise(rig);
      return { ...out, steps: out.steps.map((s, i) => (i === 0 ? { ...s, step: 'opened!' } : s)) };
    };
    const bad = await runWriterCase(
      'owner-refusal',
      inProcessParts('owner-refusal'),
      renamed,
      BOUNDS
    );
    expect(bad.exercise!.steps[0]!.step).toBe('');
    expect(codes(checkCase(bad))).toEqual(['steps-mismatch']);
  }, 60_000);

  test('ends with a fault code when the exercise throws or composes twice', async () => {
    const twice: WriterExercise = async (rig) => {
      rig.compose({});
      rig.compose({});
      return exercise(rig);
    };
    const r = await runWriterCase('history', inProcessParts('history'), twice, BOUNDS);
    expect(r.fault).toBe('exercise-threw');
    expect(r.exercise).toBeNull();
    expect(codes(checkCase(r))).toContain('case-fault:exercise-threw');
    expect(codes(checkCase(r))).toContain('exercise-missing');
    // The cleanup still ran.
    expect([r.reap, r.storeRemoved, r.workerGroupsLeft]).toEqual(['clean', true, 0]);
  }, 60_000);
});
