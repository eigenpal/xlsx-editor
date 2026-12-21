// The kind entry, the catalog and the bundles of the writer study (server-workbook-calculation
// task 2.3). Test-only. The bundles build in this process; nothing starts a process, a worker, a
// unit or a container.
import { afterAll, describe, expect, test } from 'bun:test';
import { existsSync, mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { buildStudyBundles } from '../server-isolation/build-bundles';
import { STUDY_KINDS, availableKind } from '../server-isolation/study-envelope';
import { PROFILE_ID, profileSha256 } from '../server-calculation/profile';
import {
  ACTIVATION_PLAN,
  CASE_IDS,
  CASE_PLAN,
  CASE_STEPS,
  COUNT_KEYS,
  OUTCOME_CODES,
  SAMPLE_PLAN,
  SAVE_CASES,
  STEP_CODE,
  expectedCounts,
} from './cases';
import { EVIDENCE_SCHEMA } from './evidence';
import { configRefused } from './study-run';

const root = join(import.meta.dir, '../..');
const base = mkdtempSync(join(tmpdir(), 'server-writer-bundle-'));
afterAll(() => rmSync(base, { recursive: true, force: true }));

describe('the writer kind and catalog', () => {
  test('agree with the study kind entry and keep the workbook profile', () => {
    const spec = STUDY_KINDS.writer;
    expect(availableKind('writer')).toBe(spec);
    expect(spec).toMatchObject({
      available: true,
      supervisor: 'scripts/server-writer/study.ts',
      payload: 'packages/server/src/supervisor/payload-writer.ts',
      profileModule: 'scripts/server-calculation/profile.ts',
      catalogModule: 'scripts/server-writer/cases.ts',
      profileId: PROFILE_ID,
      evidenceSchema: EVIDENCE_SCHEMA,
      testMeter: false,
    });
    expect([...spec.cases]).toEqual([...CASE_IDS]);
    expect('completeCases' in spec).toBe(false);
    expect(Object.isFrozen(spec) && Object.isFrozen(spec.cases)).toBe(true);
    for (const rel of [spec.supervisor, spec.payload, spec.profileModule, spec.catalogModule])
      expect(existsSync(join(root, rel))).toBe(true);
    // The same pinned profile as the workbook study: one operator pin serves both.
    expect(spec.profileId).toBe(STUDY_KINDS.workbook.profileId);
    expect(profileSha256()).toMatch(/^[0-9a-f]{64}$/);
  });

  test('name fixed step and outcome codes, from open and load to close', () => {
    for (const id of CASE_IDS) {
      const steps = CASE_STEPS[id];
      expect(steps.slice(0, 2)).toEqual(['open', 'load']);
      expect(steps.at(-1)).toBe('close');
      expect(new Set(steps).size).toBe(steps.length);
      expect(steps.every((s) => STEP_CODE.test(s))).toBe(true);
      expect(SAMPLE_PLAN[id].every(([s]) => STEP_CODE.test(s))).toBe(true);
      expect(steps.length).toBeLessThanOrEqual(16);
    }
    expect(OUTCOME_CODES.every((c) => STEP_CODE.test(c))).toBe(true);
    expect(new Set(COUNT_KEYS).size).toBe(COUNT_KEYS.length);
  });

  test('plan the work that each case exercises', () => {
    // The parent task list: an edit with its duplicate, a reused id, a stale base revision, an
    // atomic refusal, fresh and stale pages; undo and redo; owner and grant refusals; a
    // revocation; a recovery that answers the retry from the journal.
    expect(CASE_PLAN['edit-receipts']).toMatchObject({
      commits: 1,
      duplicates: 1,
      refusedAnswers: 3,
    });
    expect(CASE_PLAN.history.commits).toBe(3);
    expect(CASE_PLAN['owner-refusal']).toMatchObject({ commits: 0, writesRefused: 2 });
    expect(CASE_PLAN.revocation).toMatchObject({ writesRefused: 1, readsRefused: 1 });
    expect(CASE_PLAN.recover).toMatchObject({ losses: 1, duplicates: 1 });
    // Two unchanged copies and a reopen; a refused plain save, a refused unattended one, a stale
    // copy and a reopen; two stale copies around a retry and an undo, and an old revision.
    expect(CASE_PLAN['save-unchanged']).toMatchObject({
      saves: 2,
      saveGrantRefusals: 1,
      reopens: 1,
    });
    expect(CASE_PLAN['save-stale']).toMatchObject({
      saves: 1,
      saveRefusals: 1,
      savesEarlyRefused: 1,
      reopens: 1,
    });
    expect(CASE_PLAN['save-history']).toMatchObject({ saves: 2, savesEarlyRefused: 1, reopens: 0 });
    expect([...SAVE_CASES]).toEqual(CASE_IDS.filter((id) => CASE_PLAN[id].saves > 0));
    for (const id of CASE_IDS) {
      const c = expectedCounts(id);
      expect(c.evaluations).toBe(0);
      // One upload and one backend open in every session, the recovery too; a reopen is a
      // second session. Only a save case reopens.
      const sessions = 1 + CASE_PLAN[id].reopens;
      expect([c.backendOpens, c.uploadChunks]).toEqual([sessions, 2 * sessions]);
      expect(sessions === 1 || SAVE_CASES.includes(id)).toBe(true);
      // Only a save case saves; every delivered copy is read to its end and released.
      if (!SAVE_CASES.includes(id)) expect([c.saves, c.backendSaves]).toEqual([0, 0]);
      expect(c.copiesCompleted).toBe(c.copiesDelivered);
      expect(c.copiesReleased).toBe(c.copiesDelivered);
      expect(c.saves).toBe(c.backendSaves + c.savesRefused - CASE_PLAN[id].saveRefusals);
      expect(c.writesDelivered).toBe(c.committed + c.duplicates + c.answersRefused);
      expect(ACTIVATION_PLAN[id].reduce((n, a) => n + a.writes, 0)).toBe(c.writesDelivered);
      expect(ACTIVATION_PLAN[id].reduce((n, a) => n + a.views, 0)).toBe(c.pagesDelivered);
    }
  });

  test('refuse a configuration of another kind or profile before any case', () => {
    const config = {
      kind: 'writer',
      profile: { id: PROFILE_ID, sha256: profileSha256() },
      executor: {},
      cases: [...CASE_IDS],
      outputs: { evidence: join(base, 'none-e'), results: join(base, 'none-r') },
    } as never;
    const pins = () => true;
    expect(configRefused(config, pins)).toBe(false);
    const edit = (over: Record<string, unknown>) => ({ ...(config as object), ...over }) as never;
    for (const over of [
      { kind: 'workbook' },
      { profile: { id: 'server-writer/edit/1', sha256: profileSha256() } },
      { profile: { id: PROFILE_ID, sha256: '0'.repeat(64) } },
      { executor: { profile: {} } },
      { cases: ['stored-values'] },
      { outputs: { evidence: root, results: join(base, 'none-r') } },
    ])
      expect(configRefused(edit(over), pins)).toBe(true);
    expect(configRefused(config, () => false)).toBe(true);
  });

  test('build the gate, the writer payload and the study entry', async () => {
    const built = await buildStudyBundles(join(base, 'bundles'), 'writer');
    expect(Object.keys(built).sort()).toEqual(['gate', 'payload', 'study']);
    for (const b of Object.values(built)) expect(existsSync(b.file)).toBe(true);
  }, 120_000);
});
