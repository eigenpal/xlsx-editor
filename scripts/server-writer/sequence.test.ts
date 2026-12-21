// The exact event sequence of each writer case (server-workbook-calculation task 2.3). Test-only.
// The real in-process stack runs each case; a hook changes the supervisor events before the
// study records them. Each change must refuse the case through its activation faults, and the
// study must refuse the evidence. No process, worker, unit or container starts.
import { describe, expect, test } from 'bun:test';
import { createHash } from 'node:crypto';
import type { SupervisorEvent } from '../../packages/server/src/supervisor/telemetry';
import { WORKBOOK_PROFILE } from '../server-calculation/profile';
import type { CaseParts } from '../server-calculation/study-run';
import { CASE_IDS, CASE_PLAN, OPERATION_PLAN, type WriterCaseId, expectedLaunches } from './cases';
import { checkCase, checkWriterEvidence } from './evidence';
import { expectedEvents, sequenceFaults } from './events';
import { COMMITTED_COMMANDS, COMMITTED_DIGESTS, exercise } from './exercise';
import type { WriterRig } from './exercise-types';
import { runWriterCase, writerStudyRecords } from './study-run';
import { PINS, goodEvidence, goodRecord, inProcessParts } from './test-fixtures';

const BOUNDS = { ...WORKBOOK_PROFILE, caseDeadlineMs: 20_000 };
type Raw = Record<string, unknown>;
type Send = (e: SupervisorEvent) => void;
/** Changes one recorded event stream: `send` passes an event on to the study. */
type Change = (e: Raw, send: (e: Raw) => void) => void;

function changed(id: WriterCaseId, change: Change): CaseParts {
  const parts = inProcessParts(id);
  return {
    ...parts,
    compose(hooks) {
      const record = hooks.onEvent as Send;
      return parts.compose({
        ...hooks,
        onEvent: (e) => change(e as unknown as Raw, (x) => record(x as unknown as SupervisorEvent)),
      });
    },
  };
}

/** Run one case through `change`, and give its faults and the verdict of a full evidence file. */
async function run(id: WriterCaseId, change: Change) {
  const recorded: Raw[] = [];
  const r = await runWriterCase(
    id,
    changed(id, (e, send) =>
      change(e, (x) => {
        recorded.push(x);
        send(x);
      })
    ),
    exercise,
    BOUNDS
  );
  const records = CASE_IDS.map((key) => (key === id ? r : goodRecord(key)));
  const out = writerStudyRecords(goodEvidence(), CASE_IDS, records);
  const checked = checkWriterEvidence(JSON.parse(JSON.stringify(out.evidence)), PINS);
  return { r, recorded, accepted: checked.accepted && out.accepted };
}

const pass: Change = (e, send) => send(e);

test('a final reading between prepare and confirm cannot prove completion', async () => {
  let rig: WriterRig | undefined;
  let early: ReturnType<WriterRig['sample']> | undefined;
  const parts = changed('revocation', (e, send) => {
    send(e);
    if (e.kind === 'job-ended' && rig) early = rig.sample('before-close');
  });
  const record = await runWriterCase(
    'revocation',
    parts,
    async (input) => {
      rig = input;
      return exercise({
        ...input,
        get events() {
          return input.events;
        },
        get residencyEvents() {
          return input.residencyEvents;
        },
        sample(step) {
          return step === 'before-close' && early ? early : input.sample(step);
        },
      });
    },
    BOUNDS
  );
  expect(early).toBeDefined();
  expect(record.activationFaults).toBeGreaterThan(0);
  expect(checkCase(record)).not.toEqual([]);
});

describe('the exact event sequence of each case', () => {
  test('matches the plan of each case in a real run', async () => {
    for (const id of CASE_IDS) {
      const { r, recorded, accepted } = await run(id, pass);
      expect({ id, faults: r.activationFaults, gaps: checkCase(r), accepted }).toEqual({
        id,
        faults: 0,
        gaps: [],
        accepted: true,
      });
      expect(sequenceFaults(id, recorded as unknown as SupervisorEvent[])).toBe(0);
      expect(recorded.map((e) => e.kind)).toEqual(expectedEvents(id).map((e) => e.kind));
    }
  }, 60_000);

  test('plans one confirm per commit, one open per launch and one job per page and write', () => {
    for (const id of CASE_IDS) {
      const p = CASE_PLAN[id];
      const events = expectedEvents(id);
      const began = (command: string) =>
        events.filter((e) => e.kind === 'operation-began' && e.command === command).length;
      expect(began('confirm')).toBe(p.commits);
      expect(began('write')).toBe(p.commits + p.duplicates + p.refusedAnswers);
      expect(began('view')).toBe(p.pages);
      expect(began('open')).toBe(expectedLaunches(id));
      expect(began('save')).toBe(p.saves + p.saveRefusals);
      expect(events.filter((e) => e.kind === 'job-ended').length).toBe(
        began('write') + began('view') + began('save')
      );
      expect(OPERATION_PLAN[id].filter((s) => s === 'loss').length).toBe(p.losses);
      expect(OPERATION_PLAN[id].filter((s) => s === 'reopen').length).toBe(p.reopens);
      // A reopen retires the worker of the first session at its close, and opens new.
      const opens = events.filter((e) => e.kind === 'workbook-opened').map((e) => e.mode);
      expect(opens.filter((m) => m === 'new').length).toBe(1 + p.reopens);
      expect(events.at(-1)).toMatchObject({ kind: 'worker-retired', causes: ['close'] });
    }
  });

  // The reviewer controls, and more: each must fail.
  const controls: readonly (readonly [string, WriterCaseId, () => Change])[] = [
    [
      'recovery without an attempt',
      'recover',
      () => (e, send) => !(e.kind === 'writer-attempt' && e.worker === null) && send(e),
    ],
    [
      'a refused job reported as executed',
      'recover',
      () => (e, send) => send(e.kind === 'writer-stopped' ? { ...e, job: 1 } : e),
    ],
    [
      'an undo attached to the edit',
      'history',
      () => (e, send) =>
        send(e.kind === 'journal-appended' && e.command === 'undo' ? { ...e, origin: 1 } : e),
    ],
    [
      'a repeated journal sequence',
      'history',
      () => (e, send) => send(e.kind === 'journal-appended' ? { ...e, sequence: 4 } : e),
    ],
    [
      'an answer of another job',
      'save-history',
      () => (e, send) => send(e.kind === 'writer-answered' ? { ...e, job: 0 } : e),
    ],
    [
      'an unlinked duplicate',
      'edit-receipts',
      () => (e, send) => send(e.answer === 'duplicate' ? { ...e, origin: null } : e),
    ],
    [
      'a different refusal',
      'edit-receipts',
      () => (e, send) => send(e.code === 'request-reused' ? { ...e, code: 'stale-revision' } : e),
    ],
    [
      'recovery of an old revision',
      'recover',
      () => (e, send) => send(e.kind === 'writer-replayed' ? { ...e, revision: 1 } : e),
    ],
    [
      'a new copy opened as the old writer',
      'save-unchanged',
      () => (e, send) => send(e.kind === 'workbook-opened' ? { ...e, writer: 1 } : e),
    ],
    [
      'a stale save marked current',
      'save-stale',
      () => (e, send) =>
        send(e.kind === 'save-ended' && e.outcome === 'saved' ? { ...e, caches: 'current' } : e),
    ],
    [
      'a missing delivery',
      'save-history',
      () => (e, send) => e.kind !== 'delivery-ended' && send(e),
    ],
    [
      'a partial delivery',
      'save-unchanged',
      () => (e, send) =>
        send(e.kind === 'delivery-ended' ? { ...e, bytes: (e.bytes as number) - 1 } : e),
    ],
    [
      'a held copy after delivery',
      'save-stale',
      () => (e, send) => send(e.kind === 'delivery-ended' ? { ...e, released: false } : e),
    ],
    ['confirm omitted', 'recover', () => (e, send) => e.command !== 'confirm' && send(e)],
    [
      'confirm moved to the recovered duplicate',
      'recover',
      () => {
        const saved: Raw[] = [];
        return (e, send) => {
          if (e.command === 'confirm') return void saved.push(e);
          send(e);
          if (e.kind === 'operation-ended' && e.command === 'write' && saved.length > 0)
            for (const x of saved) send({ ...x, atMs: e.atMs, worker: e.worker, op: 100 });
        };
      },
    ],
    [
      'confirm moved after a duplicate',
      'edit-receipts',
      () => {
        const saved: Raw[] = [];
        return (e, send) => {
          if (e.command === 'confirm') return void saved.push(e);
          send(e);
          if (e.kind === 'operation-ended' && e.command === 'write' && saved.length > 0)
            for (const x of saved.splice(0))
              send({ ...x, atMs: e.atMs, worker: e.worker, op: 100 });
        };
      },
    ],
    [
      'confirm reuses the write operation id',
      'recover',
      () => {
        let op = 0;
        return (e, send) => {
          if (e.command === 'write') op = e.op as number;
          send(e.command === 'confirm' ? { ...e, op } : e);
        };
      },
    ],
    [
      'confirm clock moves back',
      'recover',
      () => (e, send) => send(e.command === 'confirm' ? { ...e, atMs: 10 } : e),
    ],
    [
      'confirm ends after its worker retired',
      'recover',
      () => {
        let saved: Raw | null = null;
        return (e, send) => {
          if (e.command === 'confirm' && e.kind === 'operation-ended') return void (saved = e);
          send(e);
          if (e.kind === 'worker-retired' && saved !== null) {
            send({ ...saved, atMs: e.atMs });
            saved = null;
          }
        };
      },
    ],
    [
      'page served after the close retirement',
      'history',
      () => {
        // Hold the second page and its job end until after the last retirement.
        let pages = 0;
        let holding = false;
        const held: Raw[] = [];
        return (e, send) => {
          if (e.kind === 'operation-began' && e.command === 'view' && ++pages === 2) holding = true;
          if (holding) {
            held.push(e);
            if (e.kind === 'job-ended') holding = false;
            return;
          }
          send(e);
          if (e.kind === 'worker-retired') for (const x of held) send({ ...x, atMs: e.atMs });
        };
      },
    ],
    [
      'second open on the same worker id',
      'recover',
      () => {
        let first: unknown = null;
        return (e, send) => {
          if (first === null && typeof e.worker === 'number') first = e.worker;
          send(typeof e.worker === 'number' ? { ...e, worker: first } : e);
        };
      },
    ],
    [
      'client job number reused',
      'history',
      () => {
        // Every page, and its job end, takes the job number of the first write.
        let first: unknown = null;
        let page = false;
        return (e, send) => {
          if (first === null && e.command === 'write') first = e.job;
          if (e.command === 'view') page = true;
          const reuse = e.command === 'view' || (page && e.kind === 'job-ended');
          if (e.kind === 'job-ended') page = false;
          send(reuse ? { ...e, job: first } : e);
        };
      },
    ],
    [
      'job ended twice',
      'owner-refusal',
      () => (e, send) => {
        send(e);
        if (e.kind === 'job-ended') send(e);
      },
    ],
    [
      'extra preemption event',
      'revocation',
      () => (e, send) => {
        send(e);
        if (e.kind === 'worker-ready') send({ kind: 'preempted', atMs: e.atMs, worker: e.worker });
      },
    ],
    [
      'second attempt of a write',
      'edit-receipts',
      () => (e, send) => send(e.command === 'write' ? { ...e, attempt: 2 } : e),
    ],
    [
      'close retirement with a loss cause',
      'history',
      () => (e, send) => send(e.kind === 'worker-retired' ? { ...e, cause: 'lost' } : e),
    ],
    [
      'recovery open with the new mode',
      'recover',
      () => {
        let opens = 0;
        return (e, send) => {
          if (e.kind === 'workbook-opened') opens++;
          send(e.kind === 'workbook-opened' && opens === 2 ? { ...e, mode: 'new' } : e);
        };
      },
    ],
    [
      'job end that names another job',
      'history',
      () => (e, send) => send(e.kind === 'job-ended' ? { ...e, job: (e.job as number) + 100 } : e),
    ],
    [
      'job end at shutdown',
      'history',
      () => (e, send) => send(e.kind === 'job-ended' ? { ...e, shutdown: true } : e),
    ],
    [
      'job end with two contributors',
      'owner-refusal',
      () => (e, send) => send(e.kind === 'job-ended' ? { ...e, contributors: 2 } : e),
    ],
    [
      'job end of a cancelled job',
      'revocation',
      () => (e, send) => send(e.kind === 'job-ended' ? { ...e, cause: 'cancelled' } : e),
    ],
    [
      'write that ends cancelled',
      'edit-receipts',
      () => (e, send) =>
        send(
          e.kind === 'operation-ended' && e.command === 'write' ? { ...e, end: 'cancelled' } : e
        ),
    ],
    [
      'confirm with an empty reply',
      'history',
      () => (e, send) =>
        send(e.kind === 'operation-ended' && e.command === 'confirm' ? { ...e, replyBytes: 0 } : e),
    ],
    [
      'final retirement missing',
      'owner-refusal',
      () => (e, send) => e.kind !== 'worker-retired' && send(e),
    ],
    [
      'operation end that names another operation',
      'history',
      () => (e, send) =>
        send(
          e.kind === 'operation-ended' && e.command === 'view'
            ? { ...e, op: (e.op as number) + 1000 }
            : e
        ),
    ],
    [
      'operation end of another job',
      'edit-receipts',
      () => (e, send) =>
        send(
          e.kind === 'operation-ended' && e.command === 'write'
            ? { ...e, job: (e.job as number) + 100 }
            : e
        ),
    ],
    [
      'page that begins as a write',
      'owner-refusal',
      () => (e, send) =>
        send(e.kind === 'operation-began' && e.command === 'view' ? { ...e, command: 'write' } : e),
    ],
    [
      'ready event of another worker',
      'revocation',
      () => (e, send) =>
        send(e.kind === 'worker-ready' ? { ...e, worker: (e.worker as number) + 50 } : e),
    ],
  ];
  for (const [name, id, make] of controls)
    test(`refuses: ${name}`, async () => {
      const { r, recorded, accepted } = await run(id, make());
      expect(sequenceFaults(id, recorded as unknown as SupervisorEvent[])).toBeGreaterThan(0);
      expect(r.activationFaults).toBeGreaterThan(0);
      expect(checkCase(r).map((g) => g.code)).toContain('activation-unpaired');
      expect(accepted).toBe(false);
    }, 30_000);
});

describe('the canonical command digests', () => {
  test('are the SHA-256 of the canonical text of each committed command', () => {
    for (const kind of ['edit', 'undo', 'redo'] as const)
      expect(createHash('sha256').update(COMMITTED_COMMANDS[kind]).digest('hex')).toBe(
        COMMITTED_DIGESTS[kind]
      );
    expect(new Set(Object.values(COMMITTED_DIGESTS)).size).toBe(3);
  });
});
