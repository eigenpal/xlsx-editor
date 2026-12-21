// Fault controls of the writer exercise (server-workbook-calculation task 2.3). Test-only. The
// real in-process stack runs each case, but a proxy changes one answer or one page of the
// composed supervisor before the grant boundary sees it. Each change must fail exactly the step
// that checks it, with its fixed cause, so an exercise check that stops comparing a value fails
// here. No process, worker, unit or container starts.
import { describe, expect, test } from 'bun:test';
import type { CommandSink } from '../../packages/server/src/supervisor/supervisor-types';
import type { WorkbookSupervisor } from '../../packages/server/src/supervisor/supervisor';
import type { WriteResult } from '../../packages/server/src/supervisor/writer-types';
import type { ViewPage } from '../../packages/server/src/workbook/protocol';
import { WORKBOOK_PROFILE } from '../server-calculation/profile';
import type { CaseParts } from '../server-calculation/study-run';
import type { WriterCaseId } from './cases';
import { checkCase } from './evidence';
import { COMMITTED_DIGESTS, exercise } from './exercise';
import { runWriterCase } from './study-run';
import { inProcessParts } from './test-fixtures';

const BOUNDS = { ...WORKBOOK_PROFILE, caseDeadlineMs: 20_000 };

interface Tamper {
  /** Change the `n`th write result (from 1). */
  readonly write?: (r: WriteResult, n: number) => WriteResult;
  /** Change the `n`th delivered page (from 1). */
  readonly view?: (p: ViewPage, n: number) => ViewPage;
}

/** The parts of a case whose composed supervisor passes through `tamper`. */
function tampered(id: WriterCaseId, tamper: Tamper): CaseParts {
  const parts = inProcessParts(id);
  return {
    ...parts,
    compose(hooks) {
      const made = parts.compose(hooks);
      if (!made.ok) return made;
      let writes = 0;
      let views = 0;
      const target = made.value;
      const proxy = new Proxy(target, {
        get(t, key) {
          if (key === 'write' && tamper.write) {
            const change = tamper.write;
            return async (input: Parameters<WorkbookSupervisor['write']>[0]) =>
              change(await t.write(input), ++writes);
          }
          if (key === 'submit' && tamper.view) {
            const change = tamper.view;
            return (input: Parameters<WorkbookSupervisor['submit']>[0]) => {
              const sink: CommandSink = input.sink;
              return t.submit({
                ...input,
                sink: { ...sink, view: (page: ViewPage) => sink.view?.(change(page, ++views)) },
              });
            };
          }
          const value = Reflect.get(t, key, t);
          return typeof value === 'function' ? value.bind(t) : value;
        },
      });
      return { ok: true, value: proxy };
    },
  };
}

/** Change the answer of a write result, keeping its summary. */
const answer =
  (at: number, edit: (a: Record<string, unknown>) => Record<string, unknown>) =>
  (r: WriteResult, n: number): WriteResult =>
    n === at && r.ok ? ({ ...r, answer: edit({ ...r.answer }) } as WriteResult) : r;
const receipt = (at: number, field: string, value: unknown) =>
  answer(at, (a) => ({ ...a, receipt: { ...(a.receipt as object), [field]: value } }));
/** Change one cell of a page. */
const cell =
  (at: number, row: number, col: number, edit: Record<string, unknown>) =>
  (p: ViewPage, n: number): ViewPage =>
    n === at && p.ok
      ? ({
          ...p,
          cells: p.cells.map((c) => (c.row === row && c.col === col ? { ...c, ...edit } : c)),
        } as ViewPage)
      : p;

// In `recover`, the first send of the retry finds no resident session: the answer is the
// third supervisor write. A receipt revision that the summary does not vouch for is `uncertain` at the grant boundary,
// before the exercise sees it: the step fails as `access-refused`.
const CASES: readonly (readonly [WriterCaseId, Tamper, string])[] = [
  ['edit-receipts', { write: receipt(1, 'contentDigest', 'f'.repeat(63)) }, 'edit:answer-mismatch'],
  // A digest of the right form that is not the digest of the canonical command.
  ['edit-receipts', { write: receipt(1, 'contentDigest', '0'.repeat(64)) }, 'edit:answer-mismatch'],
  ['recover', { write: receipt(1, 'contentDigest', '0'.repeat(64)) }, 'edit:answer-mismatch'],
  ['history', { write: receipt(1, 'contentDigest', '0'.repeat(64)) }, 'edit:answer-mismatch'],
  // The undo with the digest of the edit, and the redo with the digest of the undo.
  [
    'history',
    { write: receipt(2, 'contentDigest', COMMITTED_DIGESTS.edit) },
    'undo:answer-mismatch',
  ],
  [
    'history',
    { write: receipt(3, 'contentDigest', COMMITTED_DIGESTS.undo) },
    'redo:answer-mismatch',
  ],
  // Every receipt digest replaced: the first commit fails.
  [
    'history',
    { write: (r, n) => receipt(n, 'contentDigest', '0'.repeat(64))(r, n) },
    'edit:answer-mismatch',
  ],
  [
    'recover',
    { write: (r, n) => receipt(n, 'contentDigest', '0'.repeat(64))(r, n) },
    'edit:answer-mismatch',
  ],
  ['edit-receipts', { write: receipt(1, 'revision', 3) }, 'edit:access-refused'],
  [
    'edit-receipts',
    { write: answer(1, (a) => ({ ...a, change: { ...(a.change as object), cells: 2 } })) },
    'edit:answer-mismatch',
  ],
  [
    'edit-receipts',
    { write: answer(1, (a) => ({ ...a, selection: new Uint8Array(1) })) },
    'edit:answer-mismatch',
  ],
  [
    'edit-receipts',
    // The summary type allows no evaluation; a hostile worker reply could still claim one.
    {
      write: (r, n) =>
        n === 1 && r.ok
          ? ({ ...r, summary: { ...r.summary, evaluations: 1 } } as unknown as WriteResult)
          : r,
    },
    'edit:answer-mismatch',
  ],
  [
    'edit-receipts',
    { write: receipt(2, 'contentDigest', '0'.repeat(64)) },
    'duplicate:answer-mismatch',
  ],
  [
    'edit-receipts',
    { write: answer(3, (a) => ({ ...a, code: 'stale-revision' })) },
    'request-reused:answer-mismatch',
  ],
  [
    'edit-receipts',
    { write: answer(5, (a) => ({ ...a, storeCode: 'invalid-reference' })) },
    'atomic-refused:answer-mismatch',
  ],
  ['edit-receipts', { view: cell(1, 1, 3, { stale: false }) }, 'page-fresh:page-mismatch'],
  [
    'edit-receipts',
    { view: cell(1, 1, 3, { value: { kind: 'number', value: 20 } }) },
    'page-fresh:page-mismatch',
  ],
  [
    'edit-receipts',
    { view: cell(2, 1, 1, { value: { kind: 'number', value: 9 } }) },
    'page-unchanged:page-mismatch',
  ],
  [
    'history',
    { view: cell(1, 1, 1, { value: { kind: 'number', value: 4 } }) },
    'page-undo:page-mismatch',
  ],
  ['history', { write: receipt(3, 'kind', 'undo') }, 'redo:answer-mismatch'],
  ['owner-refusal', { view: cell(1, 2, 3, { stale: true }) }, 'page-unchanged:page-mismatch'],
  ['recover', { write: receipt(3, 'requestId', 2) }, 'retry:answer-mismatch'],
  [
    'recover',
    { view: cell(1, 1, 1, { value: { kind: 'number', value: 2 } }) },
    'page-recovered:page-mismatch',
  ],
];

describe('the writer exercise fault controls', () => {
  test('fail the step that checks each changed answer or page, with its cause', async () => {
    for (const [id, tamper, want] of CASES) {
      const r = await runWriterCase(id, tampered(id, tamper), exercise, BOUNDS);
      const failed = r.exercise?.steps.filter((s) => s.outcome !== 'ok') ?? [];
      const gaps = checkCase(r).map((g) => (g.field ? `${g.code}:${g.field}` : g.code));
      expect({ id, want, failed: failed.map((s) => `${s.step}:${s.outcome}`) }).toEqual({
        id,
        want,
        failed: [want],
      });
      expect(gaps).toContain(`outcome-failed:${want}`);
      expect(r.exercise!.pass).toBe(false);
      // The cleanup still ran after the failed step.
      expect([r.fault, r.reap, r.storeRemoved, r.workerGroupsLeft]).toEqual([
        null,
        'clean',
        true,
        0,
      ]);
    }
  }, 120_000);

  test('pass the same cases without a change', async () => {
    for (const id of ['edit-receipts', 'history'] as const) {
      const r = await runWriterCase(id, tampered(id, {}), exercise, BOUNDS);
      expect(checkCase(r)).toEqual([]);
    }
  }, 60_000);
});
