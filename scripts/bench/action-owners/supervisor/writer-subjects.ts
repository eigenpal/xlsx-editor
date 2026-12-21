// The subjects of the supervisor folder that the writer added (server task 2.3): the abort
// listener of the write preparation. They live here, apart from `subjects.ts` and
// `added-subjects.ts`, so the harness files of the earlier families keep their bytes, and the
// input digests of their records stay the same. `SUPERVISOR_SUBJECTS` is `ALL_SUBJECTS`, then
// these, in order: an index into it names the same subject as an index into `ALL_SUBJECTS` for
// the first ones.
//
// `supervisorSubjectProblems` gives the problems of `allSubjectProblems` for the earlier lists,
// the problems of these subjects, and the uncovered sites of the scope against all lists.
import type { Inventory } from '../../action-inventory/index.ts';
import { subjectsOf } from '../../action-inventory/index.ts';
import { FIXED_SUBJECTS as READ_SUBJECTS } from '../workbook-read/subjects.ts';
import {
  ALL_SUBJECTS,
  CHECKED_BY_READS,
  allSubjectProblems,
  type AddedSubjectProblem,
} from './added-subjects.ts';
import { inScope, type FixedSubject } from './subjects.ts';

const SUP = 'packages/server/src/supervisor';

/** The abort listener of one write preparation (`prepareWrite`): it cancels the queued write. */
export const PREPARE_LISTENER = `consumer:${SUP}/writer-prepare.ts#prepareWrite:adapter.addEventListener:1`;

export const WRITER_SUBJECTS: readonly FixedSubject[] = [
  {
    id: PREPARE_LISTENER,
    kind: 'consumer',
    adapters: ['server'],
    states: ['active', 'inactive', 'reopened', 'disposed'],
  },
];

/** The earlier lists, then the writer subjects. */
export const SUPERVISOR_SUBJECTS: readonly FixedSubject[] = [...ALL_SUBJECTS, ...WRITER_SUBJECTS];

const same = (a: readonly string[], b: readonly string[]) =>
  a.length === b.length && [...a].sort().every((v, i) => v === [...b].sort()[i]);

/**
 * Compares `SUPERVISOR_SUBJECTS` with the inventory. Empty when they agree. An index names a
 * subject of `SUPERVISOR_SUBJECTS` (of `CHECKED_BY_READS` for `duplicate` and `unclaimed`).
 */
export function supervisorSubjectProblems(
  head: Inventory,
  readSubjects: readonly { readonly id: string }[] = READ_SUBJECTS
): AddedSubjectProblem[] {
  const problems = allSubjectProblems(head, readSubjects).filter((p) => p.code !== 'uncovered');
  const subjects = subjectsOf(head);
  WRITER_SUBJECTS.forEach((fixed, i) => {
    const index = ALL_SUBJECTS.length + i;
    const s = subjects.get(fixed.id);
    if (!s) return problems.push({ code: 'missing', index });
    if (s.kind !== fixed.kind) problems.push({ code: 'kind', index });
    if (!same(s.adapters, fixed.adapters)) problems.push({ code: 'adapters', index });
    if (!same(s.states, fixed.states)) problems.push({ code: 'states', index });
  });
  const named = new Set(SUPERVISOR_SUBJECTS.map((s) => s.id));
  const readNamed = new Set(readSubjects.map((s) => s.id));
  const claimed = new Set(CHECKED_BY_READS.filter((id) => readNamed.has(id)));
  WRITER_SUBJECTS.forEach((fixed) => {
    if (CHECKED_BY_READS.includes(fixed.id))
      problems.push({ code: 'duplicate', index: CHECKED_BY_READS.indexOf(fixed.id) });
  });
  for (const s of subjects.values())
    if (inScope(s.owner) && !named.has(s.id) && !claimed.has(s.id))
      problems.push({ code: 'uncovered', index: -1 });
  return problems;
}
