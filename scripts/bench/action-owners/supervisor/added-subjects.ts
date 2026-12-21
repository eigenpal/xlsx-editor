// The subjects that the supervisor owner added after its first list: the upload deadline, the
// input source, the command sink copy and the host gate answers. They live here, apart from
// `subjects.ts`, so the harness files of the first families keep their bytes, and the input
// digests of their records stay the same. `ALL_SUBJECTS` is the first list, then these, in order:
// an index into it names the same subject as an index into `FIXED_SUBJECTS` for the first ones.
//
// `allSubjectProblems` compares both lists with the inventory. It also takes the sites of the
// supervisor folder that the workbook read owner checks end to end (`CHECKED_BY_READS`): this owner
// must not name them, and a site that the read owner stops naming is uncovered here again.
import type { Inventory } from '../../action-inventory/index.ts';
import { subjectsOf } from '../../action-inventory/index.ts';
import {
  FIXED_SUBJECTS as READ_SUBJECTS,
  HOST_GATE,
  OPEN_LISTEN,
} from '../workbook-read/subjects.ts';
import { FIXED_SUBJECTS, inScope, type FixedSubject, type SubjectProblem } from './subjects.ts';

const SUP = 'packages/server/src/supervisor';
const ACTIVE = ['active'] as const;

export const UPLOAD_DISPOSE = 'lifecycle:server/UploadDeadline:dispose>UploadDeadline.dispose';
export const UPLOAD_LISTENER = `consumer:${SUP}/workbook-io.ts#UploadDeadline.constructor:adapter.addEventListener:1`;
/** The host iterator factory, called on the source object (`openSource`). */
export const OPEN_SOURCE = `dynamic:${SUP}/workbook-io.ts#openSource:reflective-call:1`;
/** The host iterator's `next` and `return`, called on the iterator (`openSource`). */
export const OPEN_SOURCE_NEXT = `dynamic:${SUP}/workbook-io.ts#openSource:reflective-call:2`;
export const OPEN_SOURCE_RETURN = `dynamic:${SUP}/workbook-io.ts#openSource:reflective-call:3`;
/** A command sink's methods, read once and called on the sink (`snapshotSink`). */
export const COMMAND_SINK = `dynamic:${SUP}/wiring.ts#snapshotSink:reflective-call:1`;
/** The promise and thenable answers of a host gate (`gateAllows`), observed on the answer. */
export const GATE_PROMISE = `dynamic:${SUP}/wiring.ts#gateAllows:reflective-call:2`;
export const GATE_THENABLE = `dynamic:${SUP}/wiring.ts#gateAllows:reflective-call:3`;

/**
 * Sites in the supervisor folder that the workbook read owner checks end to end: only the read
 * facade gives an open a signal and a host gate. They are named once, there.
 */
export const CHECKED_BY_READS: readonly string[] = [OPEN_LISTEN, HOST_GATE];

export const ADDED_SUBJECTS: readonly FixedSubject[] = [
  {
    id: UPLOAD_DISPOSE,
    kind: 'route',
    adapters: ['core'],
    states: ['active', 'disposed'],
  },
  {
    id: UPLOAD_LISTENER,
    kind: 'consumer',
    adapters: ['server'],
    states: ['active', 'inactive', 'reopened', 'disposed'],
  },
  { id: OPEN_SOURCE, kind: 'dynamic', adapters: ['server'], states: ACTIVE },
  { id: OPEN_SOURCE_NEXT, kind: 'dynamic', adapters: ['server'], states: ACTIVE },
  { id: OPEN_SOURCE_RETURN, kind: 'dynamic', adapters: ['server'], states: ACTIVE },
  { id: COMMAND_SINK, kind: 'dynamic', adapters: ['server'], states: ACTIVE },
  { id: GATE_PROMISE, kind: 'dynamic', adapters: ['server'], states: ACTIVE },
  { id: GATE_THENABLE, kind: 'dynamic', adapters: ['server'], states: ACTIVE },
];

/** The first list, then the added subjects. */
export const ALL_SUBJECTS: readonly FixedSubject[] = [...FIXED_SUBJECTS, ...ADDED_SUBJECTS];

export interface AddedSubjectProblem {
  /**
   * A constant problem code: the codes of `SubjectProblem`, and two more. `duplicate`: this owner
   * names a site of `CHECKED_BY_READS`. `unclaimed`: a site of `CHECKED_BY_READS` that the read
   * owner does not name.
   */
  readonly code: SubjectProblem['code'] | 'duplicate' | 'unclaimed';
  /**
   * The index in `ALL_SUBJECTS` (in `CHECKED_BY_READS` for `duplicate` and `unclaimed`), or -1
   * for a subject that no list names.
   */
  readonly index: number;
}

const same = (a: readonly string[], b: readonly string[]) =>
  a.length === b.length && [...a].sort().every((v, i) => v === [...b].sort()[i]);

/**
 * Compares `ALL_SUBJECTS` with the inventory. Empty when they agree. `readSubjects`: the read
 * owner's list, which a test replaces to show a site that it stops naming.
 */
export function allSubjectProblems(
  head: Inventory,
  readSubjects: readonly { readonly id: string }[] = READ_SUBJECTS
): AddedSubjectProblem[] {
  const subjects = subjectsOf(head);
  const problems: AddedSubjectProblem[] = [];
  ALL_SUBJECTS.forEach((fixed, index) => {
    const s = subjects.get(fixed.id);
    if (!s) return problems.push({ code: 'missing', index });
    if (s.kind !== fixed.kind) problems.push({ code: 'kind', index });
    if (!same(s.adapters, fixed.adapters)) problems.push({ code: 'adapters', index });
    if (!same(s.states, fixed.states)) problems.push({ code: 'states', index });
  });
  const named = new Set(ALL_SUBJECTS.map((s) => s.id));
  const readNamed = new Set(readSubjects.map((s) => s.id));
  const claimed = new Set<string>();
  CHECKED_BY_READS.forEach((id, index) => {
    if (named.has(id)) problems.push({ code: 'duplicate', index });
    if (readNamed.has(id)) claimed.add(id);
    else problems.push({ code: 'unclaimed', index });
  });
  for (const s of subjects.values())
    if (inScope(s.owner) && !named.has(s.id) && !claimed.has(s.id))
      problems.push({ code: 'uncovered', index: -1 });
  return problems;
}
