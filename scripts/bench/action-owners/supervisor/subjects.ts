// The fixed subjects of the supervisor owner checks: the routes and consumer sites that the
// action inventory finds in `packages/server/src/supervisor`, `residency` and `admission`. The
// list is written by hand. A subject that the inventory adds, removes or changes in kind,
// adapters or states fails the run, so source drift cannot pass silently.
import type {
  Adapter,
  Inventory,
  SubjectKind,
  SubjectState,
} from '../../action-inventory/index.ts';
import { subjectsOf } from '../../action-inventory/index.ts';

export interface FixedSubject {
  readonly id: string;
  readonly kind: SubjectKind;
  readonly adapters: readonly Adapter[];
  readonly states: readonly SubjectState[];
}

const LIFECYCLE: readonly SubjectState[] = ['active', 'disposed'];
const CONSUMER: readonly SubjectState[] = ['active', 'inactive', 'reopened', 'disposed'];
const SUP = 'packages/server/src/supervisor';

export const CAPSULE_CLOSE = 'lifecycle:server/CapsuleState:close>CapsuleState.close';
export const SUPERVISOR_CLOSE =
  'lifecycle:server/WorkbookSupervisor:close>WorkbookSupervisor.close';
export const WORKER_LINK_CLOSE =
  'lifecycle:server/openWorkerLink:close@object>connection.value.close()';
export const STORE_DISPOSE = 'lifecycle:server/FileRegionStore:dispose>FileRegionStore.dispose';
export const CAPSULE_RUN = `consumer:${SUP}/capsule-payload.ts#capsuleRun:adapter.addEventListener:1`;
export const CAPSULE_EXEC = `consumer:${SUP}/capsule.ts#CapsuleState.#run:adapter.addEventListener:1`;
export const CAPSULE_OPERATION = `consumer:${SUP}/capsule.ts#CapsuleState.operation:adapter.addEventListener:1`;

export const FIXED_SUBJECTS: readonly FixedSubject[] = [
  { id: CAPSULE_CLOSE, kind: 'route', adapters: ['core'], states: LIFECYCLE },
  { id: SUPERVISOR_CLOSE, kind: 'route', adapters: ['core'], states: LIFECYCLE },
  { id: WORKER_LINK_CLOSE, kind: 'route', adapters: ['core'], states: LIFECYCLE },
  { id: STORE_DISPOSE, kind: 'route', adapters: ['core'], states: LIFECYCLE },
  { id: CAPSULE_RUN, kind: 'consumer', adapters: ['server'], states: CONSUMER },
  { id: CAPSULE_EXEC, kind: 'consumer', adapters: ['server'], states: CONSUMER },
  { id: CAPSULE_OPERATION, kind: 'consumer', adapters: ['server'], states: CONSUMER },
];

/** The source folders of the scope. */
export const SCOPE_DIRS: readonly string[] = [
  'packages/server/src/supervisor',
  'packages/server/src/residency',
  'packages/server/src/admission',
];

const IN_SCOPE = new RegExp(`^(?:${SCOPE_DIRS.map((d) => d.replaceAll('/', '\\/')).join('|')})\\/`);

/** True when the subject is declared in a folder of the scope. */
export function inScope(owner: string): boolean {
  return IN_SCOPE.test(owner);
}

export interface SubjectProblem {
  /** A constant problem code. */
  readonly code: 'missing' | 'kind' | 'adapters' | 'states' | 'uncovered';
  /** The index in `FIXED_SUBJECTS`, or -1 for a subject that the list does not name. */
  readonly index: number;
}

const same = (a: readonly string[], b: readonly string[]) =>
  a.length === b.length && [...a].sort().every((v, i) => v === [...b].sort()[i]);

/** Compares the fixed list with the inventory. Empty when they agree. */
export function subjectProblems(head: Inventory): SubjectProblem[] {
  const subjects = subjectsOf(head);
  const problems: SubjectProblem[] = [];
  FIXED_SUBJECTS.forEach((fixed, index) => {
    const s = subjects.get(fixed.id);
    if (!s) return problems.push({ code: 'missing', index });
    if (s.kind !== fixed.kind) problems.push({ code: 'kind', index });
    if (!same(s.adapters, fixed.adapters)) problems.push({ code: 'adapters', index });
    if (!same(s.states, fixed.states)) problems.push({ code: 'states', index });
  });
  const named = new Set(FIXED_SUBJECTS.map((s) => s.id));
  for (const s of subjects.values())
    if (inScope(s.owner) && !named.has(s.id)) problems.push({ code: 'uncovered', index: -1 });
  return problems;
}
