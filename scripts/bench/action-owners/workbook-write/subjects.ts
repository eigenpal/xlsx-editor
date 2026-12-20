// The fixed subjects of the workbook write owner (server task 2.3): the routes and consumer sites
// that the action inventory finds in `packages/server/src/workbook-writer`, `workbook-command` and
// `workbook-wire`. The list is written by hand. A subject that the inventory adds, removes or
// changes in kind, adapters or states fails the run, so source drift cannot pass silently.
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

const SRC = 'packages/server/src';

/** `ReceiptWindow.close`: the receipt window of a session after an unknown journal outcome. */
export const RECEIPT_CLOSE = 'lifecycle:server/ReceiptWindow:close>ReceiptWindow.close';
/** The worker teardown of the writer handlers (`close`, which drops the session as no fault). */
export const HANDLERS_CLOSE = 'lifecycle:server/createWriterHandlers:close@object>inline';
/** The private store subscription of a writer: it stages the change of a prepared command. */
export const WRITER_SUBSCRIBE = `consumer:${SRC}/workbook-writer/writer.ts#makeWriter:editor.subscribe:1`;
/** The snapshot capture of a committed revision (`captureSnapshot` in `commit`). */
export const WRITER_INDEX = `consumer:${SRC}/workbook-writer/writer.ts#makeWriter:store.workbookIndex:1`;

const LIFECYCLE: readonly SubjectState[] = ['active', 'disposed'];
const CONSUMER: readonly SubjectState[] = ['active', 'inactive', 'reopened', 'disposed'];

export const FIXED_SUBJECTS: readonly FixedSubject[] = [
  { id: RECEIPT_CLOSE, kind: 'route', adapters: ['core'], states: LIFECYCLE },
  { id: HANDLERS_CLOSE, kind: 'route', adapters: ['core'], states: LIFECYCLE },
  { id: WRITER_SUBSCRIBE, kind: 'consumer', adapters: ['server'], states: CONSUMER },
  { id: WRITER_INDEX, kind: 'consumer', adapters: ['server'], states: ['active'] },
];

/** The source folders of the scope. */
export const SCOPE_DIRS: readonly string[] = [
  `${SRC}/workbook-writer`,
  `${SRC}/workbook-command`,
  `${SRC}/workbook-wire`,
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
