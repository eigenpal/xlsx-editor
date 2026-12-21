// The fixed subjects of the workbook save owner (server task 2.4; design section 5 of the change
// `server-workbook-calculation`): the cached results write of core, the touched part check of the
// save-copy store, the save copy and its result mapping of the server, and the disposal of the
// result ledger. The list is written by hand. A subject that the inventory adds, removes or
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

const CORE = 'consumer:packages/core/src/store/store';
const SERVER = 'consumer:packages/server/src/workbook-save';

/** The workbook index read of the write: the main part, the sheets and the workbook proof. */
export const APPLY_BOOK = `${CORE}/cached-results.ts#applyCachedResults:store.workbookIndex:1`;
/** The sheet index read of each named sheet, through `sheetWithResults` and `sheetPart`. */
export const APPLY_SHEETS = `${CORE}/cached-results.ts#applyCachedResults:store.sheetIndex:1`;
/** The sheet index read of one named sheet: its cells and, for a current sheet, its proof. */
export const SHEET_CELLS = `${CORE}/cached-results.ts#sheetWithResults:store.sheetIndex:1`;
/** The sheet index read of the pinned worksheet part of a named sheet, before its cells. */
export const SHEET_PART = `${CORE}/cached-results.ts#sheetPart:store.sheetIndex:1`;
/** The touched part check of a cached results write that changed the package. */
export const WRITE_PARTS = `${CORE}/document-store.ts#WorkbookDocumentStore.#writeCachedResults:store.touchedPartViolation:1`;
/** The workbook index read of the result mapping: the sheets of the pinned package. */
export const RESULTS_OF = `${SERVER}/cached-results-of.ts#cachedResultsOf:store.workbookIndex:1`;
/**
 * The workbook index read of the save copy that finds the `x:calcPr` of the pinned package
 * (`calc-properties.ts`), before the result mapping.
 */
export const SAVE_COPY = `${SERVER}/save-copy.ts#saveWorkbookCopy:store.workbookIndex:1`;
/** The workbook index read of the serialization of a save copy with a cache write. */
export const SAVE_SERIALIZE = `${SERVER}/save-copy.ts#saveWorkbookCopy:store.workbookIndex:2`;
const SUP = 'consumer:packages/server/src/supervisor';
const ACCESS = 'consumer:packages/server/src/workbook-access';
/** The abort listener of `SaveCoordinator.#acquire` while a save waits for the save slot. */
export const CO_ACQUIRE = `${SUP}/save-coordinator.ts#SaveCoordinator.#acquire:adapter.addEventListener:1`;
/** The abort listener of `saveOperation` while the worker job of a save runs. */
export const SAVE_OP = `${SUP}/save-operation.ts#saveOperation:adapter.addEventListener:1`;
/** The abort listener of the supervisor `deliverCopy` while a copy waits in the save slot. */
export const SAVE_DELIVERY = `${SUP}/save-delivery.ts#deliverCopy:adapter.addEventListener:1`;
/** The abort listener of the facade save path on the session signal (a close). */
export const PATH_SESSION = `${ACCESS}/saves.ts#createSavePath:adapter.addEventListener:1`;
/** The abort listener of the facade save path on the host signal of the save. */
export const PATH_SIGNAL = `${ACCESS}/saves.ts#createSavePath:adapter.addEventListener:2`;
/** The abort listener of the facade copy delivery on the session signal (a close). */
export const COPY_SESSION = `${ACCESS}/delivered-copy.ts#deliverCopy:adapter.addEventListener:1`;
/** The abort listener of the facade copy delivery on the host signal of the save. */
export const COPY_SIGNAL = `${ACCESS}/delivered-copy.ts#deliverCopy:adapter.addEventListener:2`;

/** The disposal of a result ledger. */
export const LEDGER_DISPOSE = 'lifecycle:server/makeLedger:dispose@object>inline';

const ACTIVE: readonly SubjectState[] = ['active'];
/** The states of an abort listener, as the inventory gives them. */
const LISTENER: readonly SubjectState[] = ['active', 'inactive', 'reopened', 'disposed'];

/** The abort listeners of a supervised save: the supervisor and the access facade. */
export const SAVE_PATH_SUBJECTS: readonly FixedSubject[] = [
  CO_ACQUIRE,
  SAVE_OP,
  SAVE_DELIVERY,
  PATH_SESSION,
  PATH_SIGNAL,
  COPY_SESSION,
  COPY_SIGNAL,
].map((id) =>
  Object.freeze({ id, kind: 'consumer' as const, adapters: ['server'] as const, states: LISTENER })
);

const SAVE_PATH_IDS: ReadonlySet<string> = new Set(SAVE_PATH_SUBJECTS.map((s) => s.id));

/**
 * The inventory without the abort listeners of a supervised save, which this owner checks. The
 * supervisor and workbook read owners test their uncovered sites on it, so each listener has one
 * owner. Every other subject is kept as it is.
 */
export function withoutSavePath(head: Inventory): Inventory {
  return { ...head, consumers: head.consumers.filter((c) => !SAVE_PATH_IDS.has(c.id)) };
}

export const FIXED_SUBJECTS: readonly FixedSubject[] = [
  { id: APPLY_BOOK, kind: 'consumer', adapters: ['core'], states: ACTIVE },
  { id: APPLY_SHEETS, kind: 'consumer', adapters: ['core'], states: ACTIVE },
  { id: SHEET_CELLS, kind: 'consumer', adapters: ['core'], states: ACTIVE },
  { id: SHEET_PART, kind: 'consumer', adapters: ['core'], states: ACTIVE },
  { id: WRITE_PARTS, kind: 'consumer', adapters: ['core'], states: ACTIVE },
  { id: RESULTS_OF, kind: 'consumer', adapters: ['server'], states: ACTIVE },
  { id: SAVE_COPY, kind: 'consumer', adapters: ['server'], states: ACTIVE },
  { id: SAVE_SERIALIZE, kind: 'consumer', adapters: ['server'], states: ACTIVE },
  { id: LEDGER_DISPOSE, kind: 'route', adapters: ['core'], states: ['active', 'disposed'] },
  ...SAVE_PATH_SUBJECTS,
];

/** The sources of the scope: a subject declared in one of them must be in the list. */
export const SCOPE: readonly RegExp[] = [
  /^packages\/core\/src\/store\/store\/cached-results\.ts#/,
  /^packages\/core\/src\/store\/store\/document-store\.ts#WorkbookDocumentStore\.#writeCachedResults$/,
  /^packages\/server\/src\/workbook-save\//,
  /^packages\/server\/src\/workbook-results\//,
  /^packages\/server\/src\/supervisor\/save-(?:coordinator|delivery|operation)\.ts#/,
  /^packages\/server\/src\/workbook-access\/(?:delivered-copy|saves)\.ts#/,
];

/** True when the subject is declared in the scope. */
export const inScope = (owner: string): boolean => SCOPE.some((r) => r.test(owner));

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
