// The fixed subjects of the workbook read owner (server task 2.2): the consumer sites that the
// action inventory finds in `packages/server/src/workbook-access`, `workbook-source` and
// `workbook`. The list is written by hand. A subject that the inventory adds, removes or changes
// in kind, adapters or states fails the run, so source drift cannot pass silently.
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

const CONSUMER: readonly SubjectState[] = ['active', 'inactive', 'reopened', 'disposed'];
const READ: readonly SubjectState[] = ['active'];
const SRC = 'packages/server/src/workbook-source';
const site = (file: string, symbol: string, reader: string, n = 1) =>
  `consumer:${SRC}/${file}#${symbol}:store.${reader}:${n}`;

const ACCESS = 'consumer:packages/server/src/workbook-access';
export const SUBMIT_VIEW = `${ACCESS}/supervised-reads.ts#submitView:adapter.addEventListener:1`;
export const UPLOAD_GUARD = `${ACCESS}/upload.ts#guardUpload:adapter.addEventListener:1`;
/**
 * The activation listener of a supervised read open: `WorkbookSupervisor.open` follows the
 * facade's session signal through this site. It is declared in the supervisor folder, and only
 * the read facade gives an open a signal, so this owner checks it end to end.
 */
export const OPEN_LISTEN =
  'consumer:packages/server/src/supervisor/workbook-sessions.ts#LISTEN:adapter.addEventListener:1';
/**
 * The host gate call of the supervisor (`gateAllows`): the last check before a worker starts calls
 * each open's `checkExecution`, and the runner calls a view command's `checkExecution` right
 * before the operation begins, both through this one call. It is declared in the supervisor
 * folder, and only the read facade gives a gate, so this owner checks it end to end. The other
 * two calls of `gateAllows` observe a promise or a thenable that a gate returns: the supervisor
 * owner checks them.
 */
export const HOST_GATE =
  'dynamic:packages/server/src/supervisor/wiring.ts#gateAllows:reflective-call:1';
const DYNAMIC = 'dynamic:packages/server/src/workbook-access';
/** The host's upload factory, called on its own object (`parseOpen`). */
export const OPEN_FACTORY = `${DYNAMIC}/access.ts#parseOpen:reflective-call:1`;
/**
 * The backend's `ownerForgotten` and `isReleased`, each called on the backend
 * (`createWorkbookReadAccess`), in this source order.
 */
export const OWNER_FORGOTTEN = `${DYNAMIC}/access.ts#createWorkbookReadAccess:reflective-call:1`;
export const ACCESS_RELEASE = `${DYNAMIC}/access.ts#createWorkbookReadAccess:reflective-call:2`;
/** The host iterator's `return` and `next`, called on the iterator (`setUp`). */
export const UPLOAD_RETURN = `${DYNAMIC}/upload.ts#setUp:reflective-call:1`;
export const UPLOAD_NEXT = `${DYNAMIC}/upload.ts#setUp:reflective-call:2`;
/** The item of a string cell (`cellStringItem`). */
export const PAGE_STRINGS = site('read-pages.ts', 'readStoredPage', 'sharedStringItems', 1);
/** The first value read of a shared string item, kept for later cells of the item. */
export const PAGE_ITEM_VALUE = site('read-pages.ts', 'readStoredPage', 'sharedStringItems', 2);
/** The value read of any cell that names no shared string item. */
export const PAGE_VALUE = site('read-pages.ts', 'readStoredPage', 'sharedStringItems', 3);
export const SHEET_DATA = site('sheet-reader.ts', 'sheetData', 'sharedStringItems');
export const CELL_SOURCE = site('sheet-reader.ts', 'snapshotCellSource', 'sharedStringItems');
export const CAPTURE = site('snapshot.ts', 'capture', 'workbookIndex');
export const CAPTURE_STORE = site('snapshot.ts', 'captureSnapshot', 'workbookIndex');
export const OPEN_CHECK = site('snapshot.ts', 'openWorkbookSnapshot', 'workbookIndex', 1);
export const OPEN_CAPTURE = site('snapshot.ts', 'openWorkbookSnapshot', 'workbookIndex', 2);
export const SHEET_INDEX = site('snapshot.ts', 'sheetIndexOf', 'sheetIndex');
export const REPORT_STRINGS = site('snapshot.ts', 'reportIndex', 'sharedStringItems');
export const REPORT_BOOK = site('snapshot.ts', 'reportIndex', 'workbookIndex');
export const VALUE_OPAQUE = site('snapshot.ts', 'valueOpaque', 'sharedStringItems');

const server = (id: string, states: readonly SubjectState[]): FixedSubject => ({
  id,
  kind: 'consumer',
  adapters: ['server'],
  states,
});
const dynamic = (id: string): FixedSubject => ({
  id,
  kind: 'dynamic',
  adapters: ['server'],
  states: READ,
});

export const FIXED_SUBJECTS: readonly FixedSubject[] = [
  server(SUBMIT_VIEW, CONSUMER),
  server(OPEN_LISTEN, CONSUMER),
  server(UPLOAD_GUARD, CONSUMER),
  dynamic(HOST_GATE),
  dynamic(OPEN_FACTORY),
  dynamic(OWNER_FORGOTTEN),
  dynamic(ACCESS_RELEASE),
  dynamic(UPLOAD_RETURN),
  dynamic(UPLOAD_NEXT),
  server(PAGE_STRINGS, READ),
  server(PAGE_ITEM_VALUE, READ),
  server(PAGE_VALUE, READ),
  server(SHEET_DATA, READ),
  server(CELL_SOURCE, READ),
  server(CAPTURE, READ),
  server(CAPTURE_STORE, READ),
  server(OPEN_CHECK, READ),
  server(OPEN_CAPTURE, READ),
  server(SHEET_INDEX, READ),
  server(REPORT_STRINGS, READ),
  server(REPORT_BOOK, READ),
  server(VALUE_OPAQUE, READ),
];

/** The source folders of the scope. */
export const SCOPE_DIRS: readonly string[] = [
  'packages/server/src/workbook-access',
  'packages/server/src/workbook-source',
  'packages/server/src/workbook',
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
