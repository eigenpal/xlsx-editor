// The package read of a load: it stops when the load is no longer wanted, and it gives the reason
// of a refused file as the failure of the editor. `readWorkbookForLoad` adds the workbook index
// and the opening sheet, which a load needs before it replaces the open workbook.

import { openLimitOf } from '../automation/open-diagnostics.ts';
import { readXlsxSteps, WorkbookDocumentStore, type XlsxPackage } from '../store/index.ts';
import { workbookIndex, type WorkbookIndex } from '../store/workbook/workbook-index.ts';
import { partNamesOf } from '../store/structure/blockers.ts';
import { editorSheets } from './editor-sheets.ts';
import { FormulaReplacements } from './formula-replacement.ts';
import { pivotNoticeFacts } from './pivot-feedback.ts';
import type { Opened } from './opened-workbook.ts';
import {
  openingSheet,
  type EditorFailure,
  type EditorSheet,
  type EditorSnapshot,
} from './editor-model.ts';
import { runStepsInSlices } from './sliced-steps.ts';

/** `steps`, which end with null at the first yield after `wanted` turns false. */
export function* whileWanted<T>(
  steps: Generator<void, T>,
  wanted: () => boolean
): Generator<void, T | null> {
  for (;;) {
    const next = steps.next();
    if (next.done) return next.value;
    if (!wanted()) {
      steps.return(null as T);
      return null;
    }
    yield;
  }
}

/** The result of {@link readForLoad}. */
export type LoadRead =
  | { readonly ok: true; readonly pkg: XlsxPackage }
  | { readonly ok: false; readonly failure: EditorFailure };

// The count of package reads, for the test that a picked file is read once.
let reads = 0;

/** How many package reads `readForLoad` has started. For tests. @internal */
export function loadReadCount(): number {
  return reads;
}

/** Reads `bytes` in short tasks. Null when `wanted` turned false during the read. */
export async function readForLoad(
  bytes: Uint8Array,
  host: Node | null,
  wanted: () => boolean
): Promise<LoadRead | null> {
  reads += 1;
  const read = await runStepsInSlices(whileWanted(readXlsxSteps(bytes), wanted), host);
  if (!read || !wanted()) return null;
  if (read.ok) return read;
  const limit = limitOf(read.error);
  // The name of a refused part goes into the detail, for logs.
  const detail = read.error.reason === 'xml' ? `xml: ${read.error.partName}` : read.error.reason;
  const part = read.error.reason === 'xml' ? { part: read.error.partName } : {};
  return { ok: false, failure: { code: 'package', detail, ...part, ...(limit ? { limit } : {}) } };
}

/** The result of {@link readWorkbookForLoad}. `first` is -1 when no worksheet can show. */
export type WorkbookRead =
  | {
      readonly ok: true;
      readonly pkg: XlsxPackage;
      readonly index: WorkbookIndex;
      readonly sheets: EditorSheet[];
      readonly first: number;
      /** What the editor keeps of the package as the session opened it. */
      readonly facts: Pick<Opened, 'openedParts' | 'openedPackage' | 'hasReports' | 'replacements'>;
    }
  | { readonly ok: false; readonly failure: EditorFailure };

/** The error of a picked file that the browser could not read, for `readWorkbookForLoad`. */
export function readError(cause: unknown): { readonly error: string } {
  return { error: String(cause) };
}

/**
 * {@link readForLoad}, then the workbook index, the sheets, and the opening sheet. A
 * `readError` in place of the bytes fails with the code `read`.
 */
export async function readWorkbookForLoad(
  bytes: Uint8Array | { readonly error: string },
  host: Node | null,
  wanted: () => boolean
): Promise<WorkbookRead | null> {
  if ('error' in bytes) return { ok: false, failure: { code: 'read', detail: bytes.error } };
  const read = await readForLoad(bytes, host, wanted);
  if (!read?.ok) return read;
  const index = workbookIndex(read.pkg);
  if (!index) return { ok: false, failure: { code: 'package', detail: 'no workbook part' } };
  const sheets = editorSheets(read.pkg, index);
  const first = openingSheet(sheets, index.activeTab);
  // The part names of the package (`partNamesOf`): a sheet that an add makes is not one. The
  // pivot table notice compares with the package, and reads no preview when it holds no report.
  const facts = {
    openedParts: partNamesOf(read.pkg),
    ...pivotNoticeFacts(read.pkg),
    replacements: new FormulaReplacements(),
  };
  return { ok: true, pkg: read.pkg, index, sheets, first, facts };
}

/**
 * One load that a caller of the picked-file load asked for. The load sets `store` to the document
 * store that it committed, and only then: a load that fails, that a later load replaced, or that
 * kept the open workbook leaves it null. So the caller never takes a workbook that was already
 * open, or that another load read, for its own, even from the same bytes. @internal
 */
export interface LoadRequest {
  store: WorkbookDocumentStore | null;
}

/** State that a failed pick keeps, and keyboard focus during File > Open.
 * The packaged picker omits the request. A file session supplies its own
 * request, and a direct load passes null. Both hosts manage their own focus. */
export class FileOpening {
  #settled: Partial<EditorSnapshot> | null = null;
  // One pick belongs to one surface. Do not retain a detached grid or
  // transfer focus to a replacement surface that never received the key.
  #restore: WeakSet<HTMLElement> | null = null;

  begin(request: LoadRequest | null | undefined, state: EditorSnapshot, grid?: HTMLElement) {
    const { status, failure } = state;
    if (status !== 'loading') this.#settled = { status, failure };
    this.#restore =
      request === undefined && grid && grid.contains(grid.ownerDocument.activeElement)
        ? new WeakSet([grid])
        : null;
    const keep = request === undefined ? { store: null } : request;
    return { keep, previous: this.#settled };
  }

  // A paint while the file loads can hide the grid and move focus to the
  // document body. The worksheet selection (x:selection, CT_Selection,
  // ECMA-376 Part 1, 18.3.1.78) is already in place. Only restore the
  // keyboard if no field or other editor has taken it in the meantime.
  needsFocus(grid: HTMLElement, state: EditorSnapshot) {
    if (!this.#restore || state.status !== 'ready') return false;
    const original = this.#restore.has(grid);
    this.#restore = null;
    const doc = grid.ownerDocument;
    return original && doc.activeElement === doc.body;
  }
}

/** What a load reads: bytes, or the read of a picked file. @internal */
export type LoadSource = Uint8Array | ArrayBuffer | Promise<Uint8Array>;

type PickedLoad = (
  bytes: Uint8Array | Promise<Uint8Array>,
  request?: LoadRequest
) => Promise<EditorSnapshot>;

// The load of a picked file of each editor: it keeps the open workbook when the file does not
// open (`openPickedWorkbook`). A registry, so that the public instance gets no member for it.
const pickedLoads = new WeakMap<object, PickedLoad>();

/** Register the picked-file load of `editor`. @internal */
export function registerPickedLoad(editor: object, load: PickedLoad): void {
  pickedLoads.set(editor, load);
}

/** The picked-file load of `editor`, if the engine made it. @internal */
export function pickedLoadOf(editor: object): PickedLoad | undefined {
  return pickedLoads.get(editor);
}

/**
 * The limit that `error` reports, with the names of DOCX Editor's `limit` field. The automation
 * host gives the same limit for a refused open.
 */
export const limitOf = openLimitOf;

/** The document store of a workbook that a load commits, recorded in its `request`. @internal */
export function openedStore(pkg: XlsxPackage, request: LoadRequest | null): WorkbookDocumentStore {
  const store = new WorkbookDocumentStore(pkg);
  if (request) request.store = store;
  return store;
}
