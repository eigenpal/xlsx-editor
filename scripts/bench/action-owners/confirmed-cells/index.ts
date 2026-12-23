// The executed checks of the confirmed cells of a connected workbook
// (`packages/core/src/editor/confirmed-cells.ts`), for the action coverage
// (`scripts/bench/action-runner/coverage.ts`). Each case (`cases.ts`) reads a generated workbook
// through the package reader and the document store, asks the module one question, and observes
// the answer, every cell lookup and every row whose cells were read, on each sheet. So an answer
// from the wrong sheet or an old revision, and a walk of cells outside the range, fail.
//
// The sites are listed by hand. A site that the inventory lists in another way, and a new site of
// the module, is an error. An error names a check ID or a reader, never a path or a value.

import { createHash } from 'node:crypto';
import { isDeepStrictEqual } from 'node:util';
import {
  confirmedCells,
  type ConfirmedCells,
} from '../../../../packages/core/src/editor/confirmed-cells.ts';
import {
  cellKey,
  formatCellRef,
  keyAddress,
  parseCellRef,
  rangeBounds,
  readXlsx,
  sheetIndex,
  workbookIndex,
  WorkbookDocumentStore,
  xmlPartOf,
  type XlsxPackage,
} from '../../../../packages/core/src/store/index.ts';
import {
  parseEvidence,
  subjectsOf,
  type Inventory,
  type OutcomeEvidence,
} from '../../action-inventory/index.ts';
import { countLookups, countProperty } from '../connection-reads/case.ts';
import { bytes, CASES, type CellCase, type Outcome, type Question } from './cases.ts';

const MODULE = 'consumer:packages/core/src/editor/confirmed-cells.ts#';
const WORKBOOK = 'confirmedCells:store.workbookIndex:1';
/** The worksheet index that each question reads. */
const SHEET = {
  holds: 'confirmedCells:store.sheetIndex:1',
  filled: 'confirmedCells:store.sheetIndex:2',
} as const;
export const SITES: readonly string[] = [WORKBOOK, SHEET.holds, SHEET.filled].map(
  (s) => MODULE + s
);

/** The sites that a case reaches: a sheet that does not exist has no worksheet index. */
const sitesOf = (k: CellCase) => (k.known ? [WORKBOOK, SHEET[k.ask.kind]] : [WORKBOOK]);

/** The module, or a fault of a test in its place. */
export type Confirmed = (pkg: XlsxPackage) => ConfirmedCells;

/** Record the lookups and the rows that are read on each sheet, until the returned call. */
function watch(pkg: XlsxPackage, lookups: string[], rows: Set<string>): () => void {
  const undo: (() => void)[] = [];
  for (const { name, partName } of workbookIndex(pkg)!.sheets) {
    const { cells } = sheetIndex(xmlPartOf(pkg, partName)!);
    for (const entry of [...cells.values()])
      undo.push(countProperty(entry, 'el', () => rows.add(`${name}!${entry.row + 1}`)));
    const keys: number[] = [];
    const restore = countLookups(cells, keys);
    undo.push(() => {
      restore();
      for (const key of keys) lookups.push(`${name}!${formatCellRef(keyAddress(key))}`);
    });
  }
  return () => {
    for (const restore of undo) restore();
  };
}

function answer(confirmed: ConfirmedCells, ask: Question): (boolean | string)[] {
  if (ask.kind === 'filled')
    return Array.from(confirmed.filled(ask.sheet, rangeBounds(ask.ref)!), (key) =>
      formatCellRef(keyAddress(key))
    );
  return ask.cells.map(([ref, input]) => {
    const { row, col } = parseCellRef(ref)!;
    return confirmed.holds(ask.sheet, cellKey(row, col), input);
  });
}

/** Run one case. A throw is an incomplete run. */
export function observe(k: CellCase, run: Confirmed = confirmedCells): Outcome | null {
  try {
    const read = readXlsx(bytes);
    if (!read.ok) return null;
    const store = new WorkbookDocumentStore(read.pkg);
    if (k.edit && !store.transact(k.edit).ok) return null;
    const lookups: string[] = [];
    const rows = new Set<string>();
    const stop = watch(store.package, lookups, rows);
    let seen: (boolean | string)[];
    try {
      seen = answer(run(store.package), k.ask);
    } finally {
      stop();
    }
    return { answer: seen, lookups, rows: [...rows] };
  } catch {
    return null;
  }
}

const sha256 = (data: Uint8Array | string) => createHash('sha256').update(data).digest('hex');
const code = (o: Outcome | null) => `v-${sha256(JSON.stringify(o)).slice(0, 40)}`;

/** The checks of the module, bound to `head`. Every site is in core: `browser` adds nothing. */
export function runChecks(
  head: Inventory,
  browser: boolean,
  run?: Confirmed
): { records: OutcomeEvidence[]; errors: string[] } {
  void browser;
  const errors: string[] = [];
  const subjects = subjectsOf(head);
  for (const id of SITES) {
    const s = subjects.get(id);
    if (s?.kind !== 'consumer' || s.adapters.join() !== 'core' || s.states.join() !== 'active')
      errors.push(`confirmed-cells: ${id.slice(MODULE.length)} is not listed as expected`);
  }
  if (head.consumers.some((c) => c.id.startsWith(MODULE) && !SITES.includes(c.id)))
    errors.push('confirmed-cells: a site has no check');
  if (errors.length > 0) return { records: [], errors };
  const records: OutcomeEvidence[] = [];
  for (const k of CASES) {
    const seen = observe(k, run);
    if (!isDeepStrictEqual(seen, k.want)) errors.push(`${k.check}: another outcome`);
    for (const site of sitesOf(k))
      records.push({
        subject: { kind: 'consumer', id: MODULE + site },
        fingerprint: subjects.get(MODULE + site)!.fingerprint,
        check: k.check,
        adapter: 'core',
        state: 'active',
        inputDigest: sha256(`${sha256(bytes)}\0${JSON.stringify([k.check, k.edit ?? [], k.ask])}`),
        expected: code(k.want),
        actual: code(seen),
      });
  }
  const parsed = parseEvidence({ schema: 1, records });
  if (!parsed.ok) return { records: [], errors: errors.concat(parsed.errors) };
  return { records: parsed.records, errors };
}
