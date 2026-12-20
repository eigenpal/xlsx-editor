// The verdict of one worksheet in the structure check (`structureBlocker`), kept with every input
// that it read, so a later revision reuses it while those inputs are the same.
//
// A value edit replaces one worksheet part and keeps every other part by identity. Before this
// memo, each revision checked every worksheet again: the sheet index problems, the elements of
// the worksheet root, every row and cell of `x:sheetData` of each other sheet
// (`untypedCellMention`), and the linked drawing and control parts. That is work in proportion to
// the workbook for one changed cell (change `workbook-action-performance`, design, "Commit one
// scalar in a stable row").
//
// The verdict is a function of these inputs only, so a match proves the same answer:
// - the worksheet part, by identity (parts are immutable), for `sheetIndex(part).problems` and
//   every node that `sheetBlocker` reads in it;
// - the sheet name, which the refusal names, and whether the sheet is the edited one;
// - the edited sheet and the sheet names in tab order, which make the needles (`sheetMentions`);
// - the relationships of the part as `relationshipsOf` resolves them: type and target, which the
//   relationship rule and `linkingBlocker` read;
// - for another sheet, each linked part (`linkedPartOf`), by identity, and each part name that
//   the scan of the parts that it links to looked up (`drawing-links.ts`, `LinkedScans.reads`),
//   with the part that `partOf` finds for it, by identity, or none.
// A sheet with a different input is checked again in full. Nothing here changes the order of
// the sheets or of the rules: `structureBlocker` still returns the first refusal in tab order.
//
// The cache is a `WeakMap` on the part, so it holds no document state past the part, and it
// holds each linked part through a `WeakRef`. Each part keeps at most `VERDICTS_PER_PART`
// verdicts, one for each edited sheet that was asked about.
//
// The inputs of a linked part are one record (`LinkedRead`) for each distinct part in one check
// (`LinkedScans.records`). The verdicts of every sheet that links the part keep a reference to
// that record, and a check compares each record with the package once (`CheckNeedles.checked`).
// So the weak references and the comparisons are linear in the distinct parts that the scans
// read, and in the relationships of each sheet, never in their product: many sheets that link
// one drawing, or many relationships of one sheet to one drawing, share one record. A record
// also outlives its check: a later check reuses it for the same part when it holds the same
// names and each still finds the same part, so a sheet that an edit changed shares the record of
// the sheets that it did not change, in any revision. Each part keeps at most
// `RECORDS_PER_PART` such records.

import type { XmlPart } from '../package/tree.ts';
import {
  partOf,
  relationshipsOf,
  type PackagePart,
  type Relationship,
  type XlsxPackage,
} from '../package/package.ts';
import type { OpRejection } from '../store/ops.ts';
import type { SheetIndex } from '../workbook/sheet-index.ts';
import { linkedPartOf, sheetBlocker, type SheetMentions } from './blockers.ts';
import { linkedScans, type LinkedRead, type LinkedScans } from './drawing-links.ts';
import { countWork } from '../work-probe.ts';
// Defined as `true` in the package build, so each work probe below is dead code there
// (`work-probe.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

/** The needles of one structure check, and the key that names them. */
export interface CheckNeedles {
  readonly needles: SheetMentions;
  /**
   * The edited sheet name and the sheet names in tab order, as one string. A hit replaces it
   * with the stored string, so the next comparisons of the same check compare one reference.
   */
  key: string;
  /**
   * The scans of linked parts for this check, shared by its sheets. Absent: each call scans
   * alone.
   */
  readonly scanned?: LinkedScans;
  /**
   * The records that this check compared with the package, with the linked part that each one
   * matched, or null when one of its parts changed. Absent: each call compares alone.
   */
  readonly checked?: Map<LinkedRead, PackagePart | null>;
}

/** One verdict, with the inputs that it read besides the part. */
interface SheetVerdict {
  readonly key: string;
  readonly name: string;
  readonly target: boolean;
  readonly rels: readonly Relationship[];
  /**
   * For each relationship, the shared record of the part that it linked, or undefined when it
   * linked none. Records are weak, so a verdict never keeps an earlier revision of a part alive.
   */
  readonly linked: readonly (LinkedRead | undefined)[];
  readonly verdict: OpRejection | undefined;
}

const VERDICTS_PER_PART = 4;

/**
 * @internal The work of the records of linked parts, for tests: the records built, the weak
 * references to parts that they hold, and the parts that checks compared with the package to
 * reuse a verdict (a linked part and each name that its scan looked up). Tests reset it and read
 * it. Each count sits behind `typeof __XLSX_SHIPPING__ === 'undefined'`, so a shipped build never
 * counts.
 */
export const linkedRecordWork = { records: 0, refs: 0, lookups: 0 };
const verdicts = new WeakMap<XmlPart, SheetVerdict[]>();

const sameRels = (a: readonly Relationship[], b: readonly Relationship[]): boolean =>
  a.length === b.length &&
  a.every(
    (r, i) =>
      r.id === b[i]!.id &&
      r.type === b[i]!.type &&
      r.target === b[i]!.target &&
      r.external === b[i]!.external
  );

const weak = (p: PackagePart | undefined): WeakRef<PackagePart> | undefined => {
  if (!p) return undefined;
  if (typeof __XLSX_SHIPPING__ === 'undefined') linkedRecordWork.refs += 1;
  return new WeakRef(p);
};

/** The most records that one linked part keeps across checks, newest first. */
const RECORDS_PER_PART = VERDICTS_PER_PART;
/**
 * The records of each linked part across checks and revisions: the scanned ones, newest first,
 * and the one record of the part without a scan. Keyed weakly by the part, and each record holds
 * its parts weakly, so neither keeps a part or an earlier revision alive.
 */
const scannedRecords = new WeakMap<PackagePart, LinkedRead[]>();
const bareRecords = new WeakMap<PackagePart, LinkedRead>();

const sameNames = (a: readonly string[], b: readonly string[]): boolean =>
  a.length === b.length && a.every((n, i) => n === b[i]);

/**
 * The record of the linked part `part` in `scanned`: built once for each part in one check, and
 * shared by every verdict that reads through the part. A record of an earlier check is reused
 * when it holds the same names and each still finds the same part in `pkg`, so sheets that a
 * later revision checks again share the record of the sheets that it did not change. Bare and
 * scanned records stay apart: a bare record says that the verdict read no other part.
 */
function recordOf(
  pkg: XlsxPackage,
  scanned: LinkedScans,
  part: PackagePart,
  checked: Map<LinkedRead, PackagePart | null>
): LinkedRead {
  const names = scanned.reads.get(part);
  const memo = names ? scanned.records : scanned.bare;
  const known = memo.get(part);
  if (known) return known;
  const kept = names ? scannedRecords.get(part) : undefined;
  let record = names
    ? kept?.find((r) => sameNames(r.names, names) && current(pkg, r, part, checked))
    : bareRecords.get(part);
  if (!record) {
    if (typeof __XLSX_SHIPPING__ === 'undefined') linkedRecordWork.records += 1;
    const list = names ?? [];
    record = { part: weak(part)!, names: list, found: list.map((n) => weak(partOf(pkg, n))) };
    if (!names) bareRecords.set(part, record);
    else scannedRecords.set(part, [record, ...(kept ?? [])].slice(0, RECORDS_PER_PART));
  }
  memo.set(part, record);
  return record;
}

/**
 * Whether `record` still reads `now` and finds the same part for each of its names. A name that
 * found no part matches only one that still finds none. A released part is not current, so it
 * is a miss: a collected `WeakRef` never equals a part. Each record is compared once in a check.
 */
function current(
  pkg: XlsxPackage,
  record: LinkedRead,
  now: PackagePart,
  checked: Map<LinkedRead, PackagePart | null>
): boolean {
  let matched = checked.get(record);
  if (matched === undefined) {
    if (typeof __XLSX_SHIPPING__ === 'undefined') linkedRecordWork.lookups += 1;
    const part = record.part.deref();
    const same =
      part !== undefined &&
      record.names.every((name, i) => {
        if (typeof __XLSX_SHIPPING__ === 'undefined') linkedRecordWork.lookups += 1;
        const found = partOf(pkg, name);
        const kept = record.found[i];
        return kept === undefined
          ? found === undefined
          : found !== undefined && kept.deref() === found;
      });
    matched = same ? part : null;
    checked.set(record, matched);
  }
  return matched === now;
}

/** Whether the records of a verdict are the current linked parts, one for each relationship. */
const sameLinked = (
  pkg: XlsxPackage,
  kept: readonly (LinkedRead | undefined)[],
  now: readonly (PackagePart | undefined)[],
  checked: Map<LinkedRead, PackagePart | null>
): boolean =>
  kept.length === now.length &&
  kept.every((record, i) => {
    const part = now[i];
    return record === undefined
      ? part === undefined
      : part !== undefined && current(pkg, record, part, checked);
  });

/** A frozen refusal, so no caller can change a verdict that a later check returns. */
function frozen(r: OpRejection | undefined): OpRejection | undefined {
  if (!r) return r;
  for (const v of Object.values(r)) if (typeof v === 'object' && v !== null) Object.freeze(v);
  return Object.freeze(r);
}

/**
 * Why the worksheet `part`, named `name`, refuses a structural edit of the sheet of `check`
 * (`target` when it is that sheet), or undefined: its first sheet index problem, then the
 * blocker of `sheetBlocker`. Reused from an earlier check when every input is the same. `index`
 * is the sheet index of `part`, which the caller reads (`structureBlocker`).
 */
export function sheetVerdict(
  pkg: XlsxPackage,
  part: XmlPart,
  index: SheetIndex,
  name: string,
  target: boolean,
  check: CheckNeedles
): OpRejection | undefined {
  const rels = relationshipsOf(pkg, part.partName);
  const linked = target ? [] : rels.map((r) => linkedPartOf(pkg, r));
  const list = verdicts.get(part);
  const checked = check.checked ?? new Map<LinkedRead, PackagePart | null>();
  const hit = list?.find(
    (v) =>
      v.target === target &&
      v.name === name &&
      v.key === check.key &&
      sameRels(v.rels, rels) &&
      sameLinked(pkg, v.linked, linked, checked)
  );
  if (hit) {
    check.key = hit.key;
    if (typeof __XLSX_SHIPPING__ === 'undefined') countWork('structureSheetReuses');
    return hit.verdict;
  }
  if (typeof __XLSX_SHIPPING__ === 'undefined') countWork('structureSheetVisits');
  const scanned = check.scanned ?? linkedScans();
  const problem = index.problems[0];
  const verdict = frozen(
    problem
      ? { code: 'invalid-sheet', detail: `${name}: ${problem.code} at ${problem.at ?? '?'}` }
      : sheetBlocker(pkg, part, name, target, check.needles, scanned)
  );
  // The record of each linked part, with every name that its scan looked up, in this check or
  // an earlier sheet of it. Relationships and sheets that link one part share its record.
  const entry: SheetVerdict = {
    key: check.key,
    name,
    target,
    rels,
    linked: linked.map((p) => (p ? recordOf(pkg, scanned, p, checked) : undefined)),
    verdict,
  };
  const kept = list ? [entry, ...list].slice(0, VERDICTS_PER_PART) : [entry];
  verdicts.set(part, kept);
  return verdict;
}
