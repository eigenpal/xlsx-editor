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
// - for another sheet, each linked part (`linkedPartOf`), by identity.
// A sheet with a different input is checked again in full. Nothing here changes the order of
// the sheets or of the rules: `structureBlocker` still returns the first refusal in tab order.
//
// The cache is a `WeakMap` on the part, so it holds no document state past the part, and it
// holds each linked part through a `WeakRef`. Each part keeps at most `VERDICTS_PER_PART`
// verdicts, one for each edited sheet that was asked about.

import type { XmlPart } from '../package/tree.ts';
import {
  relationshipsOf,
  type PackagePart,
  type Relationship,
  type XlsxPackage,
} from '../package/package.ts';
import type { OpRejection } from '../store/ops.ts';
import type { SheetIndex } from '../workbook/sheet-index.ts';
import { linkedPartOf, sheetBlocker, type SheetMentions } from './blockers.ts';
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
}

/** One verdict, with the inputs that it read besides the part. */
interface SheetVerdict {
  readonly key: string;
  readonly name: string;
  readonly target: boolean;
  readonly rels: readonly Relationship[];
  /** Weak, so a verdict never keeps an earlier revision of a linked part alive. */
  readonly linked: readonly (WeakRef<PackagePart> | undefined)[];
  readonly verdict: OpRejection | undefined;
}

const VERDICTS_PER_PART = 4;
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

/**
 * Whether the kept parts are the current ones. A relationship that named no part matches only
 * one that names none. A released part is not current, so it is a miss: a collected `WeakRef`
 * never equals an absent part.
 */
const sameParts = (
  kept: readonly (WeakRef<PackagePart> | undefined)[],
  current: readonly (PackagePart | undefined)[]
): boolean =>
  kept.length === current.length &&
  kept.every((p, i) => {
    const now = current[i];
    return p === undefined ? now === undefined : now !== undefined && p.deref() === now;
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
  const hit = list?.find(
    (v) =>
      v.target === target &&
      v.name === name &&
      v.key === check.key &&
      sameRels(v.rels, rels) &&
      sameParts(v.linked, linked)
  );
  if (hit) {
    check.key = hit.key;
    if (typeof __XLSX_SHIPPING__ === 'undefined') countWork('structureSheetReuses');
    return hit.verdict;
  }
  if (typeof __XLSX_SHIPPING__ === 'undefined') countWork('structureSheetVisits');
  const problem = index.problems[0];
  const verdict = frozen(
    problem
      ? { code: 'invalid-sheet', detail: `${name}: ${problem.code} at ${problem.at ?? '?'}` }
      : sheetBlocker(pkg, part, name, target, check.needles)
  );
  const entry: SheetVerdict = {
    key: check.key,
    name,
    target,
    rels,
    linked: linked.map((p) => (p ? new WeakRef(p) : undefined)),
    verdict,
  };
  const kept = list ? [entry, ...list].slice(0, VERDICTS_PER_PART) : [entry];
  verdicts.set(part, kept);
  return verdict;
}
