// The content that a drawing reaches through its relationships, for the refusals of a structural
// edit or a sheet rename or delete (change `workbook-diagrams`, task 1.4; design "Load, edit and
// save", step 5: keep the original structural refusal when an unknown reference could move).
//
// A Drawings part (ECMA-376 Part 1, 12.3.8) relates to other parts and to external targets. The
// engine moves none of them. The refusals read them as follows:
//
// - An image (`REL.image`) and the four diagram parts (14.2.3 to 14.2.6) with the fallback
//   drawing of a diagram hold no reference to a cell or a sheet: a picture is bytes, and
//   `dgm:dataModel` (`CT_DataModel`, 21.4.2.10) holds text, not formulas. They refuse nothing.
// - A chart part refuses every such edit anywhere (`chart-links.ts`, `blockers.ts`), so the scan
//   leaves it to that rule.
// - A hyperlink is an address, not content: the scan never follows it. A location in the
//   workbook (a target that starts with `#`, such as `#Data!A1`) names a cell. On the edited
//   sheet, any location can name a moved cell, also one with no sheet name, so it refuses the
//   edit (`drawing.ts`). On another sheet, a location refuses an edit when its text, or its text
//   with percent escapes decoded, names the edited sheet. A web address, also one with a
//   fragment (`https://host/page#part`), is not a location in the workbook: the scan does not
//   read it. The workbook scan of each relationships part (`blockers.ts`) still reads its text as
//   written, as it did before this scan, so a web address that holds `Data!` as written refuses
//   an edit of `Data` there.
// - Every other relationship, of a known or an unknown type, is opaque: its target can hold a
//   reference that the engine does not move. Its part refuses an edit when its text names the
//   edited sheet, or when it is not text that the scan can read (a strict scan). An external
//   target is read as its text. A target that the reader dropped or that names no part cannot be
//   checked, so it refuses too.
//
// A refusal says which of the two it found (`LinkHit.confirmed`): content that names the sheet as
// text, or content that the scan cannot check (a part that is not text, a missing or invalid
// target, a limit). Only the first is a known link to the sheet; the second only can be one.
//
// The scan follows the relationships of each opaque part as well, to `MAX_LINK_DEPTH` levels, at
// most `MAX_LINK_PARTS` parts, and at most `MAX_LINK_EDGES` relationships in all. Past a limit,
// the content cannot be checked, so it refuses. It reads each relationships part as written
// (`written-relationships.ts`), not through `relationshipsOf`, which drops a target that it
// cannot resolve, and it resolves each relationship from its own `Target`, never by its id: two
// relationships with one id are two targets, and the scan reads both. So the work is linear in
// the relationships that it reads.
//
// The structure check keeps the verdict of a worksheet across revisions (`sheet-verdicts.ts`).
// A verdict that a linked part decided depends on every part that its scan looked up, so the
// scan reports each name that it looks up (`opaqueLinkHit`, `read`), and `LinkedScans.reads`
// keeps them for each linked part. A later revision reuses the verdict only when each of those
// names finds the same part, or still finds none.

import { REL } from '../package/namespaces.ts';
import { relsPartName, type PackagePart, type XlsxPackage } from '../package/package.ts';
import { PREVIEW_REL } from '../drawing-preview/frame-target.ts';
import { CHART_RELS } from './chart-links.ts';
import {
  addressTarget,
  writtenRelationships,
  writtenTarget,
  writtenTargetName,
  type WrittenRelationship,
} from '../drawing-preview/written-relationships.ts';

export { writtenRelationships, type WrittenRelationship };

/** The longest chain of opaque parts that the scan follows from a drawing. */
export const MAX_LINK_DEPTH = 4;
/** The most opaque parts that one scan reads. */
export const MAX_LINK_PARTS = 64;
/** The most relationships that one scan reads, over all the parts that it reads. */
export const MAX_LINK_EDGES = 1024;

/** Relationship types whose targets hold no cell or sheet reference. */
const NAMELESS = new Set<string>([
  REL.image,
  PREVIEW_REL.diagramData,
  PREVIEW_REL.diagramLayout,
  PREVIEW_REL.diagramStyle,
  PREVIEW_REL.diagramColors,
  PREVIEW_REL.diagramDrawing,
]);

/** A chart relationship type, which `chartLinkedParts` refuses for. */
const isChartType = (type: string) => CHART_RELS.has(type);

/** Whether a drawing hyperlink names a place in the workbook (`#Sheet!A1`, `#A1`). */
export const isLocation = (rel: WrittenRelationship): boolean =>
  rel.type === REL.hyperlink && rel.target.startsWith('#');

/** What decides whether content names the edited sheet. */
export interface LinkScan {
  /** A part: its tree, or its bytes read as text, strictly. */
  readonly part: (part: PackagePart) => boolean;
  /** An external target or a hyperlink target, as text. */
  readonly text: (text: string) => boolean;
  /** The target of a relationship read as text, with and without its escapes (`targetText`). */
  readonly target?: (rel: WrittenRelationship) => boolean;
  /**
   * For a part that `part` accepted: true when the scan could not read it as text, so it can
   * name the sheet but is not known to. Absent: every accepted part names the sheet.
   */
  readonly unchecked?: (part: PackagePart) => boolean;
}

/**
 * The detail and the subject kind of the refusal of a linked part, by what decided it: the part
 * itself names the sheet (`link`, the kind of the part), content that it links to names the
 * sheet as text (`content`), or the scan could not check that content (`unchecked`).
 */
export const LINK_REFUSALS = {
  link: {
    detail:
      'it links a shape or a control to the edited sheet, and the editor does not move the link',
  },
  content: {
    detail:
      'it links to content that names the edited sheet, and the editor does not move that reference',
    kind: 'linked-content',
  },
  unchecked: {
    detail: 'it links to content that the editor cannot check, which can refer to the edited sheet',
    kind: 'unchecked-link',
  },
} as const;

/**
 * What a scan found: the subject that the refusal names, and whether the content names the
 * edited sheet as text (`confirmed`), or the scan could not check it.
 */
export interface LinkHit {
  readonly subject: string;
  readonly confirmed: boolean;
}

/** Whether the target of `rel`, as written or with its percent escapes decoded, names it. */
const targetText = (scan: LinkScan, rel: WrittenRelationship): boolean =>
  scan.text(rel.target) || scan.text(decoded(rel.target));

/**
 * The scans of one operation: whether a linked part names the sheet, by part, and whether the
 * target text of a relationship names it, by relationship. A part or a target that the drawings
 * of many sheets share is scanned once. Only the scans of content are kept. A refusal of a path
 * (a missing target, a relationship that is not valid, a chain past a limit) is decided again
 * on each path by `opaqueLinkHit`. `linked` keeps the whole result of a part that a sheet links
 * directly (a drawing, a VML drawing, a control property part): `true` when the part names the
 * sheet, what `opaqueLink` found, or `false`. Each path from such a part starts at
 * the part, so the result is the same for each sheet that links it.
 */
export interface LinkedScans {
  readonly parts: Map<PackagePart, boolean>;
  readonly targets: Map<WrittenRelationship, boolean>;
  readonly linked: Map<PackagePart, LinkHit | boolean>;
  /**
   * For each part in `linked`, the distinct part names that its scan looked up with `partOf`:
   * each relationships part, and each internal target, found or not. Empty when the part itself
   * named the sheet, because the scan did not run.
   */
  readonly reads: Map<PackagePart, readonly string[]>;
  /**
   * The input record of each part in `reads`, which the verdicts of every sheet that links the
   * part share (`sheet-verdicts.ts`). Built once for each part in one operation.
   */
  readonly records: Map<PackagePart, LinkedRead>;
  /** The record of a linked part that this operation did not scan: it read no other part. */
  readonly bare: Map<PackagePart, LinkedRead>;
}

/**
 * What a verdict read through one linked part: the part, and each distinct part name that its
 * scan looked up with the part that `partOf` found for it then, or none. Weak, so a record never
 * keeps an earlier revision of a part alive.
 */
export interface LinkedRead {
  readonly part: WeakRef<PackagePart>;
  readonly names: readonly string[];
  readonly found: readonly (WeakRef<PackagePart> | undefined)[];
}

/** Empty scans for one operation. */
export const linkedScans = (): LinkedScans => ({
  parts: new Map(),
  targets: new Map(),
  linked: new Map(),
  reads: new Map(),
  records: new Map(),
  bare: new Map(),
});

/** `run`, or the result that `memo` keeps for `key`. */
function once<K>(memo: Map<K, boolean>, key: K, run: () => boolean): boolean {
  const known = memo.get(key);
  if (known !== undefined) return known;
  const hit = run();
  memo.set(key, hit);
  return hit;
}

/** `scan`, with each part and each target scanned once and kept in `scanned`. */
export function scanOnce(scanned: LinkedScans, scan: LinkScan): LinkScan {
  return {
    part: (part) => once(scanned.parts, part, () => scan.part(part)),
    text: scan.text,
    target: (rel) => once(scanned.targets, rel, () => targetText(scan, rel)),
    ...(scan.unchecked ? { unchecked: scan.unchecked } : {}),
  };
}

/** `text` with its percent escapes decoded, or `text` when an escape is not valid. */
function decoded(text: string): string {
  try {
    return decodeURIComponent(text);
  } catch {
    return text;
  }
}

/**
 * The first target that the relationships of `start` reach, directly or through opaque parts,
 * that can name the edited sheet, as a subject for the refusal, or undefined (`opaqueLink`).
 */
export function opaqueLinkHit(
  pkg: XlsxPackage,
  start: string,
  scan: LinkScan,
  read?: (partName: string) => void
): string | undefined {
  return opaqueLink(pkg, start, scan, read)?.subject;
}

/**
 * The subject of a refusal for the relationship `rel` of `source`: its target and `source`, or
 * `source` alone when the target can be an address outside the package (`TargetMode` is
 * `External`, or the target has a URI scheme or an authority). The refusal and its detail for
 * logs then do not repeat such an address. A location in the workbook (`#Data!A1`) stays.
 */
const linkSubject = (rel: WrittenRelationship, source: string): string =>
  rel.target.startsWith('#') || !addressTarget(rel) ? `${rel.target} (${source})` : source;

/**
 * The first target that the relationships of `start` reach, directly or through opaque parts,
 * that can name the edited sheet, or undefined: its subject for the refusal, and whether it
 * names the sheet as text. `start` itself is not read: the caller reads it. `read` gets each part
 * name that the scan looks up, before the lookup: a relationships part, and an internal target,
 * whether the package holds it or not.
 */
export function opaqueLink(
  pkg: XlsxPackage,
  start: string,
  scan: LinkScan,
  read?: (partName: string) => void
): LinkHit | undefined {
  const unchecked = (subject: string): LinkHit => ({ subject, confirmed: false });
  const seen = new Set<string>([start]);
  const queue: (readonly [string, number])[] = [[start, 0]];
  let edges = 0;
  for (let i = 0; i < queue.length; i += 1) {
    const [source, depth] = queue[i]!;
    read?.(relsPartName(source));
    const rels = writtenRelationships(pkg, source);
    if (rels === undefined) return unchecked(relsPartName(source));
    // A part at the deepest level that relates to more cannot be checked further: refuse before
    // the scan follows another relationship.
    if (rels.list.length > 0 && depth >= MAX_LINK_DEPTH) return unchecked(source);
    for (const rel of rels.list) {
      edges += 1;
      if (edges > MAX_LINK_EDGES) return unchecked(source);
      const subject = linkSubject(rel, source);
      // A relationship that is not valid cannot be read as internal or external: it refuses.
      if (!rel.valid) return unchecked(subject);
      if (NAMELESS.has(rel.type) || isChartType(rel.type)) continue;
      // A hyperlink to a web address is not a place in the workbook: the scan does not read it,
      // also when its fragment holds escapes. A location (`#Sheet!A1`) is read with its escapes
      // decoded, as a fragment of a URI is.
      if (rel.type === REL.hyperlink && !isLocation(rel)) continue;
      if (rel.external || rel.type === REL.hyperlink || rel.target.startsWith('#')) {
        if (scan.target ? scan.target(rel) : targetText(scan, rel))
          return { subject, confirmed: true };
        if (rel.external || rel.type === REL.hyperlink) continue;
      }
      const name = read && writtenTargetName(pkg, source, rel);
      if (name !== undefined) read?.(name);
      const target = writtenTarget(pkg, source, rel);
      const part = target === undefined ? undefined : pkg.parts.get(target);
      if (!part) return unchecked(subject);
      if (seen.has(part.partName)) continue;
      seen.add(part.partName);
      if (seen.size > MAX_LINK_PARTS + 1) return unchecked(subject);
      if (scan.part(part))
        return { subject: `${part.partName} (${source})`, confirmed: !scan.unchecked?.(part) };
      queue.push([part.partName, depth + 1]);
    }
  }
  return undefined;
}
