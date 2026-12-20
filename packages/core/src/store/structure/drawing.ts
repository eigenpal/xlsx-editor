// The drawing anchors of the edited sheet under a structural edit (design D4). The anchors are
// those of dml-spreadsheetDrawing.xsd: `CT_TwoCellAnchor`, `CT_OneCellAnchor`, and
// `CT_AbsoluteAnchor`. A corner (`xdr:from`, `xdr:to`) is a `CT_Marker`: `xdr:col`, `xdr:colOff`,
// `xdr:row`, and `xdr:rowOff`, with 0-based cell indexes.
//
// - `xdr:twoCellAnchor` with `@editAs` (`ST_EditAs`) `twoCell` (the default): `xdr:from` and
//   `xdr:to` move with their cells, so the object moves and resizes.
// - `xdr:oneCellAnchor`: `xdr:from` moves with its cell; `xdr:ext` keeps the size.
// - `xdr:absoluteAnchor`: no cell position, so it does not change. A shape in it that links to
//   a cell still refuses the edit, as below.
// - `xdr:twoCellAnchor` with `@editAs` `oneCell` or `absolute` keeps its size or position in
//   points, which needs column widths in the store lane; the edit is refused when it would move
//   such an anchor.
//
// A corner in a deleted band goes to the start of the first row or column after it. An
// insertion that pushes a corner past the grid is refused. An anchor inside a
// markup-compatibility wrapper moves like any other. A shape linked to a cell
// (`xdr:sp/@textlink`, 20.5.2.29) in any anchor, a relationship to a part other than an image or
// a hyperlink, and a hyperlink with a location (`#A1`) refuse the edit.
//
// A drawing part that the reader keeps as bytes, or that is not a `xdr:wsDr`, has anchors that
// the edit cannot read, so it refuses every structural edit and every resize of the sheet
// (`sheetDrawing`). So does a drawing whose relationships part is kept as bytes, for a
// structural edit, because its relationships cannot be checked. An edit never leaves such a
// drawing on its old cells. The refusals of a structural edit that do not depend on its rows or
// columns are `drawingBlocker`, which `structureBlocker` reads as the state of the commands.
//
// A resize (design D3) keeps every anchor in its cells, so a two-cell anchor stretches with
// them. A `xdr:twoCellAnchor` with `@editAs` `oneCell` keeps its size in points, and one with
// `absolute` keeps its position and size, so a resize that would change them is refused
// (`resizeBlocker`): for `oneCell`, a range that meets the anchor's columns or rows; for
// `absolute`, also a range before them. The anchor of an embedded control or object
// (`CT_ObjectAnchor`, `sml.xsd`) keeps its size unless `@sizeWithCells` is true, and its
// position unless `@moveWithCells` is true, with the same rules.

import type { Element, Node, XmlPart } from '../package/tree.ts';
import { attr, child, textOf } from '../package/query.ts';
import { NS, REL } from '../package/namespaces.ts';
import { partOf, relsPartName, type XlsxPackage } from '../package/package.ts';
import { IdSource, textNode } from '../store/tree-edit.ts';
import type { OpRejection } from '../store/ops.ts';
import { axisLimit, movePosition, type AxisEdit } from './axis.ts';
import { blocked, gridFull } from './sheet-cells.ts';
import { countMoveWork } from './move-work.ts';
import { isLocation, writtenRelationships } from './drawing-links.ts';
import { writtenTarget, writtenTargetName } from '../drawing-preview/written-relationships.ts';

// Defined as `true` in the package build, so the count of `drawingRefWork` is dead code there.
declare const __XLSX_SHIPPING__: true | undefined;

/** What a drawing refusal names, for user text. */
const DRAWING = { kind: 'drawing' } as const;

/** The deepest markup-compatibility nesting that the anchor walk follows. */
const MAX_WRAP_DEPTH = 4;

type Moved = Element | OpRejection;
const isRefusal = (r: unknown): r is OpRejection =>
  typeof r === 'object' && r !== null && 'code' in r;

/** A non-negative integer from element text, or undefined. */
function indexOf(el: Element | undefined): number | undefined {
  const raw = textOf(el).trim();
  if (raw.length === 0 || raw.length > 8) return undefined;
  let n = 0;
  for (let i = 0; i < raw.length; i += 1) {
    const c = raw.charCodeAt(i);
    if (c < 48 || c > 57) return undefined;
    n = n * 10 + (c - 48);
  }
  return n;
}

const setText = (ids: IdSource, el: Element, text: string): Element => ({
  ...el,
  children: [textNode(ids, text)],
});

/** Move one anchor corner (`xdr:from` or `xdr:to`, `CT_Marker`). */
function movePoint(ids: IdSource, e: AxisEdit, point: Element, subject: string): Moved {
  const key = e.axis === 'rows' ? 'row' : 'col';
  const idxEl = child(point, `xdr:${key}`);
  const p = indexOf(idxEl);
  if (!idxEl || p === undefined || p >= axisLimit(e.axis))
    return blocked(subject, `the anchor ${key} cannot be read`, DRAWING);
  let q = movePosition(e, p);
  let reset = false;
  if (q === null) {
    if (e.kind === 'insert') return gridFull(subject, DRAWING);
    q = e.at;
    reset = true;
  }
  if (typeof __XLSX_SHIPPING__ === 'undefined')
    countMoveWork(q === p && !reset ? 'untouchedReferences' : 'movedReferences');
  if (q === p && !reset) return point;
  const offEl = child(point, `xdr:${key}Off`);
  return {
    ...point,
    children: point.children.map((n) => {
      if (n === idxEl) return setText(ids, idxEl, String(q));
      if (reset && n === offEl && offEl) return setText(ids, offEl, '0');
      return n;
    }),
  };
}

/** Whether an anchor holds a shape whose text is linked to a cell. */
function linksCell(el: Element, depth = 0): boolean {
  if (depth > 32) return true;
  if (el.local === 'sp' && el.ns === NS.xdr && (attr(el, 'textlink') ?? '') !== '') return true;
  return el.children.some((c) => c.type === 'element' && linksCell(c, depth + 1));
}

function moveAnchor(ids: IdSource, e: AxisEdit, el: Element, subject: string): Moved {
  // `xdr:sp/@textlink` (20.5.2.29) is a formula that links the text of the shape to cell data.
  // The anchor does not decide what it names: a shape in an absolute anchor that links to a
  // moved cell refuses the edit, as one in a cell anchor does.
  if (linksCell(el)) return blocked(subject, 'a shape takes its text from a cell', DRAWING);
  if (el.kind === 'absoluteAnchor') return el;
  const editAs = attr(el, 'editAs') ?? 'twoCell';
  const out: Node[] = [];
  let changed = false;
  for (const c of el.children) {
    if (c.type === 'element' && (c.kind === 'anchorFrom' || c.kind === 'anchorTo')) {
      const m = movePoint(ids, e, c, subject);
      if (isRefusal(m)) return m;
      if (m !== c) changed = true;
      out.push(m);
    } else out.push(c);
  }
  if (!changed) return el;
  if (el.kind === 'twoCellAnchor' && editAs !== 'twoCell')
    return blocked(
      subject,
      `an anchor that keeps its ${editAs === 'oneCell' ? 'size' : 'position'} in points`,
      DRAWING
    );
  return { ...el, children: out };
}

/** Walk the anchors of a drawing root, through markup-compatibility wrappers. */
function moveChildren(
  ids: IdSource,
  e: AxisEdit,
  el: Element,
  subject: string,
  depth: number
): Moved {
  const out: Node[] = [];
  let changed = false;
  for (const c of el.children) {
    if (c.type !== 'element') {
      out.push(c);
      continue;
    }
    let m: Moved = c;
    if (c.kind === 'twoCellAnchor' || c.kind === 'oneCellAnchor' || c.kind === 'absoluteAnchor')
      m = moveAnchor(ids, e, c, subject);
    else if (c.ns === NS.mc && depth < MAX_WRAP_DEPTH)
      m = moveChildren(ids, e, c, subject, depth + 1);
    if (isRefusal(m)) return m;
    if (m !== c) changed = true;
    out.push(m);
  }
  return changed ? { ...el, children: out } : el;
}

/**
 * The drawing of a worksheet: the tree of its part, a part that cannot be read, or undefined
 * when the sheet relates to no drawing part. `unknown` marks a drawing whose part is not known,
 * so it can be any part; otherwise `unread` is the name of a part that is kept as bytes or is
 * not a `xdr:wsDr`.
 */
type SheetDrawing =
  { readonly part: XmlPart } | { readonly unread: string; readonly unknown?: true } | undefined;

/**
 * The drawing part of a worksheet (`sheetDrawing`, below).
 *
 * `x:drawing/@r:id` (18.3.1.36) is resolved through the relationships as written
 * (`written-relationships.ts`), where each `Id` is compared after its XML white space collapses
 * (Part 2, 6.5.3.4). So `Id=" rIdDrawing "` names the drawing that `r:id="rIdDrawing"` names,
 * and the edit moves or refuses its anchors. A relationships part that cannot be read, two
 * relationships with the id, or one that is not valid make the drawing one that cannot be read.
 * `r:id` is `ST_RelationshipId` (22.8.2.1), an `xsd:string` whose white space is kept, so a
 * padded `r:id` such as `" rIdDrawing "` can match a relationship as written or after the
 * collapse. Its drawing is not known, and it cannot be read.
 */
function drawingOf(pkg: XlsxPackage, sheet: XmlPart, relId: string): SheetDrawing {
  const unknown = { unread: relsPartName(sheet.partName), unknown: true } as const;
  if (relId !== relId.trim()) return unknown;
  const rels = writtenRelationships(pkg, sheet.partName);
  if (!rels) return unknown;
  const same = rels.byId.get(relId) ?? [];
  // No relationship has the id: the sheet relates to no drawing part, as before.
  if (same.length === 0) return undefined;
  const rel = same[0]!;
  if (same.length > 1 || !rel.valid) return unknown;
  if (rel.external) return undefined;
  const found = partOf(pkg, writtenTarget(pkg, sheet.partName, rel));
  if (!found) return undefined;
  if (found.kind !== 'xml' || found.xml.root.kind !== 'wsDr') return { unread: found.partName };
  return { part: found.xml };
}

/** The most `x:drawing` elements that `sheetDrawing` reads: more than one is already one too many. */
const MAX_DRAWING_REFS = 8;

/** The deepest nesting of wrappers that the walk of `drawingRefs` follows. */
const MAX_WRAP_LEVELS = 8;

/** The most elements inside wrappers that one walk of `drawingRefs` visits. */
const MAX_WRAP_VISITS = 256;

/**
 * The elements inside wrappers that `drawingRefs` visits, over all walks. Not document state:
 * tests reset it and read it. The count sits behind `typeof __XLSX_SHIPPING__ === 'undefined'`,
 * so a shipped build never counts.
 */
export const drawingRefWork = { visits: 0 };

/**
 * The `r:id` of each `x:drawing` of a worksheet, or undefined when the walk passes a limit.
 *
 * A consumer can read an `x:drawing` that a wrapper holds (Markup Compatibility, ECMA-376
 * Part 3): a branch (`mc:Choice`, `mc:Fallback`) of an `mc:AlternateContent` (7.5), also nested,
 * or an element of an ignorable namespace whose content a `mc:ProcessContent` declaration
 * (7.3) keeps, also with a `*` local name. So the walk enters every element that is not in the
 * SpreadsheetML namespace, whatever its declarations: each branch, each wrapper, at any depth up
 * to `MAX_WRAP_LEVELS`. It never enters a SpreadsheetML element, such as `x:sheetData`, so its
 * work does not grow with the cells. Inside wrappers, it visits at most `MAX_WRAP_VISITS`
 * elements. A walk past a limit gives undefined: the drawing of the sheet is then not known.
 */
function drawingRefs(root: Element): string[] | undefined {
  const refs: string[] = [];
  let visits = 0;
  let over = false;
  const walk = (el: Element, depth: number): void => {
    for (const n of el.children) {
      if (over) return;
      if (n.type !== 'element') continue;
      if (depth > 0) {
        visits += 1;
        if (typeof __XLSX_SHIPPING__ === 'undefined') drawingRefWork.visits += 1;
        if (visits > MAX_WRAP_VISITS) {
          over = true;
          return;
        }
      }
      if (n.ns === NS.x) {
        if (n.local !== 'drawing') continue;
        refs.push(attr(n, 'r:id') ?? '');
        over = refs.length > MAX_DRAWING_REFS;
        continue;
      }
      if (depth >= MAX_WRAP_LEVELS) {
        over = true;
        return;
      }
      walk(n, depth + 1);
    }
  };
  walk(root, 0);
  return over ? undefined : refs;
}

/**
 * The drawing part of a worksheet, from every `x:drawing` of the sheet that a consumer can read
 * (`drawingRefs`). `CT_Worksheet` holds at most one `x:drawing`, so a consumer can read any of
 * them. When they do not all give the same drawing, or the walk passes a limit, the drawing is
 * not known, and it cannot be read. A sheet with no `x:drawing` relates to no drawing part.
 */
function sheetDrawing(pkg: XlsxPackage, sheet: XmlPart): SheetDrawing {
  const unknown = { unread: sheet.partName, unknown: true } as const;
  const refs = drawingRefs(sheet.root);
  if (!refs) return unknown;
  // An `x:drawing` with no `r:id` is not valid: its drawing is not known too.
  const found = refs.map((relId) => (relId ? drawingOf(pkg, sheet, relId) : unknown));
  const out = found[0];
  for (const d of found)
    if ((d && 'unknown' in d) || !sameDrawing(out, d)) return d && 'unknown' in d ? d : unknown;
  return out;
}

/** Whether two results of `drawingOf` name the same drawing. */
function sameDrawing(a: SheetDrawing, b: SheetDrawing): boolean {
  if (!a || !b) return a === b;
  if ('part' in a) return 'part' in b && a.part === b.part;
  return 'unread' in b && a.unread === b.unread;
}

/**
 * Why the drawing part of a worksheet refuses every structural edit of the sheet, whatever rows
 * or columns it names, or undefined: the part cannot be read, its relationships part is kept as
 * bytes, or it relates to a part other than an image or a hyperlink, or to a hyperlink with a
 * location.
 */
export function drawingBlocker(pkg: XlsxPackage, sheet: XmlPart): OpRejection | undefined {
  return drawingRefusal(pkg, sheetDrawing(pkg, sheet));
}

/** `drawingBlocker` for the drawing that `sheetDrawing` gives. */
function drawingRefusal(pkg: XlsxPackage, drawing: SheetDrawing): OpRejection | undefined {
  if (!drawing) return undefined;
  if ('unread' in drawing)
    return blocked(drawing.unread, 'the drawing part cannot be read', DRAWING);
  const name = drawing.part.partName;
  // A relationships part kept as bytes hides the relationships that the loop below checks.
  const rels = partOf(pkg, relsPartName(name));
  if (rels && rels.kind !== 'xml')
    return blocked(rels.partName, 'the relationships of the drawing part cannot be read', DRAWING);
  // The relationships as written: the reader drops a target that it cannot resolve, and such a
  // relationship still holds what the file says. A hyperlink with a location (`#A1`) names a cell
  // that the edit can move, and the edit does not move it (`drawing-links.ts`).
  const written = writtenRelationships(pkg, name);
  // A relationships part with another root or another child cannot be read either.
  if (!written)
    return blocked(
      rels?.partName ?? relsPartName(name),
      'the relationships of the drawing part cannot be read',
      DRAWING
    );
  for (const rel of written.list)
    if (!rel.valid || (rel.type !== REL.image && (rel.type !== REL.hyperlink || isLocation(rel))))
      return blocked(
        isLocation(rel) ? `${rel.target} (${name})` : (writtenTargetName(pkg, name, rel) ?? name),
        'a drawing object can refer to cells',
        DRAWING
      );
  return undefined;
}

/**
 * The moved drawing part of a worksheet, the part unchanged, undefined, or the refusal.
 * `sheets` are the worksheets of the workbook, with their names, for `sharedDrawing`.
 */
export function moveDrawing(
  pkg: XlsxPackage,
  sheet: XmlPart,
  e: AxisEdit,
  sheets: readonly (readonly [string, XmlPart])[] = []
): XmlPart | undefined | OpRejection {
  const drawing = sheetDrawing(pkg, sheet);
  const refusal = drawingRefusal(pkg, drawing);
  if (refusal) return refusal;
  if (!drawing || 'unread' in drawing) return undefined;
  const part = drawing.part;
  const ids = new IdSource(part);
  const root = moveChildren(ids, e, part.root, part.partName, 0);
  if (isRefusal(root)) return root;
  if (root === part.root) return part;
  return (
    sharedDrawing(pkg, sheet, part, sheets) ?? { partName: part.partName, root, nextId: ids.next }
  );
}

/**
 * The refusal of an edit that moves the anchors of a drawing part that another worksheet shows
 * too, or undefined. A Drawings part holds the layout of the drawing elements on its worksheet,
 * one Drawings part for each worksheet (ECMA-376 Part 1, 12.3.8). An anchor (`CT_Marker`) names
 * cells of the sheet that shows it, so a move for the edited sheet would also move the objects
 * of the other sheet, where no cell moved. Each sheet is resolved through `x:drawing/@r:id`
 * (18.3.1.36) as `sheetDrawing` resolves it. A sheet whose drawing relationship cannot be read
 * can name the part, so it refuses too. An edit that leaves every anchor as it is keeps the part
 * unchanged, and `moveDrawing` does not call this check.
 */
function sharedDrawing(
  pkg: XlsxPackage,
  edited: XmlPart,
  part: XmlPart,
  sheets: readonly (readonly [string, XmlPart])[]
): OpRejection | undefined {
  for (const [name, sheet] of sheets) {
    if (sheet.partName === edited.partName) continue;
    const other = sheetDrawing(pkg, sheet);
    if (!other) continue;
    if ('part' in other) {
      if (other.part.partName === part.partName)
        return blocked(
          `${part.partName} (${sheet.partName})`,
          `the sheet ${JSON.stringify(name)} shows the same drawing part, and the edit does not move its cells`,
          DRAWING
        );
    } else if (other.unknown)
      return blocked(
        other.unread,
        `the drawing of the sheet ${JSON.stringify(name)} cannot be read, so it can show the same drawing part`,
        DRAWING
      );
  }
  return undefined;
}

/**
 * The first and last cell index that an anchor with `xdr:from` and `xdr:to` covers on one axis,
 * or undefined. A `xdr:to` with offset 0 ends at the start of its cell, so the span ends at the
 * cell before it.
 */
function anchorSpan(el: Element, key: 'row' | 'col'): [number, number] | undefined {
  let from: number | undefined;
  let to: number | undefined;
  let toOff: number | undefined;
  for (const c of el.children) {
    if (c.type !== 'element' || c.ns !== NS.xdr) continue;
    if (c.local === 'from') from = indexOf(child(c, `xdr:${key}`));
    else if (c.local === 'to') {
      to = indexOf(child(c, `xdr:${key}`));
      toOff = indexOf(child(c, `xdr:${key}Off`));
    }
  }
  if (from === undefined || to === undefined) return undefined;
  return [from, toOff === 0 && to > from ? to - 1 : to];
}

/** What a resize must keep of an anchor: its size, its position, or both. */
interface Kept {
  readonly size: boolean;
  readonly position: boolean;
}

/**
 * Why a resize of `first` to `last` would change an anchor that keeps its size or its position,
 * or undefined. A kept size refuses a range that meets the anchor; a kept position refuses a
 * range that meets or comes before its first cell.
 */
function anchorProblem(
  el: Element,
  key: 'row' | 'col',
  first: number,
  last: number,
  kept: Kept
): string | undefined {
  if (!kept.size && !kept.position) return undefined;
  const span = anchorSpan(el, key);
  // An anchor that cannot be read can lie anywhere.
  if (!span) return `the anchor ${key} cannot be read`;
  const meets = first <= span[1] && last >= span[0];
  if (kept.size && meets) return 'the anchor keeps its size in points';
  if (kept.position && first <= span[0]) return 'the anchor keeps its position in points';
  return undefined;
}

/** A refusal of a resize, with the object name as its subject when the file gives one. */
interface AnchorHit {
  readonly name: string | undefined;
  readonly reason: string;
  /** The drawing part cannot be read, so no anchor of it can be checked. */
  readonly unread?: true;
}

/** The `@name` of the first `xdr:cNvPr` under an anchor, or undefined. Bounded by depth. */
function shapeName(el: Element, depth = 0): string | undefined {
  if (depth > 16) return undefined;
  for (const c of el.children) {
    if (c.type !== 'element') continue;
    if (c.ns === NS.xdr && c.local === 'cNvPr') return attr(c, 'name') || undefined;
    const n = shapeName(c, depth + 1);
    if (n !== undefined) return n;
  }
  return undefined;
}

/** The first drawing anchor of `el`, through wrappers, that the resize would change. */
function resizedAnchor(
  el: Element,
  key: 'row' | 'col',
  first: number,
  last: number,
  depth: number
): AnchorHit | undefined {
  for (const c of el.children) {
    if (c.type !== 'element') continue;
    if (c.ns === NS.mc && depth < MAX_WRAP_DEPTH) {
      const hit = resizedAnchor(c, key, first, last, depth + 1);
      if (hit) return hit;
      continue;
    }
    if (c.kind !== 'twoCellAnchor') continue;
    // `@editAs` is an `xsd:token`: surrounding white space does not count.
    const editAs = (attr(c, 'editAs') ?? 'twoCell').trim();
    const kept = {
      size: editAs === 'oneCell' || editAs === 'absolute',
      position: editAs === 'absolute',
    };
    const reason = anchorProblem(c, key, first, last, kept);
    if (reason) return { name: shapeName(c), reason };
  }
  return undefined;
}

const truthy = (v: string | undefined) => {
  const t = v?.trim();
  return t === '1' || t === 'true';
};

/**
 * The first embedded control or object anchor (`x:controlPr/x:anchor`, `x:objectPr/x:anchor`,
 * `CT_ObjectAnchor`) under `el` that the resize would change. `@moveWithCells` and
 * `@sizeWithCells` default to false: such an anchor keeps its position and size in points.
 */
function resizedObject(
  el: Element,
  key: 'row' | 'col',
  first: number,
  last: number,
  depth: number,
  name: string | undefined
): AnchorHit | undefined {
  if (depth > MAX_WRAP_DEPTH * 3) return { name, reason: 'the object is nested too deep' };
  for (const c of el.children) {
    if (c.type !== 'element') continue;
    const own = c.ns === NS.x && c.local === 'control' ? attr(c, 'name') || undefined : name;
    if (c.ns === NS.x && c.local === 'anchor') {
      const kept = {
        size: !truthy(attr(c, 'sizeWithCells')),
        position: !truthy(attr(c, 'moveWithCells')),
      };
      const reason = anchorProblem(c, key, first, last, kept);
      if (reason) return { name, reason };
      continue;
    }
    const hit = resizedObject(c, key, first, last, depth + 1, own);
    if (hit) return hit;
  }
  return undefined;
}

/** Worksheet children that hold the anchors of embedded controls and objects. */
const OBJECT_LISTS = new Set(['controls', 'oleObjects']);

/**
 * Why a resize of the 0-based columns or rows `first` to `last` of a worksheet would change an
 * anchor that keeps its size or position in points, or undefined: a drawing anchor
 * (`xdr:twoCellAnchor` with `@editAs` `oneCell` or `absolute`), or the anchor of an embedded
 * control or object. The refusal is `resize-anchor`, with the shape or control name as its
 * subject when the file gives one. A drawing part that cannot be read refuses every resize of
 * the sheet, with no subject and with `causeUnreadable`. The anchors of a legacy drawing (VML
 * `x:ClientData`) are not read: a resize keeps their cells (approximation
 * `legacy-drawing-anchors`).
 */
export function resizeBlocker(
  pkg: XlsxPackage,
  sheet: XmlPart,
  axis: 'rows' | 'columns',
  first: number,
  last: number
): OpRejection | undefined {
  const key = axis === 'rows' ? 'row' : 'col';
  let hit: AnchorHit | undefined;
  const drawing = sheetDrawing(pkg, sheet);
  // A drawing that cannot be read can hold an anchor that keeps its size or position anywhere.
  if (drawing && 'unread' in drawing)
    hit = {
      name: undefined,
      reason: `the drawing part ${drawing.unread} cannot be read`,
      unread: true,
    };
  else if (drawing) hit = resizedAnchor(drawing.part.root, key, first, last, 0);
  for (const c of sheet.root.children) {
    if (hit) break;
    if (c.type !== 'element') continue;
    if ((c.ns === NS.x && OBJECT_LISTS.has(c.local)) || c.ns === NS.mc)
      hit = resizedObject(c, key, first, last, 0, undefined);
  }
  if (!hit) return undefined;
  return {
    code: 'resize-anchor',
    ...(hit.name !== undefined ? { subject: hit.name } : {}),
    ...(hit.unread ? { causeUnreadable: true as const } : {}),
    detail: `${sheet.partName}: ${hit.reason}`,
  };
}
