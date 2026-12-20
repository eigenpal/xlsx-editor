// What a graphic frame of a drawing part refers to (change `workbook-diagrams`, task 1.3; design
// "Format map" and "Load, edit and save", step 1). The resolution reads relationships only. It
// never loads an external target, never follows a relationship of an unexpected type, and never
// changes the package.
//
// - `xdr:graphicFrame` (`CT_GraphicalObjectFrame`, ECMA-376 Part 1, 20.5.2.16) holds
//   `a:graphic` (20.1.2.2.16) with `a:graphicData` (`CT_GraphicalObjectData`, 20.1.2.2.17). Its
//   `@uri` names the kind of object.
// - A chart: `c:chart` (`CT_RelId`, 21.2.2.26). `@r:id` names a relationship of the drawing part
//   to a Chart part (14.2.1).
// - A diagram: `dgm:relIds` (`CT_RelIds`, 21.4.2.22). `@r:dm`, `@r:lo`, `@r:qs`, and `@r:cs`
//   name relationships to the Diagram Data (14.2.4), Layout Definition (14.2.5), Style (14.2.6),
//   and Colors (14.2.3) parts. The schema requires all four.
// - Any other `@uri`, such as an extension chart, is an object that core keeps and does not
//   read. Its frame previews as a labelled placeholder.

import type { Element } from '../package/tree.ts';
import { attr } from '../package/query.ts';
import { NS } from '../package/namespaces.ts';
import { relsPartName, type PackagePart, type XlsxPackage } from '../package/package.ts';
import { isRefusal, refused, type PreviewRefusal } from './preview-cache.ts';
import { addressTarget, writtenRelationships, writtenTarget } from './written-relationships.ts';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';

/** The relationship types that a preview follows (ECMA-376 Part 1, 14.2 and 12.3.2). */
export const PREVIEW_REL = Object.freeze({
  chart: `${R}chart`,
  chartsheet: `${R}chartsheet`,
  drawing: `${R}drawing`,
  diagramData: `${R}diagramData`,
  diagramLayout: `${R}diagramLayout`,
  diagramStyle: `${R}diagramQuickStyle`,
  diagramColors: `${R}diagramColors`,
  /**
   * The drawing that a producer stores as the fallback picture of a diagram. ECMA-376 does not
   * define it: the data model names it in an extension of its `dgm:extLst`.
   */
  diagramDrawing: 'http://schemas.microsoft.com/office/2007/relationships/diagramDrawing',
});

/** The namespaces of the objects that a preview reads. */
export const PREVIEW_NS = Object.freeze({
  chart: NS.c,
  diagram: 'http://schemas.openxmlformats.org/drawingml/2006/diagram',
  /** The namespace of the fallback drawing of a diagram (an extension, see `diagramDrawing`). */
  diagramDrawing: 'http://schemas.microsoft.com/office/drawing/2008/diagram',
});

/** The longest `a:graphicData/@uri` that a target keeps. */
const MAX_URI = 256;

/** A part that a relationship names, resolved and checked. */
export interface RelatedPart {
  readonly partName: string;
  readonly part: PackagePart;
}

/**
 * The part that the relationship `id` of `source` names, or the refusal: the id is missing, no
 * relationship or more than one has it (also one that does not resolve), the relationship is
 * external, its type is not one of `types`, or its target is not a part of the package. The
 * relationships part is read once and indexed by id (`written-relationships.ts`), so a lookup
 * resolves only its own target.
 */
export function relatedPart(
  pkg: XlsxPackage,
  source: string,
  id: string | undefined,
  types: readonly string[]
): RelatedPart | PreviewRefusal {
  if (id === undefined || id.length === 0) return refused('unreadable', source);
  const rels = writtenRelationships(pkg, source);
  if (rels === undefined) return refused('unreadable', relsPartName(source));
  const same = rels.byId.get(id) ?? [];
  if (same.length === 0) return refused('missing-relationship', source);
  if (same.length > 1) return refused('duplicate-relationship', source);
  const found = same[0]!;
  if (!found.valid) return refused('unreadable', source);
  if (found.external) return refused('external', source);
  if (addressTarget(found)) return refused('unreadable', source);
  const target = writtenTarget(pkg, source, found);
  if (!types.includes(found.type)) return refused('wrong-type', target ?? source);
  const part = target === undefined ? undefined : pkg.parts.get(target);
  if (!part) return refused('missing-part', target ?? found.target);
  return { partName: part.partName, part };
}

/** What a graphic frame refers to. */
export type FrameTarget =
  | { readonly kind: 'chart'; readonly chart: RelatedPart }
  | {
      readonly kind: 'diagram';
      /**
       * The package and the drawing part that resolved the frame. The fallback drawing of a
       * diagram is a relationship of this drawing part (`diagram-preview.ts`), so the preview
       * reads it from the owner, never from another package.
       */
      readonly owner: { readonly pkg: XlsxPackage; readonly drawingPart: string };
      readonly data: RelatedPart;
      /** The other three parts, each resolved or refused. A preview needs only the data part. */
      readonly layout: RelatedPart | PreviewRefusal;
      readonly style: RelatedPart | PreviewRefusal;
      readonly colors: RelatedPart | PreviewRefusal;
    }
  /** An object of another kind: core keeps it and does not read it. */
  | { readonly kind: 'other'; readonly uri: string }
  | PreviewRefusal;

/** The only child of `el` with the name, or undefined when it has none or more than one. */
export function single(el: Element | undefined, ns: string, local: string): Element | undefined {
  let found: Element | undefined;
  for (const c of el?.children ?? []) {
    if (c.type !== 'element' || c.ns !== ns || c.local !== local) continue;
    if (found) return undefined;
    found = c;
  }
  return found;
}

/** The target of a graphic frame (`xdr:graphicFrame`) of the drawing part `drawingPart`. */
export function graphicFrameTarget(
  pkg: XlsxPackage,
  drawingPart: string,
  frame: Element
): FrameTarget {
  // `a:graphic` holds one `a:graphicData`, and that holds one reference for a chart or a
  // diagram. A frame with two cannot say which one it means, so it is refused, never read as
  // its first.
  const data = single(single(frame, NS.a, 'graphic'), NS.a, 'graphicData');
  const uri = attr(data, 'uri');
  if (!data || uri === undefined) return refused('unreadable', drawingPart);
  if (uri === PREVIEW_NS.chart) {
    const ref = single(data, NS.c, 'chart');
    if (!ref) return refused('unreadable', drawingPart);
    const chart = relatedPart(pkg, drawingPart, attr(ref, 'r:id'), [PREVIEW_REL.chart]);
    return isRefusal(chart) ? chart : { kind: 'chart', chart };
  }
  if (uri === PREVIEW_NS.diagram) {
    const ids = single(data, PREVIEW_NS.diagram, 'relIds');
    if (!ids) return refused('unreadable', drawingPart);
    const rel = (name: string, type: string) =>
      relatedPart(pkg, drawingPart, attr(ids, { ns: NS.r, local: name }), [type]);
    const dm = rel('dm', PREVIEW_REL.diagramData);
    if (isRefusal(dm)) return dm;
    return {
      kind: 'diagram',
      owner: { pkg, drawingPart },
      data: dm,
      layout: rel('lo', PREVIEW_REL.diagramLayout),
      style: rel('qs', PREVIEW_REL.diagramStyle),
      colors: rel('cs', PREVIEW_REL.diagramColors),
    };
  }
  return { kind: 'other', uri: uri.slice(0, MAX_URI) };
}
