// The frames of a chart sheet (change `workbook-diagrams`, task 1.3; design "Coverage by
// object": a chart sheet is a surface of its own). A Chartsheet part (ECMA-376 Part 1, 12.3.2)
// holds `x:chartsheet` (`CT_Chartsheet`, 18.3.1.12), whose required `x:drawing` (`CT_Drawing`,
// 18.3.1.36) names a relationship to a Drawings part (12.3.8). That part is an `xdr:wsDr`
// (20.5.2.35), usually with one `xdr:absoluteAnchor` (20.5.2.1) that holds the chart frame.
//
// The reader reads the chart sheet part through the preview cache, so it decodes it once, within
// the limits, and only when a caller asks for its frames. `CT_Chartsheet` holds exactly one
// `x:drawing`: a part with two is refused, never read through its first. The reader takes at most
// `MAX_CHART_SHEET_ANCHORS` anchors: it loops over the children directly, stops at the first
// anchor past the limit, and sets `truncated`. `visibleAnchors` counts the anchors that it
// examines, that one included, and `framesResolved` the frames that it resolves.

import type { Element } from '../package/tree.ts';
import { attr } from '../package/query.ts';
import { NS } from '../package/namespaces.ts';
import { partOf, type XlsxPackage } from '../package/package.ts';
import {
  isRefusal,
  refused,
  type DrawingPreviewCache,
  type PreviewRefusal,
} from './preview-cache.ts';
import {
  graphicFrameTarget,
  PREVIEW_REL,
  relatedPart,
  single,
  type FrameTarget,
} from './frame-target.ts';

// Defined as `true` in the package build, so each count below is dead code there
// (`preview-cache.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

/** The most anchors that a chart sheet read takes from its drawing part. */
export const MAX_CHART_SHEET_ANCHORS = 64;
const ANCHORS = new Set(['twoCellAnchor', 'oneCellAnchor', 'absoluteAnchor']);

export interface ChartSheetFrame {
  /** The position of the anchor in the drawing part. */
  readonly index: number;
  readonly target: FrameTarget;
}

export interface ChartSheetFrames {
  readonly drawingPart: string;
  readonly frames: readonly ChartSheetFrame[];
  /** The drawing part holds more anchors than the read takes. */
  readonly truncated: boolean;
}

/** The graphic frame that an anchor holds, or undefined. */
function frameOf(anchor: Element): Element | undefined {
  for (const c of anchor.children)
    if (c.type === 'element' && c.ns === NS.xdr && c.local === 'graphicFrame') return c;
  return undefined;
}

/**
 * The graphic frames of the chart sheet part `sheetPart`, each with its target, or the refusal:
 * the part or its drawing cannot be read. A frame whose anchor sits inside
 * `mc:AlternateContent` is read through its `mc:Fallback`, as the grid reads anchors.
 */
export function chartSheetFrames(
  pkg: XlsxPackage,
  cache: DrawingPreviewCache,
  sheetPart: string
): ChartSheetFrames | PreviewRefusal {
  const part = partOf(pkg, sheetPart);
  if (!part) return refused('missing-part', sheetPart);
  const xml = cache.xml(part);
  if (isRefusal(xml)) return xml;
  if (xml.root.ns !== NS.x || xml.root.local !== 'chartsheet')
    return refused('wrong-root', sheetPart);
  const owner = single(xml.root, NS.x, 'drawing');
  if (!owner) return refused('unreadable', sheetPart);
  const id = attr(owner, 'r:id');
  const drawing = relatedPart(pkg, part.partName, id, [PREVIEW_REL.drawing]);
  if (isRefusal(drawing)) return drawing;
  const tree = cache.xml(drawing.part);
  if (isRefusal(tree)) return tree;
  if (tree.root.ns !== NS.xdr || tree.root.local !== 'wsDr')
    return refused('wrong-root', drawing.partName);
  const anchors: Element[] = [];
  let truncated = false;
  // Anchors examined: the anchors taken, and the one past the limit that shows the overflow.
  let examined = 0;
  /** Take `el` when it is an anchor; false when the limit stops the read. */
  const take = (el: Element): boolean => {
    if (el.ns !== NS.xdr || !ANCHORS.has(el.local)) return true;
    examined += 1;
    if (anchors.length >= MAX_CHART_SHEET_ANCHORS) {
      truncated = true;
      return false;
    }
    anchors.push(el);
    return true;
  };
  /** Read a child of the drawing, through the `mc:Fallback` of a wrapper. */
  const read = (el: Element): boolean => {
    if (el.ns !== NS.mc || el.local !== 'AlternateContent') return take(el);
    const fallback = single(el, NS.mc, 'Fallback');
    for (const inner of fallback?.children ?? [])
      if (inner.type === 'element' && !take(inner)) return false;
    return true;
  };
  for (const el of tree.root.children) if (el.type === 'element' && !read(el)) break;
  const frames: ChartSheetFrame[] = [];
  anchors.forEach((anchor, index) => {
    const frame = frameOf(anchor);
    if (!frame) return;
    if (typeof __XLSX_SHIPPING__ === 'undefined') cache.count('framesResolved');
    frames.push({ index, target: graphicFrameTarget(pkg, drawing.partName, frame) });
  });
  if (typeof __XLSX_SHIPPING__ === 'undefined') cache.count('visibleAnchors', examined);
  return { drawingPart: drawing.partName, frames, truncated };
}
