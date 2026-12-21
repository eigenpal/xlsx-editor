// The stored previews of the visible graphic frames of a worksheet (change `workbook-diagrams`,
// task 1.3; work check `drawing.preview`). Layout places every anchor (`drawings.ts`) and keeps
// the drawings that meet the window (`sheet-layout.ts`). This module reads the chart or diagram
// of those visible frames only, through a preview cache that the caller owns. A frame outside
// the window is never resolved and its parts are never decoded, so the cost depends on the
// visible frames, not on the drawing part.
//
// A frame previews as its chart, its diagram, or a labelled placeholder that names why it has no
// preview: an object that core does not read, or the refusal of a part. The placeholder keeps
// the missing preview distinct from a chart whose stored series is blank. The paint of these
// previews is task 2.1.

import type { XlsxPackage } from '../store/package/package.ts';
import {
  chartPreview,
  diagramPreview,
  graphicFrameTarget,
  isRefusal,
  type ChartPreview,
  type DiagramPreview,
  type DrawingPreviewCache,
  type PreviewRefusalReason,
} from '../store/drawing-preview/index.ts';
import { drawingObjectAt, type DrawingLayout } from './drawings.ts';

// Defined as `true` in the package build, so each count below is dead code there
// (`store/drawing-preview/preview-cache.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

interface FrameCommon {
  /** The anchor position in the drawing part (`DrawingLayout.index`). */
  readonly index: number;
  readonly name: string;
}

export type FramePreview =
  | (FrameCommon & { readonly kind: 'chart'; readonly chart: ChartPreview })
  | (FrameCommon & { readonly kind: 'diagram'; readonly diagram: DiagramPreview })
  | (FrameCommon & {
      readonly kind: 'placeholder';
      /** `other-object` for an object that core does not read, else the refusal. */
      readonly reason: PreviewRefusalReason | 'other-object';
      readonly uri?: string;
      readonly partName?: string;
    });

/**
 * The previews of the graphic frames among `visible`, the drawings that a layout pass kept for
 * its window, once for each anchor, in the order of `visible`. Each visible drawing counts as a
 * visible anchor of the cache, and each frame as a resolved frame.
 */
export function framePreviews(
  pkg: XlsxPackage,
  drawingPart: string | undefined,
  visible: readonly DrawingLayout[],
  cache: DrawingPreviewCache
): readonly FramePreview[] {
  if (!drawingPart) return [];
  // One pass: the parts that it reads are not evicted for another part of the same pass.
  cache.beginPass();
  const out: FramePreview[] = [];
  const done = new Set<number>();
  for (const d of visible) {
    // A drawing in two panes of a frozen window is one anchor.
    if (done.has(d.index)) continue;
    done.add(d.index);
    if (typeof __XLSX_SHIPPING__ === 'undefined') cache.count('visibleAnchors');
    if (d.kind !== 'unsupported' || d.element !== 'graphicFrame') continue;
    const object = drawingObjectAt(pkg, drawingPart, d.index);
    if (!object) continue;
    if (typeof __XLSX_SHIPPING__ === 'undefined') cache.count('framesResolved');
    const common = { index: d.index, name: d.name };
    const target = graphicFrameTarget(pkg, drawingPart, object);
    if (isRefusal(target)) {
      out.push({ ...common, kind: 'placeholder', reason: target.reason, ...partOf(target) });
      continue;
    }
    if (target.kind === 'other') {
      out.push({ ...common, kind: 'placeholder', reason: 'other-object', uri: target.uri });
      continue;
    }
    const preview =
      target.kind === 'chart' ? chartPreview(cache, target.chart) : diagramPreview(cache, target);
    if (isRefusal(preview))
      out.push({ ...common, kind: 'placeholder', reason: preview.reason, ...partOf(preview) });
    else if (preview.kind === 'chart') out.push({ ...common, kind: 'chart', chart: preview });
    else out.push({ ...common, kind: 'diagram', diagram: preview });
  }
  return out;
}

const partOf = (r: { readonly partName?: string }) =>
  r.partName === undefined ? {} : { partName: r.partName };
