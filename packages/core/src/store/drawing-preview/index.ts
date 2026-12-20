// Stored previews of charts, chart sheets, and diagrams (change `workbook-diagrams`, task 1.3).
// Internal to core until the preview paint (task 2.1) puts them on an entry point.

export {
  DRAWING_PREVIEW_LIMITS,
  DrawingPreviewCache,
  isRefusal,
  type DrawingPreviewLimits,
  type DrawingPreviewWork,
  type PreviewRefusal,
  type PreviewRefusalReason,
} from './preview-cache.ts';
export {
  graphicFrameTarget,
  PREVIEW_NS,
  PREVIEW_REL,
  relatedPart,
  type FrameTarget,
  type RelatedPart,
} from './frame-target.ts';
export {
  chartPreview,
  type ChartPreview,
  type SeriesPreview,
  type StoredPoint,
  type StoredValues,
} from './chart-preview.ts';
export { diagramPreview, type DiagramPreview } from './diagram-preview.ts';
export { chartSheetFrames, type ChartSheetFrame, type ChartSheetFrames } from './chart-sheet.ts';
