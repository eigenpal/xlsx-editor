// Work check `drawing.preview` (openspec/changes/workbook-pro-modules/work-checks.md, step
// `chart-read`): count visible anchors, decoded objects, retained preview bytes, and unresolved
// bindings. The fault to reject: decode every offscreen object after a selection change.

import { beforeAll, describe, expect, test } from 'bun:test';
import {
  chartSpace,
  chartWorkbook,
  drawingPreviewCase,
  salesBars,
} from '../../../../../scripts/fixtures/drawing-preview-cases.ts';
import { buildXlsx } from '../../../../../scripts/fixtures/builder.ts';
import { binaryPartOf, readXlsx, type XlsxPackage } from '../../store/package/package.ts';
import { DrawingPreviewCache, type DrawingPreviewWork } from '../../store/drawing-preview/index.ts';
import { layoutSheet } from '../sheet-layout.ts';
import { sheetDrawings, type DrawingLayout } from '../drawings.ts';
import { framePreviews } from '../frame-previews.ts';
import { PRINT_PROFILE } from '../metrics.ts';
import type { TextMeasurer } from '../text/measurer.ts';
import { substituteMeasurer } from './test-fonts.ts';
import { workbookTheme } from '../../cascade/index.ts';
import { workbookIndex } from '../../store/workbook/workbook-index.ts';
import { WorkbookDocumentStore } from '../../store/store/document-store.ts';

let measurer: TextMeasurer;
beforeAll(async () => {
  measurer = await substituteMeasurer();
});

const DRAWING = '/xl/drawings/drawing1.xml';

function opened(name: string): XlsxPackage {
  const read = readXlsx(buildXlsx(drawingPreviewCase(name).workbook()));
  if (!read.ok) throw new Error('read');
  return read.pkg;
}

/** The drawings that a layout of the window at `scrollY` points keeps. */
function visible(pkg: XlsxPackage, scrollY = 0): DrawingLayout[] {
  const layout = layoutSheet(
    pkg,
    'Data',
    { width: 600, height: 400, scrollX: 0, scrollY },
    { measurer, profile: PRINT_PROFILE }
  )!;
  return layout.panes.flatMap((p) => p.drawings);
}

/**
 * The check of the work case: a preview pass decodes no more parts than it has visible frames,
 * and a pass over frames that it already read decodes nothing.
 */
function previewWorkProblem(
  before: Readonly<DrawingPreviewWork>,
  after: Readonly<DrawingPreviewWork>,
  visibleFrames: number,
  known: boolean
): string | undefined {
  const decoded = after.decodedObjects - before.decodedObjects;
  if (decoded > visibleFrames) return `decoded ${decoded} parts for ${visibleFrames} frames`;
  if (known && decoded > 0) return `decoded ${decoded} parts for frames that it already read`;
  return undefined;
}

describe('previews of the visible frames', () => {
  test('read the visible chart only, and nothing again after a selection change', () => {
    const pkg = opened('chart-frame');
    const cache = new DrawingPreviewCache();
    const first = visible(pkg);
    expect(first.map((d) => d.index)).toEqual([0]);
    const start = cache.work();
    const previews = framePreviews(pkg, DRAWING, first, cache);
    expect(previews).toHaveLength(1);
    expect(previews[0]).toMatchObject({ kind: 'chart', index: 0, name: 'Chart 2' });
    const chartBytes = binaryPartOf(pkg, '/xl/charts/chart1.xml')!.byteLength;
    const afterOpen = cache.work();
    expect(afterOpen).toMatchObject({
      visibleAnchors: 1,
      framesResolved: 1,
      decodedObjects: 1,
      decodedBytes: chartBytes,
      unresolvedBindings: 0,
    });
    expect(cache.retainedBytes()).toBe(chartBytes);
    expect(previewWorkProblem(start, afterOpen, 1, false)).toBeUndefined();

    // A selection change lays out the same window again.
    const again = framePreviews(pkg, DRAWING, visible(pkg), cache);
    expect(again[0]).toEqual(previews[0]!);
    const afterSelect = cache.work();
    expect(previewWorkProblem(afterOpen, afterSelect, 1, true)).toBeUndefined();
    expect(afterSelect.decodedObjects).toBe(1);
    expect(afterSelect.cacheHits).toBe(1);
  });

  test('read the offscreen chart only when the window reaches it', () => {
    const pkg = opened('chart-frame');
    const cache = new DrawingPreviewCache();
    framePreviews(pkg, DRAWING, visible(pkg), cache);
    // Row 401 is far below the first window.
    const far = visible(pkg, layoutGeometry(pkg).rows.offsetOf(400));
    expect(far.map((d) => d.index)).toEqual([1]);
    const before = cache.work();
    const previews = framePreviews(pkg, DRAWING, far, cache);
    expect(previews[0]).toMatchObject({
      kind: 'chart',
      chart: { unresolved: 1, externalData: true },
    });
    const after = cache.work();
    expect(previewWorkProblem(before, after, 1, false)).toBeUndefined();
    expect(after).toMatchObject({ decodedObjects: 2, unresolvedBindings: 1 });
  });

  test('do no decode and build no model on a warm pass, also after an edit of a cell', () => {
    const pkg = opened('chart-frame');
    const cache = new DrawingPreviewCache();
    const first = framePreviews(pkg, DRAWING, visible(pkg), cache);
    expect(cache.work()).toMatchObject({ decodedObjects: 1, modelsBuilt: 1 });
    cache.resetWork();
    framePreviews(pkg, DRAWING, visible(pkg), cache);
    expect(cache.work()).toMatchObject({ decodedObjects: 0, modelsBuilt: 0, cacheHits: 1 });
    // A value edit replaces the worksheet part only: the chart part keeps its identity, so the
    // cache keeps its entry through `prune`, and the next pass is warm.
    const store = new WorkbookDocumentStore(pkg);
    expect(
      store.transact([
        { op: 'setCellValue', sheet: 'Data', ref: 'B2', value: { type: 'number', value: 11 } },
      ]).ok
    ).toBe(true);
    cache.prune(store.package);
    expect(cache.size()).toBe(1);
    cache.resetWork();
    const after = framePreviews(store.package, DRAWING, visible(store.package), cache);
    expect(cache.work()).toMatchObject({ decodedObjects: 0, modelsBuilt: 0, cacheHits: 1 });
    // The stored preview is the same object, and still `stored`: the edit did not refresh it.
    expect(after[0]).toEqual(first[0]!);
  });

  test('negative control: the check rejects a pass that decodes every offscreen frame', () => {
    const pkg = opened('chart-frame');
    const cache = new DrawingPreviewCache();
    framePreviews(pkg, DRAWING, visible(pkg), cache);
    const before = cache.work();
    // The fault: on a selection change, read every anchor of the part, not the visible ones.
    const index = workbookIndex(pkg)!;
    const all = sheetDrawings(pkg, DRAWING, layoutGeometry(pkg), workbookTheme(pkg, index));
    expect(all).toHaveLength(2);
    framePreviews(pkg, DRAWING, all, cache);
    const after = cache.work();
    expect(previewWorkProblem(before, after, visible(pkg).length, true)).toBe(
      'decoded 1 parts for frames that it already read'
    );
  });

  test('give a labelled placeholder for an object that core does not read', () => {
    const pkg = opened('chart-fallback');
    const cache = new DrawingPreviewCache();
    const shown = visible(pkg);
    // The extension chart lays out as its fallback shape; the other frame as a frame.
    expect(shown.map((d) => d.kind)).toEqual(['shape', 'unsupported']);
    expect(framePreviews(pkg, DRAWING, shown, cache)).toEqual([
      {
        index: 1,
        name: 'Object 6',
        kind: 'placeholder',
        reason: 'other-object',
        uri: 'urn:example:object',
      },
    ]);
    expect(cache.work().decodedObjects).toBe(0);
  });

  test('read diagrams, and keep a diagram with no fallback distinct', () => {
    const pkg = opened('diagram');
    const previews = framePreviews(pkg, DRAWING, visible(pkg), new DrawingPreviewCache());
    expect(previews.map((p) => (p.kind === 'diagram' ? p.diagram.fallback : p.kind))).toEqual([
      { partName: '/xl/diagrams/drawing1.xml' },
      'absent',
    ]);
  });

  test('read one anchor once when two panes show it', () => {
    const pkg = opened('chart-frame');
    const cache = new DrawingPreviewCache();
    const once = visible(pkg);
    const previews = framePreviews(pkg, DRAWING, [...once, ...once], cache);
    expect(previews).toHaveLength(1);
    expect(cache.work().visibleAnchors).toBe(1);
  });
});

function layoutGeometry(pkg: XlsxPackage) {
  return layoutSheet(
    pkg,
    'Data',
    { width: 600, height: 400, scrollX: 0, scrollY: 0 },
    { measurer, profile: PRINT_PROFILE }
  )!.geometry;
}

describe('a pass over more visible charts than the entry limit', () => {
  test('a repeated pass decodes only the charts past the limit, and evicts nothing', () => {
    const chart = chartSpace(salesBars);
    const wb = chartWorkbook(
      Array.from({ length: 6 }, (_, i) => [`chart${i + 1}.xml`, chart] as const),
      { spacing: 0 }
    );
    const read = readXlsx(buildXlsx(wb));
    if (!read.ok) throw new Error('read');
    const frames = visible(read.pkg);
    expect(frames.length).toBe(6);
    const cache = new DrawingPreviewCache({ maxEntries: 4 });
    framePreviews(read.pkg, DRAWING, frames, cache);
    for (let pass = 0; pass < 3; pass += 1) {
      cache.resetWork();
      framePreviews(read.pkg, DRAWING, visible(read.pkg), cache);
      expect(cache.work()).toMatchObject({ cacheHits: 4, decodedObjects: 2, evictions: 0 });
    }
  });
});
