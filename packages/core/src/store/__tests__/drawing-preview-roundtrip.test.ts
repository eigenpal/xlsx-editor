// Round trips of the drawing preview cases (change `workbook-diagrams`, tasks 1.2 and 1.3):
// open, save, and reopen with no edit, and with a cell edit, keep every chart, chart sheet,
// diagram, fallback, shared, and unknown part. Reading the previews changes nothing. Core does
// this with no optional package: the preview modules import core and the OOXML layer only.

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { DRAWING_PREVIEW_CASES } from '../../../../../scripts/fixtures/drawing-preview-cases.ts';
import { buildXlsx } from '../../../../../scripts/fixtures/builder.ts';
import {
  packageFingerprints,
  readXlsx,
  relationshipsOf,
  xmlPartOf,
  type XlsxPackage,
} from '../package/package.ts';
import { saveXlsx } from '../package-write/save.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import type { Element } from '../package/tree.ts';
import {
  chartPreview,
  chartSheetFrames,
  diagramPreview,
  DrawingPreviewCache,
  graphicFrameTarget,
  isRefusal,
} from '../drawing-preview/index.ts';

function read(bytes: Uint8Array): XlsxPackage {
  const r = readXlsx(bytes);
  if (!r.ok) throw new Error(JSON.stringify(r.error));
  return r.pkg;
}

/** The fingerprints of every part of a package but `skip`. */
function fingerprints(pkg: XlsxPackage, skip: readonly string[] = []): Map<string, string> {
  const out = new Map(packageFingerprints(pkg));
  for (const name of skip) out.delete(name);
  return out;
}

/** Read every preview that a package holds, through one cache. */
function readAllPreviews(pkg: XlsxPackage): number {
  const cache = new DrawingPreviewCache();
  let read = 0;
  for (const name of pkg.parts.keys()) {
    if (name.startsWith('/xl/chartsheets/') && !name.includes('_rels')) {
      const frames = chartSheetFrames(pkg, cache, name);
      if (!isRefusal(frames))
        for (const f of frames.frames)
          if (!isRefusal(f.target) && f.target.kind === 'chart') {
            chartPreview(cache, f.target.chart);
            read += 1;
          }
      continue;
    }
    const root = name.startsWith('/xl/drawings/') ? xmlPartOf(pkg, name)?.root : undefined;
    if (!root) continue;
    const walk = (el: Element, depth: number) => {
      for (const c of el.children) {
        if (c.type !== 'element' || depth > 6) continue;
        if (c.local !== 'graphicFrame') {
          walk(c, depth + 1);
          continue;
        }
        const t = graphicFrameTarget(pkg, name, c);
        if (isRefusal(t) || t.kind === 'other') continue;
        if (t.kind === 'chart') chartPreview(cache, t.chart);
        else diagramPreview(cache, t);
        read += 1;
      }
    };
    walk(root, 0);
  }
  cache.dispose();
  return read;
}

describe.each(DRAWING_PREVIEW_CASES.map((c) => [c.name, c] as const))(
  'the drawing preview case %s',
  (_name, drawingCase) => {
    const original = read(buildXlsx(drawingCase.workbook()));

    test('saves and reopens with every part unchanged', () => {
      const reopened = read(saveXlsx(original));
      expect(fingerprints(reopened)).toEqual(fingerprints(original));
    });

    test('keeps the package unchanged when its previews are read', () => {
      const before = new Map(original.parts);
      const prints = fingerprints(original);
      readAllPreviews(original);
      expect(new Map(original.parts)).toEqual(before);
      for (const [name, part] of original.parts) expect(part).toBe(before.get(name)!);
      expect(fingerprints(original)).toEqual(prints);
    });

    test('keeps every drawing part through a cell edit, save, and reopen', () => {
      const store = new WorkbookDocumentStore(original);
      const r = store.transact([
        { op: 'setCellValue', sheet: 'Data', ref: 'B2', value: { type: 'number', value: 11 } },
      ]);
      expect(r.ok).toBe(true);
      const reopened = read(saveXlsx(store.package));
      // The edit writes its worksheet only.
      const sheet = '/xl/worksheets/sheet1.xml';
      expect(fingerprints(reopened).get(sheet)).not.toBe(fingerprints(original).get(sheet));
      expect(fingerprints(reopened, [sheet])).toEqual(fingerprints(original, [sheet]));
      // The stored previews still read as they were: the edit did not change a cache.
      expect(readAllPreviews(reopened)).toBe(readAllPreviews(original));
    });
  }
);

test('an edit leaves a stored cache as stored, never as current', () => {
  const original = read(buildXlsx(DRAWING_PREVIEW_CASES[0]!.workbook()));
  const store = new WorkbookDocumentStore(original);
  const edit = store.transact([
    { op: 'setCellValue', sheet: 'Data', ref: 'B2', value: { type: 'number', value: 99 } },
  ]);
  expect(edit.ok).toBe(true);
  const pkg = read(saveXlsx(store.package));
  const rel = relationshipsOf(pkg, '/xl/drawings/drawing1.xml').find((x) => x.id === 'rId1')!;
  const chart = chartPreview(new DrawingPreviewCache(), {
    partName: rel.target!,
    part: pkg.parts.get(rel.target!)!,
  });
  if (isRefusal(chart)) throw new Error(chart.reason);
  expect(chart.freshness).toBe('stored');
  expect(chart.series[0]!.values!.points[0]).toEqual({ idx: 0, value: 10 });
});

describe('the preview modules', () => {
  const core = resolve(dirname(new URL(import.meta.url).pathname), '../..');
  const ENTRIES = ['store/drawing-preview/index.ts', 'layout/frame-previews.ts'];

  test('import core and the OOXML layer only, never an optional package', () => {
    const seen = new Set<string>();
    const bare = new Set<string>();
    const queue = ENTRIES.map((e) => join(core, e));
    while (queue.length > 0) {
      const file = queue.pop()!;
      if (seen.has(file)) continue;
      seen.add(file);
      const text = readFileSync(file, 'utf8');
      for (const m of text.matchAll(/^\s*(?:import|export)[^'";]*?from\s+'([^']+)'/gm)) {
        const spec = m[1]!;
        if (spec.startsWith('.')) queue.push(resolve(dirname(file), spec));
        else bare.add(spec);
      }
    }
    expect([...bare].sort()).toEqual(['@eigenpal/ooxml-core']);
    for (const file of seen) expect(file.startsWith(core)).toBe(true);
  });
});
