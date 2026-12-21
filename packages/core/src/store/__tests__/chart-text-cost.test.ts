// The cost of XML white space in stored chart text (`drawing-preview/chart-preview.ts`). A point
// value (`c:v`, `ST_Xstring`, ECMA-376 Part 1, 21.2.2.222) can hold any run of spaces, and an
// index (`c:pt/@idx`, `xsd:unsignedInt`) collapses only XML white space at its ends. The reader
// trims each end once, so the work does not grow with the spaces inside a text.

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { readXlsx, type PackagePart } from '../package/package.ts';
import {
  DRAWING_PREVIEW_LIMITS,
  DrawingPreviewCache,
  chartPreview,
} from '../drawing-preview/index.ts';
import {
  trimXmlSpace,
  unsignedInt,
  xmlSpaceWork,
  type StoredPoint,
} from '../drawing-preview/chart-preview.ts';

const ROOT = join(dirname(new URL(import.meta.url).pathname), '../../../../..');
const CHART = '/xl/charts/chart1.xml';
const SIZES = [64, 1024, 8192] as const;

/** The text of the chart part of the committed fixture with a shared chart. */
function chartText(): string {
  const bytes = readFileSync(join(ROOT, 'fixtures/drawing/drawing-chart-shared.xlsx'));
  const read = readXlsx(new Uint8Array(bytes));
  if (!read.ok) throw new Error('the fixture does not open');
  const part = read.pkg.parts.get(CHART)!;
  if (part.kind !== 'binary') throw new Error('the reader keeps the chart part as bytes');
  return new TextDecoder().decode(part.bytes);
}

/** The first stored values point of the chart with `text` as its part, and the trim work. */
function firstPoint(text: string): { point: StoredPoint | undefined; reads: number } {
  const part = {
    kind: 'binary',
    partName: CHART,
    bytes: new TextEncoder().encode(text),
  } as PackagePart;
  const cache = new DrawingPreviewCache();
  cache.xml(part);
  xmlSpaceWork.reads = 0;
  const chart = chartPreview(cache, { partName: CHART, part });
  if ('reason' in chart) throw new Error(`the chart is refused: ${chart.reason}`);
  const values = chart.series[0]?.values;
  const point = values && 'points' in values ? values.points[0] : undefined;
  return { point, reads: xmlSpaceWork.reads };
}

describe('XML white space in stored chart text', () => {
  test('trims only XML white space at the ends, as before', () => {
    expect(trimXmlSpace(' \t\r\n12\n')).toBe('12');
    expect(trimXmlSpace('\u00a012')).toBe('\u00a012');
    expect(trimXmlSpace('   ')).toBe('');
    expect(unsignedInt(' 7\t')).toBe(7);
    expect(unsignedInt('\u00a07')).toBeUndefined();
    expect(unsignedInt(`7${' '.repeat(64)}8`)).toBeUndefined();
  });

  test('counts the space and the stopping character at each end', () => {
    for (const n of [0, ...SIZES]) {
      const spaces = ' '.repeat(n);
      for (const [text, reads] of [
        [spaces, n],
        [spaces + '1', n + 2],
        ['1' + spaces, n + 2],
        [spaces + '1' + spaces, n * 2 + 2],
      ] as const) {
        xmlSpaceWork.reads = 0;
        expect(trimXmlSpace(text)).toBe(text.trim());
        expect({ n, reads: xmlSpaceWork.reads }).toEqual({ n, reads });
      }
    }
  });

  test('reads each end once, whatever the spaces inside', () => {
    for (const n of SIZES) {
      xmlSpaceWork.reads = 0;
      expect(trimXmlSpace(`a${' '.repeat(n)}b`)).toBe(`a${' '.repeat(n)}b`);
      expect({ n, reads: xmlSpaceWork.reads }).toEqual({ n, reads: 2 });
      xmlSpaceWork.reads = 0;
      expect(unsignedInt(`1${' '.repeat(n)}2`)).toBeUndefined();
      expect({ n, reads: xmlSpaceWork.reads }).toEqual({ n, reads: 2 });
    }
  });

  test('a point value with spaces inside costs the same as a short one', () => {
    const text = chartText();
    // The first value of the numeric cache of the first series.
    const value = '<c:v>10</c:v>';
    expect(text).toContain(value);
    const base = firstPoint(text);
    for (const n of SIZES) {
      const spaced = `red${' '.repeat(n)}blue`;
      const read = firstPoint(text.replace(value, `<c:v>${spaced}</c:v>`));
      // A numeric cache keeps a value that is not a number as its text, untrimmed and cut.
      const max = DRAWING_PREVIEW_LIMITS.maxText;
      expect(read.point?.value).toBe(spaced.slice(0, max));
      expect(read.point?.cut === true).toBe(spaced.length > max);
      expect({ n, reads: read.reads }).toEqual({ n, reads: base.reads });
    }
  });

  test('a point index with spaces inside costs the same as a short one', () => {
    const text = chartText();
    const idx = text.match(/<c:pt idx="[^"]*"/)![0];
    const base = firstPoint(text.replace(idx, '<c:pt idx="12"'));
    for (const n of SIZES) {
      const read = firstPoint(text.replace(idx, `<c:pt idx="1${' '.repeat(n)}2"`));
      expect({ n, reads: read.reads }).toEqual({ n, reads: base.reads });
    }
  });
});
