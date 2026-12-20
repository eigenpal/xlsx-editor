// Compare row sizes against the unchanged base, using explicit line breaks.
// Include a real shared string alongside the wrapped formula so the cold and warm
// paths exercise x:sst (CT_Sst, ECMA-376 Part 1, 18.4.9).
import { sharedStringItems } from '../../../../packages/core/src/store/index.ts';
import { sharedStringListTestRecorder } from '../../../../packages/core/src/store/workbook/shared-string-list.ts';
import {
  gridMetrics,
  SCREEN_PROFILE,
  rowSize,
} from '../../../../packages/core/src/layout/metrics.ts';
import { sheetGeometry } from '../../../../packages/core/src/layout/grid-geometry.ts';
import {
  geometryWithResults,
  MAX_RESULT_ROWS,
  rowResultsTestRecorder,
} from '../../../../packages/core/src/layout/row-results.ts';
import {
  createHarfBuzzMeasurer,
  initializeHarfBuzz,
} from '../../../../packages/core/src/layout/text/harfbuzz-measurer.ts';
import type { TextMeasurer } from '../../../../packages/core/src/layout/text/measurer.ts';
import type { FormulaResultReader } from '../../../../packages/core/src/layout/formula-result.ts';
import { book, fonts, unpack } from './fixture.ts';
import { countProperty, type Probe } from './case.ts';

const LONG = { kind: 'string', text: 'a\nb\nc' } as const;
const ROWS = { top: 0, bottom: 0 };
type Fault = 'walk' | 'reused-view' | null;

function measure(bytes: Uint8Array, measurer: TextMeasurer, grow: boolean, fault: Fault) {
  const { pkg, index, sheet } = unpack(bytes);
  const metrics = gridMetrics(pkg, index, measurer, SCREEN_PROFILE);
  const base = sheetGeometry(sheet, metrics);
  const original = base.rows.sizeOf(0);
  const inputs = { pkg, index, measurer, profile: SCREEN_PROFILE, metrics };
  const items = sharedStringListTestRecorder();
  const work = rowResultsTestRecorder();
  const reads: string[] = [];
  let requests = 0;
  const restore = countProperty(index, 'sharedStringsPart', () => {
    requests++;
  });
  const reader = (long: boolean, view: object, rows = ROWS): FormulaResultReader =>
    Object.assign(
      (row: number, col: number, formula: boolean) => {
        reads.push(row + ':' + col + ':' + Number(formula));
        return formula ? (long ? LONG : null) : undefined;
      },
      { rows, view }
    );
  const layout = (read: FormulaResultReader) => geometryWithResults(sheet, base, inputs, read);
  items.reset();
  work.reset();
  try {
    const view = {};
    const before = layout(reader(!grow, view));
    const repeated = layout(reader(!grow, view));
    const next = layout(reader(grow, fault === 'reused-view' ? view : {}));
    if (fault === 'walk') sharedStringItems(pkg, index);
    const oversized = layout(reader(true, {}, { top: 0, bottom: MAX_RESULT_ROWS }));
    const three = rowSize(3 * metrics.defaultRowHeight, metrics);
    return {
      first: before.rows.sizeOf(0) === three,
      hit: before === repeated,
      next: next.rows.sizeOf(0) === three,
      returned: next === base,
      baseStable: original < three && base.rows.sizeOf(0) === original,
      sameOutside: base.rows.sizeOf(8) === next.rows.sizeOf(8),
      oversized: oversized === base,
      builds: work.builds,
      changed: work.changed,
      visited: work.visited,
      lists: items.builds,
      visits: items.visits,
      copies: items.copies,
      requests,
      reads,
    };
  } finally {
    restore();
    items.reset();
    work.reset();
  }
}

function expected(grow: boolean, fault: Fault) {
  const reused = fault === 'reused-view';
  const builds = reused ? 1 : 2;
  const next = reused ? !grow : grow;
  const reads = ['0:0:1', '0:1:0'];
  return {
    first: !grow,
    hit: true,
    next,
    returned: !next,
    baseStable: true,
    sameOutside: true,
    oversized: true,
    builds,
    changed: Number(!grow) + Number(!reused && grow),
    visited: builds,
    // One direct request, one rich-string check and one result read per build.
    // Fitting the shared string costs one additional read before reuse.
    lists: 1,
    visits: 2,
    copies: 0,
    requests: 3 * builds + 1 + Number(fault === 'walk'),
    reads: reused ? reads : [...reads, ...reads],
  };
}

export async function heightCases(): Promise<Probe[]> {
  await initializeHarfBuzz();
  const measurer = createHarfBuzzMeasurer(fonts());
  const bytes = book('wrapped');
  return [false, true].map((grow): Probe => {
    const goal = expected(grow, null);
    return {
      site: 'height',
      state: 'active',
      variant: grow ? 'grow' : 'shrink',
      books: [bytes],
      args: { grow, rows: ROWS, long: LONG, profile: SCREEN_PROFILE, max: MAX_RESULT_ROWS },
      expected: goal,
      actual: measure(bytes, measurer, grow, null),
      controls: (['walk', 'reused-view'] as const).map((fault) => ({
        name: fault,
        expected: expected(grow, fault),
        actual: measure(bytes, measurer, grow, fault),
      })),
    };
  });
}
