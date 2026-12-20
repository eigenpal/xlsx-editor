// Runtime evidence for the reads of the worksheet layout (`layout/sheet-layout.ts`): the layout
// of the visible window (`layoutSheet`) and the reader of the text that `General` shows
// (`shownGeneralReader`) both open their context in `sheetContext`, which reads the workbook
// index, the sheet index and its cell keys in order (`layout/row-keys.ts#sortedKeys`), the cell
// formats and the shared strings. Each site has a positive check and a fault control with another
// outcome. The measurer is a fixed one of this module, so the result is the same on every
// machine: each UTF-16 unit is half an em wide, and a digit is 0.55 em.
//
// The content, by ECMA-376 Part 1: the column width `x:col/@width` in characters of the maximum
// digit width (18.3.1.13, `CT_Col`), a number cell with the `General` format (18.8.30,
// `CT_NumFmt`, number format 0), and a shared string cell `x:c/@t="s"` (18.3.1.4, `CT_Cell`).

import { c, row, type FixtureWorkbook } from '../../fixtures/builder.ts';
import type { XlsxPackage } from '../../../packages/core/src/store/package/package.ts';
import { PRINT_PROFILE } from '../../../packages/core/src/layout/metrics.ts';
import { layoutSheet, shownGeneralReader } from '../../../packages/core/src/layout/sheet-layout.ts';
import type {
  FontRequest,
  ResolvedFace,
  TextMeasurer,
} from '../../../packages/core/src/layout/text/measurer.ts';
import { consumerId, sheet, type StoreCase } from './kit.ts';

const LAYOUT = 'layout/sheet-layout.ts';
const READERS = [
  'layout.sortedKeys',
  'store.sharedStringItems',
  'store.sheetIndex',
  'store.styleLists',
  'store.workbookIndex',
] as const;
const idsOf = (symbol: string) => READERS.map((reader) => consumerId(LAYOUT, symbol, reader, 1));
const CONTEXT_IDS = idsOf('sheetContext');
const LAYOUT_IDS = idsOf('layoutSheet');
const READER_IDS = idsOf('shownGeneralReader');

/** The consumer IDs of the layout, each with the calls that every record must show. */
export const LAYOUT_CONSUMERS: Readonly<Record<string, readonly string[]>> = Object.fromEntries([
  ...[...CONTEXT_IDS, ...LAYOUT_IDS].map((id) => [id, ['layoutSheet', 'sheetIndexBuilds']]),
  ...READER_IDS.map((id) => [id, ['shownGeneralReader', 'sheetIndexBuilds']]),
]);

/** Half an em for each unit, 0.55 em for a digit; one face for every request. */
export const FIXED_MEASURER: TextMeasurer = {
  resolve: (request: FontRequest): ResolvedFace => ({
    id: 'fixed',
    family: request.family,
    bold: request.bold,
    italic: request.italic,
    synthBold: false,
    synthItalic: false,
    substituted: false,
    metrics: {
      ascent: 0.8,
      descent: 0.2,
      lineGap: 0,
      underlinePosition: -0.1,
      underlineThickness: 0.05,
    },
  }),
  advances: (_face, text) => {
    const out = new Float64Array(text.length);
    for (let i = 0; i < text.length; i += 1) {
      const code = text.charCodeAt(i);
      out[i] = code >= 48 && code <= 57 ? 0.55 : 0.5;
    }
    return out;
  },
};
const OPTIONS = { measurer: FIXED_MEASURER, profile: PRINT_PROFILE };

/** A number in A1 and a shared string in B1; column A is `width` characters wide. */
const layoutBook = (width: number): FixtureWorkbook => ({
  sheets: [
    {
      ...sheet('S', row(1, [c('A1', 3.14159265358), c('B1', 0, { t: 's' })])),
      cols: `<cols><col min="1" max="1" width="${width}" customWidth="1"/></cols>`,
    },
  ],
  strings: ['label'],
});

/** The text of each text box of each pane, by cell. */
function texts(layout: ReturnType<typeof layoutSheet>): string[] {
  if (!layout) return [];
  return layout.panes.flatMap((p) =>
    p.texts.map(
      (t) =>
        `${t.row},${t.col}:${t.shownText ?? t.text.lines.flatMap((l) => l.spans.map((s) => s.text)).join('')}`
    )
  );
}

/** The layout of a window of 400 by 100 points at the top left. */
const layoutRun: StoreCase['run'] = ([pkg], call) =>
  texts(
    call('layoutSheet', (p: XlsxPackage, name: string, width: number, height: number) =>
      layoutSheet(p, name, { width, height, scrollX: 0, scrollY: 0 }, OPTIONS)
    )(pkg!, 'S', 400, 100)
  );

/** The text that `General` shows in A1 and in B1 (a string, so none). */
const readerRun: StoreCase['run'] = ([pkg], call) => {
  const read = call('shownGeneralReader', (p: XlsxPackage, name: string) =>
    shownGeneralReader(p, name, OPTIONS)
  )(pkg!, 'S');
  return [read(0, 0) ?? null, read(0, 1) ?? null];
};

export const LAYOUT_CASES: readonly StoreCase[] = [
  {
    check: 'layout.sheet.wide-column',
    ids: [...CONTEXT_IDS, ...LAYOUT_IDS],
    books: [layoutBook(20)],
    expected: {
      result: ['0,0:3.141592654', '0,1:label'],
      work: { sheetIndexBuilds: 1 },
    },
    run: layoutRun,
  },
  {
    check: 'layout.sheet.narrow-column',
    ids: [...CONTEXT_IDS, ...LAYOUT_IDS],
    books: [layoutBook(4)],
    expected: {
      result: ['0,0:3.1', '0,1:label'],
      work: { sheetIndexBuilds: 1 },
    },
    run: layoutRun,
  },
  {
    check: 'layout.general.wide-column',
    ids: READER_IDS,
    books: [layoutBook(20)],
    expected: {
      result: ['3.141592654', null],
      work: { sheetIndexBuilds: 1 },
    },
    run: readerRun,
  },
  {
    check: 'layout.general.narrow-column',
    ids: READER_IDS,
    books: [layoutBook(4)],
    expected: {
      result: ['3.1', null],
      work: { sheetIndexBuilds: 1 },
    },
    run: readerRun,
  },
];
