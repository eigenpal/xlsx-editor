// Charts, a chart sheet, a drawing fallback, a diagram, a shared chart, and unknown extensions as
// save fixtures (change `workbook-diagrams`, tasks 1.2 to 1.4). Each one comes from a case of
// `drawing-preview-cases.ts`. The cases are stored-only: no external target, no external data,
// no embedded package, object, or control, and no refresh. The fixtures are not rendered, so they
// have no reference PDF, and they live in `fixtures/drawing/`, outside `FIXTURES`, as the pivot
// table reports live in `fixtures/pivot/`. The rendered fixtures of each chart family and diagram
// layout (task 2.2) are separate.
//
// The parts follow ECMA-376 Part 1: Drawings Part (12.3.8), Chartsheet Part (12.3.2), Chart Part
// (14.2.1), and the diagram parts (14.2.3 to 14.2.6). The diagram frame names each part by the
// relationship type that `dgm:relIds` (`CT_RelIds`, 21.4.2.22) requires, and its parent-of
// connections (`ST_CxnType`, 21.4.7.23) make a tree. The case `diagram` of the builder holds a
// cycle and a layout relationship of the wrong type on purpose, so it stays with the unit
// controls. So does the case `chart-frame`, whose chart has external data.
//
// The edit of each fixture writes a number in `Data!A8`. The cell is visible and empty, every
// anchor on `Data` starts right of column A, and no chart range holds the cell.

import { join } from 'node:path';
import type { FixtureWorkbook } from './builder.ts';
import type { Fixture } from './catalog.ts';
import {
  dataSheet,
  diagramFrame,
  diagramModel,
  diagramParts,
  drawingPreviewCase,
  fallbackDrawing,
  PREVIEW_RELS,
  PREVIEW_TYPES,
  relsXml,
  twoCell,
} from './drawing-preview-cases.ts';

/** The folder of the drawing fixtures, relative to the repository root. */
export const DRAWING_FIXTURE_DIR = join('fixtures', 'drawing');

/** The edit of every drawing fixture. */
export const DRAWING_EDIT = { sheet: 'Data', ref: 'A8', value: 42 } as const;

/** One diagram with its four parts, a fallback drawing, and a tree of parent-of connections. */
function diagramWorkbook(): FixtureWorkbook {
  return {
    sheets: [
      dataSheet({
        anchors: twoCell([4, 1], [9, 10], diagramFrame(2, 'rId1', 'rId2', 'rId3', 'rId4')),
      }),
    ],
    extraParts: [
      [
        '/xl/drawings/_rels/drawing1.xml.rels',
        '',
        relsXml([
          ['rId1', PREVIEW_RELS.diagramData, '../diagrams/data1.xml'],
          ['rId2', PREVIEW_RELS.diagramLayout, '../diagrams/layout1.xml'],
          ['rId3', PREVIEW_RELS.diagramStyle, '../diagrams/quickStyle1.xml'],
          ['rId4', PREVIEW_RELS.diagramColors, '../diagrams/colors1.xml'],
          ['rId5', PREVIEW_RELS.diagramDrawing, '../diagrams/drawing1.xml'],
        ]),
      ],
      ...diagramParts(1, diagramModel('rId5', { acyclic: true })),
      ['/xl/diagrams/drawing1.xml', PREVIEW_TYPES.diagramDrawing, fallbackDrawing],
    ],
  };
}

export const DRAWING_FIXTURES: readonly Fixture[] = [
  {
    name: 'drawing-chart-shared',
    purpose:
      'A bar chart with a sparse stored cache and a literal series, related from the drawings of two sheets, keeps its part through a numeric edit.',
    workbook: drawingPreviewCase('shared-chart').workbook,
    edits: [DRAWING_EDIT],
  },
  {
    name: 'drawing-chart-sheet',
    purpose:
      'A chart sheet whose drawing holds one absolute anchor with a pie chart of literal data keeps its parts through a numeric edit.',
    workbook: drawingPreviewCase('chart-sheet').workbook,
    edits: [DRAWING_EDIT],
  },
  {
    name: 'drawing-chart-fallback',
    purpose:
      'An extension chart in markup-compatibility content with a fallback shape, and a frame of an unknown object, keep their parts through a numeric edit.',
    workbook: drawingPreviewCase('chart-fallback').workbook,
    edits: [DRAWING_EDIT],
  },
  {
    name: 'drawing-unknown-extension',
    purpose:
      'A chart with an unknown extension, and a drawing with an unknown relationship to a binary part, keep both through a numeric edit.',
    workbook: drawingPreviewCase('unknown-extension').workbook,
    edits: [DRAWING_EDIT],
  },
  {
    name: 'drawing-diagram',
    purpose:
      'A diagram with its four parts, a tree of nodes, and a fallback drawing keeps every part through a numeric edit.',
    workbook: diagramWorkbook,
    edits: [DRAWING_EDIT],
  },
];
