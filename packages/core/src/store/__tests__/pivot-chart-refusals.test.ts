// A workbook with a pivot table and a chart that only relationships name (ECMA-376 Part 1,
// 12.3.11 Pivot Table Part, 12.3.8 Drawings Part, 14.2.1 Chart Part). Neither part has the
// content type of its kind, so only the relationship rules of `workbookPartBlocker` find them
// (`blockers.ts`, `chart-links.ts`, `pivot-rels.ts`). A structural edit, a rename, and a delete
// name the pivot table first. A sheet move or an add between the ends of the chart range
// (`c:f`, 21.2.2.65) is refused for the chart. Each refused op leaves the package as it was.

import { describe, expect, test } from 'bun:test';
import {
  buildXlsx,
  c,
  row,
  NS_X,
  type FixtureWorkbook,
} from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx } from '../package/package.ts';
import { saveXlsx } from '../package-write/save.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import type { WorkbookOp } from '../store/ops.ts';

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG_RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const enc = (text: string) => new TextEncoder().encode(text);
const rels = (type: string, target: string) =>
  enc(
    `<Relationships xmlns="${PKG_RELS}"><Relationship Id="rId1" Type="${REL}/${type}" Target="${target}"/></Relationships>`
  );

/** `Data`, `Report` and `Third`. `Report` relates to a pivot table, its drawing to a chart. */
function book(pivot: boolean, chart: boolean): FixtureWorkbook {
  const one = row(1, [c('A1', 1)]);
  return {
    sheets: [
      { name: 'Data', rows: one },
      {
        name: 'Report',
        rows: one,
        ...(pivot
          ? { rels: [['rId1', `${REL}/pivotTable`, '../pivotTables/pivotTable1.xml']] }
          : {}),
        ...(chart ? { drawing: { anchors: '' } } : {}),
      },
      { name: 'Third', rows: one },
    ],
    extraParts: [
      ...(pivot
        ? ([
            [
              '/xl/pivotTables/pivotTable1.xml',
              '',
              enc(`<pivotTableDefinition xmlns="${NS_X}" name="R1" cacheId="1"/>`),
            ],
          ] as const)
        : []),
      ...(chart
        ? ([
            [
              '/xl/charts/chart1.xml',
              '',
              enc(
                '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
                  '<c:chart><c:plotArea><c:barChart><c:ser><c:val><c:numRef>' +
                  '<c:f>Data:Third!$B$1:$B$2</c:f></c:numRef></c:val></c:ser></c:barChart>' +
                  '</c:plotArea></c:chart></c:chartSpace>'
              ),
            ],
            ['/xl/drawings/_rels/drawing2.xml.rels', '', rels('chart', '../charts/chart1.xml')],
          ] as const)
        : []),
    ],
  };
}

/** The refusal code and subject kind of `op`, or `ok`. A refusal changes nothing. */
function outcome(wb: FixtureWorkbook, op: WorkbookOp): string {
  const read = readXlsx(buildXlsx(wb));
  if (!read.ok) throw new Error('the generated workbook does not open');
  const store = new WorkbookDocumentStore(read.pkg);
  const before = store.package;
  const r = store.transact([op]);
  if (r.ok) return 'ok';
  expect(store.package).toBe(before);
  expect(readXlsx(saveXlsx(store.package)).ok).toBe(true);
  return `${r.rejection.code}/${r.rejection.about?.kind ?? ''}`;
}

const INSERT: WorkbookOp = { op: 'insertRows', sheet: 'Third', start: 1, count: 1 };
const RENAME: WorkbookOp = { op: 'renameSheet', sheet: 'Third', name: 'Last' };
const DELETE: WorkbookOp = { op: 'deleteSheet', sheet: 'Third' };
const MOVE: WorkbookOp = { op: 'moveSheet', sheet: 'Third', index: 0 };
const ADD_INSIDE: WorkbookOp = { op: 'addSheet', name: 'N', index: 1 };

describe('a pivot table and a chart that only relationships name', () => {
  test('a structural edit, a rename and a delete name the pivot table first', () => {
    for (const op of [INSERT, RENAME, DELETE]) {
      expect(outcome(book(true, true), op)).toBe('structure-blocked/pivot-table');
      expect(outcome(book(false, true), op)).toBe('structure-blocked/chart');
    }
  });

  test('a move or an add inside the chart range is refused for the chart', () => {
    for (const op of [MOVE, ADD_INSIDE]) {
      expect(outcome(book(true, true), op)).toBe('sheet-range-blocked/chart');
      expect(outcome(book(true, false), op)).toBe('ok');
    }
  });
});
