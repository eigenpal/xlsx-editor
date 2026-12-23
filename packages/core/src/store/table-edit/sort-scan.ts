// The references of the workbook that a table sort checks (change `workbook-table-editing`,
// task 2.2), with the rule of `sort-references.ts`: each formula text that can name a position
// in the sorted records must name none of them, or all of them.
//
// The carriers, ECMA-376 Part 1: defined names (`x:definedName`, 18.2.5); cell formulas
// (`x:f`, 18.3.1.40) of every worksheet, also in Markup Compatibility content
// (`wrappedFormulas`); the formulas of conditional formatting and data validation rules
// (18.3.1.18, 18.3.1.32) and hyperlink locations (18.3.1.47) of every worksheet, also in
// wrappers and extension lists (`formula-carriers.ts`); the stored formulas of every table
// (`x:calculatedColumnFormula`, `x:totalsRowFormula`, 18.5.1.1, 18.5.1.6); the source range of
// each pivot cache (`x:worksheetSource`, 18.10.1.95, or `x:rangeSet`, CT_RangeSet, 18.10.1.79);
// and any chart part that names the sorted sheet. A sort cannot rewrite a chart. The content that
// reads or writes cells by position, such as a data consolidation, is in `sort-positions.ts`.
//
// A cell formula of the records is checked when the record moves (`movedFormula`). A sheet
// whose cells do not all read refuses when it can hold a formula. Work: each formula text is
// read once; a sheet without a formula cell has no cell read (`sheetMayHoldFormula`).

import { MAX_ROWS, formatCellRef } from '../cell-ref.ts';
import { contentTypeOf, xmlPartOf, type XlsxPackage } from '../package/package.ts';
import { listAmbiguity } from './list-children.ts';
import { attr, child, children, textOf } from '../package/query.ts';
import { cacheDefinitionOf, sourceSheetState } from '../pivot/pivot-cache.ts';
import { a1Box } from '../pivot/pivot-lexical.ts';
import { PIVOT_CONTENT_TYPES } from '../pivot/pivot-parts.ts';
import { sheetMayHoldFormula } from '../store/calc.ts';
import type { OpRejection, StructureSubject } from '../store/ops.ts';
import { chartPartMentioning } from '../structure/chart-links.ts';
import { partMentions, sheetMentions } from '../structure/blockers.ts';
import { wrappedFormulas } from '../workbook/cell-formula.ts';
import { cellRowsBetween, sheetIndex } from '../workbook/sheet-index.ts';
import { tableRange, workbookTables } from '../workbook/table-index.ts';
import { tableContentTypeTest } from '../workbook/table-types.ts';
import { sheetNameKey, type WorkbookIndex } from '../workbook/workbook-index.ts';
import { decodeXstring } from '../workbook/xstring.ts';
import { asciiFold } from '@eigenpal/ooxml-core';
import { carriers } from './formula-carriers.ts';
import { positionRejection } from './sort-positions.ts';
import { textRejection, type SortBlock } from './sort-references.ts';
import { countTableEdit } from './table-edit-work.ts';
import { carrierTexts } from './carrier-text.ts';
import { partRoot, wrappedSources } from './wrapped-content.ts';

declare const __XLSX_SHIPPING__: true | undefined;

const SHEET_FORMULAS = new Set(['formula', 'formula1', 'formula2', 'f']);

/** `about` names the content for a user; `subject` and `detail` can name a part or an element. */
const no = (subject: string, detail: string, about: StructureSubject): OpRejection => ({
  code: 'table-reference',
  subject,
  detail,
  about,
});

/** The kinds of the rules of a sheet that hold a formula, by the name of the element. */
const RULE_KINDS: ReadonlyMap<string, StructureSubject['kind']> = new Map([
  ['conditionalFormatting', 'conditional-formatting'],
  ['dataValidation', 'data-validation'],
  ['hyperlink', 'hyperlink'],
]);

const TABLE: StructureSubject = { kind: 'table' };
const PIVOT: StructureSubject = { kind: 'pivot-table' };

function someRecords(box: readonly [number, number, number, number] | undefined, block: SortBlock) {
  return (
    !box ||
    (box[0] <= block.bottom &&
      box[2] >= block.top &&
      box[1] <= block.right &&
      box[3] >= block.left &&
      !(box[0] <= block.top && box[2] >= block.bottom))
  );
}

/** Why a reference of the workbook refuses the sort of `block`, or undefined. */
export function workbookReferenceRejection(
  pkg: XlsxPackage,
  index: WorkbookIndex,
  block: SortBlock,
  sheetName: string
): OpRejection | undefined {
  const check = (text: string, host: string | undefined, options = {}) => {
    if (typeof __XLSX_SHIPPING__ === 'undefined') countTableEdit('sortReferenceTexts');
    return textRejection(text, host, block, options);
  };
  // Read every possible text of a CT_DefinedName (18.2.5), rule
  // or table formula. Ignorable elements can change the reference.
  const checkCarrier = (
    el: Parameters<typeof carrierTexts>[0],
    host: string | undefined,
    options = {},
    raw?: string
  ) => {
    const texts = carrierTexts(el, raw);
    if (!texts || !texts.length) return 'the formula has no unambiguous reading';
    for (const text of texts) {
      const why = check(text, host, options);
      if (why) return why;
    }
    return undefined;
  };
  const book = xmlPartOf(pkg, index.mainPart)?.root;
  for (const { el } of carriers(
    book,
    (e) => e.local === 'definedName',
    undefined,
    undefined,
    undefined,
    false
  )) {
    const why = checkCarrier(el, undefined);
    const name = attr(el, 'name') ?? '?';
    if (why) return no(`the defined name ${name}`, why, { kind: 'defined-name', name });
  }

  const sheetKeys = new Map<string, string>();
  for (const entry of index.sheets) {
    const host = sheetNameKey(decodeXstring(entry.name));
    if (entry.partName) sheetKeys.set(entry.partName, host);
    const part = entry.partName ? xmlPartOf(pkg, entry.partName) : undefined;
    if (!part) continue;
    if (part.root.kind !== 'worksheet') {
      if (partMentions(pkg.parts.get(entry.partName!)!, sheetMentions(sheetName)))
        return no(
          entry.name,
          `${entry.name}: a sheet that is not a worksheet names the sorted sheet`,
          { kind: 'other-sheet', name: entry.name }
        );
      continue;
    }
    if (sheetMayHoldFormula(part)) {
      const cells = sheetIndex(part);
      if (cells.problems.length > 0)
        return no(entry.name, `${entry.name}: a cell does not read, so a formula can be unread`, {
          kind: 'other-sheet',
          name: entry.name,
        });
      for (const record of cellRowsBetween(cells, 0, MAX_ROWS - 1) ?? []) {
        if (record.formulas === 0 && !record.cells.some((c) => wrappedFormulas(c.el).length > 0))
          continue;
        const inBlock =
          host === block.sheet && record.row >= block.top && record.row <= block.bottom;
        for (const c of record.cells) {
          if (inBlock && c.col >= block.left && c.col <= block.right) continue;
          const where = `${entry.name}!${formatCellRef({ row: c.row, col: c.col })}`;
          const f = child(c.el, 'x:f');
          const texts = f ? [f, ...wrappedFormulas(c.el)] : wrappedFormulas(c.el);
          for (const formula of texts) {
            if (formula.children.some((n) => n.type !== 'text'))
              return no(where, 'a formula has unknown content', { kind: 'cell', name: where });
            const text = textOf(formula);
            const shared = attr(formula, 't') === 'shared';
            if (shared && text === '') continue;
            const why = check(decodeXstring(text), host, { shared });
            if (why) return no(where, why, { kind: 'cell', name: where });
          }
        }
      }
    }
    const found = carriers(
      part.root,
      (e) =>
        SHEET_FORMULAS.has(e.local) ||
        (e.local === 'cfvo' && attr(e, 'type') === 'formula') ||
        (e.local === 'hyperlink' && attr(e, 'location') !== undefined),
      new Set(['conditionalFormatting', 'dataValidation']),
      (e) => e.local === 'sheetData'
    );
    for (const { el, container } of found) {
      const location = el.local === 'hyperlink';
      // x:cfvo (CT_Cfvo, 18.3.1.11) stores its formula in @val.
      const threshold = el.local === 'cfvo';
      const text = location ? attr(el, 'location') : threshold ? attr(el, 'val') : undefined;
      const rule = container ?? el;
      const cover = attr(rule, rule.local === 'hyperlink' ? 'ref' : 'sqref');
      const about: StructureSubject = {
        kind: RULE_KINDS.get(rule.local) ?? 'sheet-content',
        name: entry.name,
        ...(cover === undefined ? {} : { range: cover }),
      };
      if (threshold && text === undefined)
        return no(entry.name, 'a formatting threshold has no formula', about);
      // An x:conditionalFormatting or x:dataValidation formula has a position
      // relative to its own sqref (CT_ConditionalFormatting, 18.3.1.18
      // and CT_DataValidation, 18.3.1.32). Only a rule over all the
      // records has the same base as the first record.
      const target = container ? tableRange(attr(container, 'sqref')) : undefined;
      const followsRecords =
        host === block.sheet &&
        target &&
        target[0] === block.top &&
        target[2] === block.bottom &&
        target[1] >= block.left &&
        target[3] <= block.right;
      const fixed =
        location || threshold || (target && target[0] === target[2] && target[1] === target[3]);
      const options = fixed
        ? {}
        : followsRecords
          ? { perPosition: true, horizontal: target[1] !== target[3] }
          : { shared: true };
      const why = checkCarrier(el, host, options, text);
      if (why) return no(`${entry.name}: ${el.local}`, why, about);
    }
  }

  // Every table part, by content type: a part that the index does not list has no host sheet.
  const hostOf = new Map<string, string>();
  const sameRows = new Set<string>();
  for (const sheet of workbookTables(pkg).sheets) {
    const host = sheetKeys.get(sheet.sheetPart);
    if (host !== undefined)
      for (const table of sheet.tables) {
        // A table on the same rows can hide them even when its
        // cells are absent (CT_AutoFilter, 18.3.1.2 and CT_Row, 18.3.1.73).
        if (
          host === block.sheet &&
          sheetNameKey(table.displayName) !== block.table &&
          table.range[0] <= block.bottom &&
          table.range[2] >= block.top &&
          table.filter?.columns.some((c) => c.criterion !== 'none')
        )
          return no(table.displayName, 'another table filter controls the same rows', {
            kind: 'table-filter',
            name: table.displayName,
          });
        const partName = asciiFold(table.partName);
        hostOf.set(partName, host);
        if (table.dataRows && table.dataRows[0] === block.top && table.dataRows[1] === block.bottom)
          sameRows.add(partName);
      }
  }
  const isTable = tableContentTypeTest();
  for (const [partName, part] of pkg.parts) {
    if (!isTable(contentTypeOf(pkg, partName))) continue;
    const root = partRoot(part);
    if (!root) return no(`table part ${partName}`, 'a table part does not read', TABLE);
    const host = hostOf.get(asciiFold(partName));
    const area = tableRange(attr(root, 'ref'));
    if (host === block.sheet && (!area || (area[0] <= block.bottom && area[2] >= block.top))) {
      // An indirect CT_FilterColumn (18.3.2.7) does not appear in
      // the direct table index. Both alternate branches can hide a row.
      const filters = children(root, 'x:autoFilter');
      if (
        filters.length > 1 ||
        listAmbiguity(root) ||
        filters.some(
          (f) => listAmbiguity(f) || children(f, 'x:filterColumn').some((c) => listAmbiguity(c))
        )
      )
        return no(partName, 'the filter that controls the rows has an alternate reading', TABLE);
    }
    for (const { el } of carriers(
      root,
      (e) => e.local === 'calculatedColumnFormula' || e.local === 'totalsRowFormula'
    )) {
      // The formula of a column is evaluated at each record of its table.
      const options =
        el.local === 'totalsRowFormula'
          ? {}
          : host === block.sheet && sameRows.has(asciiFold(partName))
            ? { perPosition: true }
            : { shared: true };
      const why = checkCarrier(el, host, options);
      if (why) return no(`table part ${partName}`, why, TABLE);
    }
  }

  const needles = sheetMentions(sheetName, [...block.order.keys()]);
  const chart = chartPartMentioning(pkg, (part) => partMentions(part, needles));
  if (chart)
    return no('a chart', `${chart}: a chart can read the records by position`, { kind: 'chart' });
  const sheetState = sourceSheetState(pkg, index);
  for (const partName of pkg.parts.keys()) {
    const type = contentTypeOf(pkg, partName);
    if (type === undefined || asciiFold(type.trim()) !== asciiFold(PIVOT_CONTENT_TYPES.cache))
      continue;
    // A compatibility branch or a consolidation range can name only part of the records.
    const extra = wrappedSources(pkg.parts.get(partName)!);
    if (!extra) return no('a pivot table cache', `${partName}: the cache does not read`, PIVOT);
    for (const source of extra) {
      if (source.sheet && sheetNameKey(source.sheet) !== block.sheet) continue;
      if (someRecords(a1Box(source.ref), block))
        return no(
          'a pivot table cache',
          `${partName}: a source can name some of the records`,
          PIVOT
        );
    }
    const read = cacheDefinitionOf(pkg, partName, sheetState);
    // An ambiguous x:cacheFields list (CT_CacheFields, 18.10.1.4) can hide a
    // partial source. The sheet and range are separate attributes of
    // x:worksheetSource (CT_WorksheetSource, 18.10.1.95). Neither needs a `!`.
    if (!read.ok) return no('a pivot table cache', `${partName}: the cache does not read`, PIVOT);
    const source = read.definition.source;
    // A single name uses the defined name checks above. With more than one
    // source, require bounds for a named source in either position.
    if (
      source.sheet === undefined &&
      source.ref === undefined &&
      (source.name === undefined || extra.length === 0)
    )
      continue;
    if (source.sheet && sheetNameKey(source.sheet) !== block.sheet) continue;
    if (someRecords(source.box, block))
      return no(
        'a pivot table cache',
        `${partName}: the source range names some of the records`,
        PIVOT
      );
  }
  return positionRejection(pkg, index, block, needles);
}
