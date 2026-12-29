/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, x:row (CT_Row, 18.3.1.73), x:sheetFormatPr (CT_SheetFormatPr,
// 18.3.1.81), x:sheetPr (CT_SheetPr, 18.3.1.82), x:autoFilter (CT_AutoFilter,
// 18.3.1.2), x:tableParts and x:tablePart (CT_TableParts and CT_TablePart,
// 18.3.1.95 and 18.3.1.94), x:table (CT_Table, 18.5.1.2 and 12.3.21).
// Inspect the current revision only. No result or table relationship outlives this run.
import {
  TABLE_REL,
  attr,
  binaryPartOf,
  contentTypeOf,
  decodeXml,
  elements,
  is,
  parseXmlPart,
  relationshipsOf,
  tableContentTypeTest,
  type Element,
  type SheetIndex,
} from '@xlsx-editor.dev/core/store';
import type { CellSource } from '../formula-engine/source';
import type { AggregateProfile } from '../formula-engine/families/aggregate/profile';
import { addFilter, rowMembership, type FilterTest, type Step } from './filter-membership';
import {
  markupCandidates,
  sheetIndexOf,
  snapshotState,
  xsdBoolean,
  type SnapshotState,
  type WorkbookSnapshot,
} from './snapshot';

interface Rows {
  readonly sheet: SheetIndex;
  readonly tests: readonly FilterTest[];
}

function single(parent: Element, name: string): Element | null | undefined {
  const items = markupCandidates(parent, name);
  if (!items.length) return;
  if (items.length !== 1 || !parent.children.includes(items[0]!)) return null;
  return items[0];
}

function inspect(state: SnapshotState, ordinal: number, step: Step): Rows | null {
  const entry = state.book.sheets[ordinal];
  const sheet = sheetIndexOf(state, ordinal);
  if (!sheet || sheet.problems.length || entry?.kind !== 'worksheet' || !entry.partName)
    return null;
  const { root } = sheet;
  const format = single(root, 'sheetFormatPr');
  const properties = single(root, 'sheetPr');
  const filter = single(root, 'autoFilter');
  const tables = single(root, 'tableParts');
  if (format === null || properties === null || filter === null || tables === null) return null;
  // The stored rows alone do not explain exceptions to a hidden default.
  if (xsdBoolean(attr(format, 'zeroHeight') ?? '0') !== false) return null;
  const tests: FilterTest[] = [];
  if (filter && !addFilter(tests, filter, step)) return null;
  if (tables) {
    const parts = new Map<string, string>();
    const isTable = tableContentTypeTest();
    const { pkg } = state;
    for (const rel of relationshipsOf(pkg, entry.partName)) {
      step();
      if (rel.type !== TABLE_REL) continue;
      if (
        !rel.target ||
        rel.external ||
        parts.has(rel.id) ||
        !isTable(contentTypeOf(pkg, rel.target))
      )
        return null;
      parts.set(rel.id, rel.target);
    }
    let bytesRead = 0;
    const used = new Set<string>();
    for (const part of elements(tables)) {
      step();
      const key = attr(part, 'r:id');
      const path = key && parts.get(key);
      if (!key || !path || !is(part, 'x:tablePart') || used.has(path)) return null;
      parts.delete(key);
      used.add(path);
      const bytes = binaryPartOf(pkg, path);
      if (!bytes || (bytesRead += bytes.length) > 4_194_304) return null;
      const xml = parseXmlPart(path, decodeXml(bytes));
      if (!xml.ok || !is(xml.part.root, 'x:table')) return null;
      const table = xml.part.root;
      const rule = single(table, 'autoFilter');
      if (rule === null) return null;
      if (rule && !addFilter(tests, rule, step, table)) return null;
    }
    if (parts.size) return null;
  }
  const mode = xsdBoolean(attr(properties, 'filterMode') ?? '0');
  if (mode === null || (mode && !tests.length)) return null;
  return { sheet, tests };
}

/** Build the row reader only for formulas that need visibility. Never collect a rectangle of rows. */
export function rowReader(
  snapshot: WorkbookSnapshot,
  source: CellSource,
  step: Step
): AggregateProfile['rowState'] {
  const state = snapshotState(snapshot);
  const positions = new Map<string, number>();
  const bySheet = new Map<string, Rows | null>();
  for (const entry of snapshot.sheets) {
    step();
    if (entry.worksheet) positions.set(entry.id, entry.ordinal);
  }
  return (id, row, skipHidden = false) => {
    step();
    const ordinal = positions.get(id);
    if (!state || ordinal === undefined) return;
    let rows = bySheet.get(id);
    if (rows === undefined) {
      rows = inspect(state, ordinal, step);
      bySheet.set(id, rows);
    }
    if (!rows) return;
    const record = rows.sheet.rows.get(row);
    if (!record) return;
    const hidden = xsdBoolean(attr(record, 'hidden') ?? '0');
    if (hidden === null) return;
    return rowMembership(rows.tests, source, id, row, hidden, skipHidden, step);
  };
}
