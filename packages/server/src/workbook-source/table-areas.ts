/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The tables that a structured reference can name (x:table, CT_Table, ECMA-376 Part 1, 18.5.1.2,
// and x:tableColumn, CT_TableColumn, 18.5.1.3), from the table index of core. The first
// structured reference of a snapshot makes the list. An open reads no table area.
import {
  decodeXml,
  is,
  parseXmlPart,
  partOf,
  referenceTables,
  sheetNameKey,
  type Element,
  type PackagePart,
  type ReferenceTable,
  type XlsxPackage,
} from '@xlsx-editor.dev/core/store';
import type { CellSource, SheetId, TableInput } from '../formula-engine/source';
import type { SnapshotState } from './snapshot';

/**
 * The `x:table` root of a table part. A file gives the bytes of the part, and a table edit of the
 * session gives its tree. `admit` can refuse the byte count before the bounded XML reader runs.
 */
export function tableRoot(
  pkg: XlsxPackage,
  partName: string,
  admit: (bytes: number) => boolean = () => true
): Element | undefined {
  const part = partOf(pkg, partName);
  let root: Element | undefined;
  if (part?.kind === 'xml') root = part.xml.root;
  else if (part && admit(part.bytes.length)) {
    const read = parseXmlPart(partName, decodeXml(part.bytes));
    root = read.ok ? read.part.root : undefined;
  }
  return root && is(root, 'x:table') ? root : undefined;
}

type Lookup = NonNullable<CellSource['table']>;

interface Tables {
  readonly byKey: ReadonlyMap<string, TableInput | null>;
  /** Each listed part. A changed part is a new object. */
  readonly parts: ReadonlyMap<string, PackagePart | undefined>;
}
const kept = new WeakMap<SnapshotState, Tables>();

function tableInput(table: ReferenceTable, sheet: SheetId): TableInput {
  const [top, left, bottom, right] = table.range;
  // A key of two captions names neither column. 18.5.1.3 requires unique names, without case.
  let columns: Map<string, number | null> | undefined;
  return Object.freeze({
    sheet,
    area: Object.freeze({ top, left, bottom, right }),
    header: table.headerRows,
    data: table.dataRows,
    totals: table.totalsRows,
    column(key: string) {
      if (!columns) {
        columns = new Map();
        for (const [i, name] of table.columns.entries()) {
          const caption = sheetNameKey(name);
          columns.set(caption, columns.has(caption) ? null : left + i);
        }
      }
      return columns.get(key);
    },
  });
}

function readTables({ pkg, ids }: SnapshotState): Tables {
  const byKey = new Map<string, TableInput | null>();
  const parts = new Map<string, PackagePart | undefined>();
  for (const table of referenceTables(pkg) ?? []) {
    const key = sheetNameKey(table.displayName);
    byKey.set(key, byKey.has(key) ? null : tableInput(table, ids[table.sheet]!));
    parts.set(table.partName, partOf(pkg, table.partName));
  }
  return { byKey, parts };
}

/**
 * The table lookup of a snapshot. `name` is its lookup of defined names: a defined name of the
 * same key, also one that only a markup-compatibility branch shows (Part 3, 7.5), leaves the
 * table name ambiguous.
 */
export function tableLookup(state: SnapshotState, name: CellSource['name']): Lookup {
  return (key, step) => {
    let tables = kept.get(state);
    if (!tables) {
      tables = readTables(state);
      if (step) for (let i = tables.parts.size; i > 0; i -= 1) step();
      kept.set(state, tables);
    }
    const found = tables.byKey.get(key);
    return found && name(key, null)?.kind === 'table' ? found : undefined;
  };
}

/**
 * Give the next revision the tables of this one. False when a listed part changed: a graph that
 * holds areas of the old definition must then be built again. A change of the table list itself
 * is an operation that a patch does not accept. `step` counts each table before its check.
 */
export function advanceTables(
  prior: SnapshotState,
  state: SnapshotState,
  step?: () => void
): boolean {
  const tables = kept.get(prior);
  if (!tables) return true;
  for (const [name, part] of tables.parts) {
    step?.();
    if (!part || partOf(state.pkg, name) !== part) return false;
  }
  if (!kept.has(state)) kept.set(state, tables);
  return true;
}
