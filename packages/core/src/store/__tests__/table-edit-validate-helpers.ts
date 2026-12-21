// Small synthetic workbooks for the table edit validation tests (change
// `workbook-table-editing`, task 2.1). Each workbook is built in memory from the fixture builder.

import {
  buildXlsx,
  c,
  row,
  type FixtureWorkbook,
} from '../../../../../scripts/fixtures/builder.ts';
import { TABLE_CONTENT_TYPE } from '../../../../../scripts/fixtures/table-cases.ts';
import { readXlsx, type XlsxPackage } from '../package/package.ts';
import { sheetByName, workbookIndex } from '../workbook/workbook-index.ts';
import { tableValidationTestRecorder } from '../table-edit/validate-work.ts';

export { c, row };
export const NS_X = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
export const TABLE_REL =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/table';
const enc = new TextEncoder();

export function open(wb: FixtureWorkbook): XlsxPackage {
  const read = readXlsx(buildXlsx(wb));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

export const sheetPartOf = (pkg: XlsxPackage, name: string): string =>
  sheetByName(workbookIndex(pkg)!, name)!.partName!;

/** A table part: `columns` are the `@name` values, in order; `inner` goes after the columns. */
export function tableXml(
  id: number,
  name: string,
  ref: string,
  columns: readonly (string | readonly [string, string])[],
  inner = '',
  attrs = ''
): string {
  const cols = columns
    .map((col, i) =>
      typeof col === 'string'
        ? `<tableColumn id="${i + 1}" name="${col}"/>`
        : `<tableColumn id="${i + 1}" name="${col[0]}">${col[1]}</tableColumn>`
    )
    .join('');
  return `<table xmlns="${NS_X}" id="${id}" name="${name}" displayName="${name}" ref="${ref}"${attrs}><tableColumns count="${columns.length}">${cols}</tableColumns>${inner}</table>`;
}

/** One worksheet `S` with the table parts `tables`, linked in order, and the rest of `extra`. */
export function bookWith(
  rows: string,
  tables: readonly string[],
  extra: {
    readonly merges?: readonly string[];
    readonly beforeMerges?: string;
    readonly afterMerges?: string;
    readonly ext?: string;
    readonly rels?: readonly (readonly [string, string, string, boolean?])[];
    readonly definedNames?: string;
    readonly strings?: readonly string[];
    readonly rawStrings?: readonly string[];
    readonly styles?: FixtureWorkbook['styles'];
    readonly extraParts?: FixtureWorkbook['extraParts'];
    readonly sheets?: FixtureWorkbook['sheets'];
  } = {}
): FixtureWorkbook {
  const links = tables.map((_, i) => `<tablePart r:id="rIdT${i + 1}"/>`).join('');
  return {
    sheets: [
      {
        name: 'S',
        rows,
        ...(extra.merges ? { merges: extra.merges } : {}),
        ...(extra.beforeMerges ? { beforeMerges: extra.beforeMerges } : {}),
        ...(extra.afterMerges ? { afterMerges: extra.afterMerges } : {}),
        ...(extra.ext ? { ext: extra.ext } : {}),
        ...(tables.length
          ? { afterPageSetup: `<tableParts count="${tables.length}">${links}</tableParts>` }
          : {}),
        rels: [
          ...tables.map(
            (_, i) => [`rIdT${i + 1}`, TABLE_REL, `../tables/table${i + 1}.xml`] as const
          ),
          ...(extra.rels ?? []),
        ],
      },
      ...(extra.sheets ?? []),
    ],
    ...(extra.definedNames ? { definedNames: extra.definedNames } : {}),
    ...(extra.strings ? { strings: extra.strings } : {}),
    ...(extra.rawStrings ? { rawStrings: extra.rawStrings } : {}),
    ...(extra.styles ? { styles: extra.styles } : {}),
    extraParts: [
      ...tables.map(
        (xml, i) => [`xl/tables/table${i + 1}.xml`, TABLE_CONTENT_TYPE, enc.encode(xml)] as const
      ),
      ...(extra.extraParts ?? []),
    ],
  };
}

/** The validation counters of one call, measured from zero. */
export function measure<T>(fn: () => T): {
  readonly result: T;
  readonly work: Record<string, number>;
} {
  const rec = tableValidationTestRecorder();
  rec.reset();
  const result = fn();
  const work: Record<string, number> = {};
  for (const [k, v] of Object.entries(rec.snapshot())) if (v !== 0) work[k] = v;
  return { result, work };
}
