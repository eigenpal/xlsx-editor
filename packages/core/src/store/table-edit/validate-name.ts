// The name that a table edit gives a table (change `workbook-table-editing`, task 2.1). It reads
// and writes nothing.
//
// ECMA-376 Part 1, 18.5.1.2: `x:table/@displayName` has no space, has the character rules of a
// defined name, and is unique among all table names and defined names of the workbook. The
// rules of a name are in 18.17.2.5 (`isTableName`): names are not case-sensitive, and a name of
// the form of a cell reference is an error (18.17.5.1). The guidance of 18.17.2.5 asks for names
// of at least 255 characters; the editor writes no longer name, so each name that it writes is
// one that a consumer supports.
//
// The names to compare are the `@name` and `@displayName` of every table part of the package
// (12.3.21), linked from a sheet or not, as the formula scope reads them
// (`formula/references.ts`), and the `x:definedName/@name` (`CT_DefinedName`, 18.2.5) of every
// defined name, of the workbook or of one sheet. Both are `ST_Xstring` (22.9.2.19), compared
// after decoding. The work is one comparison for each name that the file holds.

import { contentTypeOf, xmlPartOf, type XlsxPackage } from '../package/package.ts';
import { attr } from '../package/query.ts';
import type { OpRejection } from '../store/ops.ts';
import { isTableName, tablePartNames } from '../workbook/table-definition.ts';
import { tableContentTypeTest } from '../workbook/table-types.ts';
import { workbookIndex } from '../workbook/workbook-index.ts';
import { decodeXstring } from '../workbook/xstring.ts';
import type { ResolvedTable } from './table-op-types.ts';
import { countValidationWork } from './validate-work.ts';
import { carriers } from './formula-carriers.ts';

// Defined as `true` in the package build, so each work probe below is dead code there
// (`validate-work.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

/** The longest table name that an edit writes, in UTF-16 code units. */
export const MAX_TABLE_NAME = 255;

const fold = (s: string): string => s.toUpperCase();

/**
 * Why `name` cannot be the name of a table, or undefined. `except` is the table that a rename
 * changes: its own names do not count, so a rename that changes only the case is allowed.
 */
export function tableNameRejection(
  pkg: XlsxPackage,
  name: string,
  except?: ResolvedTable
): OpRejection | undefined {
  if (name.length > MAX_TABLE_NAME)
    return {
      code: 'table-name-invalid',
      detail: `a table name has at most ${MAX_TABLE_NAME} characters, this one ${name.length}`,
      subject: name.slice(0, 32),
    };
  if (!isTableName(name))
    return {
      code: 'table-name-invalid',
      detail:
        'a table name starts with a letter, _ or \\, holds letters, digits, _ and . only, and is not a cell reference, TRUE or FALSE',
      subject: name,
    };
  const key = fold(name);
  const isTable = tableContentTypeTest();
  for (const partName of pkg.parts.keys()) {
    if (partName === except?.info.partName || !isTable(contentTypeOf(pkg, partName))) continue;
    const part = pkg.parts.get(partName)!;
    for (const raw of tablePartNames(part)) {
      if (typeof __XLSX_SHIPPING__ === 'undefined') countValidationWork('namesCompared');
      if (fold(decodeXstring(raw)) === key)
        return {
          code: 'table-name-taken',
          detail: `${partName} names a table ${name}`,
          subject: `table ${decodeXstring(raw)}`,
        };
    }
  }
  const index = workbookIndex(pkg);
  const book = index ? xmlPartOf(pkg, index.mainPart)?.root : undefined;
  // Every defined name, also one inside Markup Compatibility content (Part 3, 7.5), which a
  // consumer can read (`formula-carriers.ts`).
  for (const { el: d } of carriers(
    book,
    (e) => e.local === 'definedName',
    undefined,
    undefined,
    undefined,
    false
  )) {
    const raw = attr(d, 'name');
    if (raw === undefined) continue;
    if (typeof __XLSX_SHIPPING__ === 'undefined') countValidationWork('namesCompared');
    const decoded = decodeXstring(raw);
    if (fold(decoded) === key)
      return {
        code: 'table-name-taken',
        detail: `the workbook has a defined name ${decoded}`,
        subject: `defined name ${decoded}`,
      };
  }
  return undefined;
}
