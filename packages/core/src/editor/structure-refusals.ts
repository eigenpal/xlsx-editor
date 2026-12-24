// Refusals that depend on the worksheet and its package revision. A worksheet filter
// (`x:autoFilter`, `CT_AutoFilter`, ECMA-376 Part 1, 18.3.1.2) can block column edits alone.
import { columnStructureBlocker, structureBlocker, type XlsxPackage } from '../store/index.ts';
import { refusalOf, type EditRefusal } from './cell-input.ts';

/** The structure refusal of each sheet name, for each package revision. */
const structureRefusals = new WeakMap<XlsxPackage, Map<string, EditRefusal | null>>();

/**
 * Why the structural commands are refused on a sheet whatever the selection (design D4), or
 * null. The check reads every part that can hold a reference, so it runs once for each package
 * revision and sheet, never for each selection change.
 */
export function structureRefusalOf(pkg: XlsxPackage, sheet: string): EditRefusal | null {
  let bySheet = structureRefusals.get(pkg);
  if (!bySheet) structureRefusals.set(pkg, (bySheet = new Map()));
  const known = bySheet.get(sheet);
  if (known !== undefined) return known;
  const rejection = structureBlocker(pkg, sheet);
  const refusal = rejection ? refusalOf(rejection) : null;
  bySheet.set(sheet, refusal);
  return refusal;
}

/** Why the column commands alone are refused on a sheet (`columnStructureBlocker`), or null. */
export function columnRefusalOf(pkg: XlsxPackage, sheet: string): EditRefusal | null {
  const rejection = columnStructureBlocker(pkg, sheet);
  return rejection ? refusalOf(rejection) : null;
}
