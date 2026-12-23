// Worksheet flags and filter owners. x:sheetPr/@filterMode (CT_SheetPr,
// ECMA-376 Part 1, 18.3.1.82) covers the whole worksheet. A filter
// (x:autoFilter, CT_AutoFilter, 18.3.1.2) on different columns can hide
// the same x:row (CT_Row, 18.3.1.73). Never infer ownership from a blank.
import { equivalentPartName, xmlPartOf, type XlsxPackage } from '../package/package.ts';
import { attr, child, children, intAttr, textOf } from '../package/query.ts';
import type { Element, XmlPart } from '../package/tree.ts';
import type { OpRejection } from '../store/ops.ts';
import {
  IdSource,
  childIndex,
  plainAttr,
  smlElement,
  withAttr,
  withChild,
} from '../store/tree-edit.ts';
import { readBoolean, tableRange } from '../workbook/table-definition.ts';
import { rowsBetween, sheetIndex, type SheetIndex } from '../workbook/sheet-index.ts';
import { sheetTables } from '../workbook/table-index.ts';
import type { SheetTables } from '../workbook/table-types.ts';
import { sheetNameKey, workbookIndex } from '../workbook/workbook-index.ts';
import type { FilterBaseline } from './filter-baseline.ts';
import { listAmbiguity } from './list-children.ts';
import { countTableEdit } from './table-edit-work.ts';
import type { FilterSubject, ResolvedTable } from './table-op-types.ts';
import { partRoot } from './wrapped-content.ts';

declare const __XLSX_SHIPPING__: true | undefined; // `true` in the package build

/** x:filterColumn (CT_FilterColumn, 18.3.2.7) cannot have two effective owners. */
export function ambiguousFilter(root: Element) {
  const filters = children(root, 'x:autoFilter');
  return (
    filters.length > 1 ||
    listAmbiguity(root) !== undefined ||
    filters.some(
      (filter) =>
        listAmbiguity(filter) !== undefined ||
        children(filter, 'x:filterColumn').some((c) => listAmbiguity(c) !== undefined)
    )
  );
}

const no = (subject: string, detail: string): OpRejection => ({
  code: 'table-unverified',
  subject,
  detail,
});

/** A filter with criteria, other than the filter that an op edits. */
interface ActiveFilter {
  /** Its first and last data row. Absent when the range does not read. */
  readonly rows?: readonly [number, number];
  readonly rejection: OpRejection;
}

/** The other filters of a worksheet that have criteria. */
export interface OtherFilters {
  /** Why the filters of the worksheet are not known. */
  readonly ambiguous?: OpRejection;
  readonly active: readonly ActiveFilter[];
  /** Whether the filter that the op edits has criteria before the op. */
  readonly own: boolean;
}

/**
 * The filters with criteria of the worksheet, without the filter of `t`. The part that holds the
 * filter identifies it: a table part, or the worksheet part itself.
 */
export function otherFilters(
  pkg: XlsxPackage,
  sheet: SheetTables,
  root: Element,
  t: FilterSubject
): OtherFilters {
  const active: ActiveFilter[] = [];
  const edited =
    t.info.partName === sheet.sheetPart
      ? sheet.filter
      : sheet.tables.find((u) => u.partName === t.info.partName)?.filter;
  const own = edited?.columns.some((c) => c.criterion !== 'none') ?? false;
  if (
    ambiguousFilter(root) ||
    children(root, 'x:sheetPr').length > 1 ||
    readBoolean(attr(child(root, 'x:sheetPr'), 'filterMode')) === null
  )
    return { ambiguous: no(t.sheetName, 'the worksheet filter state is ambiguous'), active, own };
  if (
    t.info.partName !== sheet.sheetPart &&
    sheet.filter?.columns.some((c) => c.criterion !== 'none')
  ) {
    const range = sheet.filter.range;
    active.push({
      ...(range ? { rows: [range[0], range[2]] as const } : {}),
      rejection: no(t.sheetName, 'a worksheet filter controls the same rows'),
    });
  }
  for (const other of sheet.tables) {
    if (other.partName === t.info.partName) continue;
    const part = pkg.parts.get(equivalentPartName(pkg, other.partName) ?? other.partName);
    const tree = part && partRoot(part);
    if (!tree || ambiguousFilter(tree))
      return {
        ambiguous: no(other.displayName, 'another table has an ambiguous filter'),
        active,
        own,
      };
    if (!other.filter?.columns.some((c) => c.criterion !== 'none')) continue;
    active.push({
      rows: other.dataRows ?? [0, -1],
      rejection: no(other.displayName, 'another table filters some of the same rows'),
    });
  }
  return { active, own };
}

/** Why criteria on the rows of `scope` could conflict with another filter. */
export const sharedFilter = (
  others: OtherFilters,
  scope: { readonly top: number; readonly bottom: number }
): OpRejection | undefined =>
  others.ambiguous ??
  others.active.find((f) => !f.rows || (f.rows[0] <= scope.bottom && f.rows[1] >= scope.top))
    ?.rejection;

/** Whether a criterion of the worksheet explains its filter flag before the op. */
const hasActive = (others: OtherFilters) =>
  !others.ambiguous && (others.own || others.active.length > 0);

/**
 * Whether the x:autoFilter elements of the worksheet of `t` are all of its filters that the
 * package shows. x:sheetPr/@filterMode also covers an advanced filter (18.3.1.82). The
 * worksheet does not store one, but built-in names can show it (x:definedName, CT_DefinedName,
 * 18.2.5): `_xlnm.Criteria`, `_xlnm.Extract`, and `_xlnm._FilterDatabase`, which names the range of
 * an advanced filter or of an x:autoFilter. A name with no sheet can belong to any sheet.
 */
export function onlyAutoFilters(pkg: XlsxPackage, t: FilterSubject): boolean {
  const { filter, tables, problems } = sheetTables(pkg, t.sheetPart);
  const filters = [filter, ...tables.map((u) => u.filter)];
  const index = workbookIndex(pkg);
  const at = index?.sheets.find((s) => s.partName === t.sheetPart)?.index;
  if (!index || at === undefined || problems.length > 0 || filters.some((f) => f?.extensions))
    return false;
  const names = child(xmlPartOf(pkg, index.mainPart)?.root, 'x:definedNames');
  if (names && listAmbiguity(names)) return false;
  return children(names, 'x:definedName').every((el) => {
    if ((intAttr(el, 'localSheetId') ?? at) !== at) return true;
    const name = sheetNameKey(attr(el, 'name') ?? '');
    if (name === '_XLNM.CRITERIA' || name === '_XLNM.EXTRACT') return false;
    if (name !== '_XLNM._FILTERDATABASE') return true;
    const text = textOf(el);
    const mark = text.lastIndexOf('!');
    const sheet = text
      .slice(0, mark)
      .replace(/^'(.*)'$/s, '$1')
      .replaceAll("''", "'");
    const range = tableRange(text.slice(mark + 1));
    return (
      mark > 0 &&
      range !== undefined &&
      sheetNameKey(sheet) === sheetNameKey(t.sheetName) &&
      filters.some((f) => f?.range?.every((n, i) => n === range[i]))
    );
  });
}

/**
 * The worksheet with x:sheetPr/@filterMode set. CT_SheetPr comes first in
 * x:worksheet (CT_Worksheet, 18.3.1.99). A flag that is already set stays
 * without a mark: the file can hold it for another filter.
 */
export function withFilterMode(
  part: XmlPart,
  others: OtherFilters,
  baseline: FilterBaseline | undefined
): XmlPart {
  const root = part.root;
  const props = child(root, 'x:sheetPr');
  if (props) {
    const flag = props.attrs.find((a) => a.ns === '' && a.local === 'filterMode');
    if (readBoolean(flag?.value) === true) {
      if (!baseline?.mode(props)) baseline?.explained(props, hasActive(others));
      return part;
    }
    const changed = withAttr(props, 'filterMode', '1');
    baseline?.markMode(changed, { ...(flag ? { flag } : {}), created: false });
    return { ...part, root: withChild(root, childIndex(root, props), changed) };
  }
  const ids = new IdSource(part);
  const added = smlElement(ids, 'sheetPr', root.kind, [plainAttr('filterMode', '1')]);
  baseline?.markMode(added, { created: true });
  return { ...part, root: withChild(root, 0, added, true), nextId: ids.next };
}

/**
 * The worksheet after the last criterion of a filter goes. Restore the flag that
 * a filter op set, unless another filter has criteria. A flag from the file can
 * belong to an advanced filter (18.3.1.82). It goes only when the op removed the
 * last criterion, a criterion of the file explained the flag, and `known` finds
 * no sign of another filter. Its default is false. The x:sheetPr stays.
 */
export function withoutFilterMode(
  part: XmlPart,
  others: OtherFilters,
  baseline: FilterBaseline | undefined,
  known: () => boolean = () => false
): XmlPart {
  const root = part.root;
  const props = child(root, 'x:sheetPr');
  if (!props || !baseline) return part;
  const before = baseline.mode(props);
  // An explicit false of the file is not a flag to remove.
  const set = !before && readBoolean(attr(props, 'filterMode')) === true;
  const explained = set && baseline.explained(props, hasActive(others));
  if (others.ambiguous || others.active.length > 0) return part;
  if (!before && !(explained && others.own && known())) return part;
  const attrs = props.attrs.flatMap((a) =>
    a.ns !== '' || a.local !== 'filterMode' ? [a] : before?.flag ? [before.flag] : []
  );
  const empty =
    before?.created &&
    attrs.length === 0 &&
    props.children.length === 0 &&
    props.nsDecls.length === 0;
  const next = empty ? null : { ...props, attrs };
  return { ...part, root: withChild(root, childIndex(root, props), next) };
}

/** Whether a filter of this store on the table `tablePart` hid a row from `top` to `bottom`. */
export function hidesRows(
  cells: SheetIndex,
  tablePart: string,
  [top, bottom]: readonly [number, number],
  baseline: FilterBaseline
): boolean {
  for (const record of rowsBetween(cells, top, bottom) ?? []) {
    if (typeof __XLSX_SHIPPING__ === 'undefined') countTableEdit('filterOwnerRows');
    if (baseline.owner(record.el) === tablePart) return true;
  }
  return false;
}

/**
 * Why `t` cannot leave the workbook: a filter of this store hides some of its rows. Without the
 * table no op could show them, so the caller clears the filter first, which always shows these
 * rows. Every other hidden row stays as the file holds it, with or without the table.
 */
export function filterRemovalRejection(
  pkg: XlsxPackage,
  t: ResolvedTable,
  baseline: FilterBaseline | undefined
): OpRejection | undefined {
  const { info } = t;
  if (!baseline || !info.dataRows || !info.filter?.columns.some((c) => c.criterion !== 'none'))
    return undefined;
  const part = xmlPartOf(pkg, t.sheetPart);
  return part && hidesRows(sheetIndex(part), info.partName, info.dataRows, baseline)
    ? no(
        info.displayName,
        'the table filter hides rows; clear the filter before removing the table'
      )
    : undefined;
}

/**
 * The worksheet `part` without the filter flag that this store set only for the removed table `t`.
 * A flag from the file stays, as the rows that the file hid do.
 */
export const withoutTableFilter = (
  pkg: XlsxPackage,
  t: ResolvedTable,
  part: XmlPart,
  baseline: FilterBaseline | undefined
): XmlPart =>
  withoutFilterMode(part, otherFilters(pkg, sheetTables(pkg, t.sheetPart), part.root, t), baseline);
