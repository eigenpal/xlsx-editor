// The content outside cells and rules that reads or writes the sorted records by position (change
// `workbook-table-editing`, task 2.2). A sort of a table and a sort of a worksheet filter both
// check it, after the formulas (`sort-scan.ts`). The editor does not rewrite this content, so a
// sort that moves the records under it would give it the data of other records.
//
// ECMA-376 Part 1:
// - A source of a data consolidation (`x:dataRef`, `CT_DataRef`, 18.3.1.30, in
//   `x:dataConsolidate`, 18.3.1.29) of any worksheet. A consolidation without labels combines the
//   cells of its sources by their place, so a source that holds all the records is not safe
//   either: only a source that meets none of them is. With labels, the standard does not say in
//   which order the results come, and other cells can read them by position. So the labels change
//   nothing here. "One dataRef shall use either name or sheet & ref". `@r:id` is "used only when
//   the source range is external to this workbook": such a source reads another workbook.
// - A control of another worksheet (`x:controlPr/@linkedCell` and `@listFillRange`,
//   `CT_ControlPr`, 18.3.1.20), and its control property or legacy drawing part. A control can
//   write to its cell, and a list gives the place of the chosen item.
// - A shape of another worksheet whose text is a cell (`xdr:sp/@textlink`, 20.5.2.29).
// - A query parameter that takes its value from a cell (`x:parameter/@cell`, `CT_Parameter`,
//   18.13.6), and any other workbook part or element that names the sorted sheet and that no
//   other check reads.
//
// The same content of the sorted sheet refuses in `sort-checks.ts`. A chart and a pivot cache are
// checked in `sort-scan.ts`. A reference that does not meet the records refuses nothing.
//
// Work: each linked part is read once for a sort, and a defined name only when content uses it.

import { NS } from '../package/namespaces.ts';
import { relationshipsOf, xmlPartOf, type XlsxPackage } from '../package/package.ts';
import { attr } from '../package/query.ts';
import type { Element } from '../package/tree.ts';
import { xstringAttr } from '../pivot/pivot-lexical.ts';
import type { OpRejection, StructureSubject } from '../store/ops.ts';
import {
  LINKING_RELS,
  WORKBOOK_RELS,
  WORKBOOK_SAFE,
  mentions,
  partMentions,
  textMentions,
  type SheetMentions,
} from '../structure/blockers.ts';
import { tableRange, workbookTables, type TableRange } from '../workbook/table-index.ts';
import { sheetNameKey, type WorkbookIndex } from '../workbook/workbook-index.ts';
import { decodeXstring } from '../workbook/xstring.ts';
import { carrierTexts } from './carrier-text.ts';
import { carriers } from './formula-carriers.ts';
import { readsRecords, type SortBlock } from './sort-references.ts';
import { rangeRef } from './table-xml.ts';
import { partRoot } from './wrapped-content.ts';

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
/** The workbook parts that another check of the sort reads, or that hold no reference by text. */
const CHECKED_RELS: ReadonlySet<string> = new Set([
  `${REL}pivotCacheDefinition`,
  `${REL}chartsheet`,
  `${REL}dialogsheet`,
  'http://schemas.microsoft.com/office/2006/relationships/vbaProject',
]);

/** The attributes of a shape, a control or a query parameter that hold a reference. */
const REFERENCE_ATTRS: ReadonlySet<string> = new Set([
  'textlink',
  'linkedCell',
  'listFillRange',
  'fmlaLink',
  'fmlaRange',
  'fmlaTxbx',
  'fmlaPict',
  'fmlaGroup',
  'cellRange',
  'cell',
]);
/** The elements of a legacy drawing whose text is a reference. */
const REFERENCE_ELEMENTS: ReadonlySet<string> = new Set([
  'FmlaLink',
  'FmlaRange',
  'FmlaTxbx',
  'FmlaPict',
  'FmlaGroup',
]);
/** The attributes that hold words for a person. */
const WORDS: ReadonlySet<string> = new Set(['name', 'descr', 'title', 'alt']);

const ownText = (el: Element): string =>
  el.children.map((n) => (n.type === 'text' ? n.value : '')).join('');

/** The texts of each name of the workbook: a defined name, or a table by its range. */
function namesOf(pkg: XlsxPackage, index: WorkbookIndex): Map<string, string[]> {
  const out = new Map<string, string[]>();
  const add = (name: string, texts: readonly string[]) => {
    const key = sheetNameKey(name);
    out.set(key, [...(out.get(key) ?? []), ...texts]);
  };
  for (const { el } of carriers(
    xmlPartOf(pkg, index.mainPart)?.root,
    (e) => e.local === 'definedName',
    undefined,
    undefined,
    undefined,
    false
  ))
    // A text that has no reading stays as an empty text, which does not read as a reference.
    add(xstringAttr(el, 'name') ?? '', carrierTexts(el) ?? ['']);
  const sheetNames = new Map(index.sheets.map((s) => [s.partName, decodeXstring(s.name)]));
  for (const { sheetPart, tables } of workbookTables(pkg).sheets)
    for (const t of tables) {
      const [top, left, bottom, right] = t.range;
      const sheet = (sheetNames.get(sheetPart) ?? '').replace(/'/g, "''");
      const fixed = rangeRef([top, left, bottom, right]).replace(/([A-Z]+)(\d+)/g, '$$$1$$$2');
      add(t.displayName, [`'${sheet}'!${fixed}`]);
    }
  return out;
}

const meets = (box: TableRange, b: SortBlock): boolean =>
  box[0] <= b.bottom && box[2] >= b.top && box[1] <= b.right && box[3] >= b.left;

/** Why content that reads or writes by position refuses the sort of `block`, or undefined. */
export function positionRejection(
  pkg: XlsxPackage,
  index: WorkbookIndex,
  block: SortBlock,
  needles: SheetMentions
): OpRejection | undefined {
  let names: Map<string, string[]> | undefined;
  const reads = (text: string, host: string | undefined) =>
    readsRecords(text, host, block, (name) =>
      (names ??= namesOf(pkg, index)).get(sheetNameKey(name))
    );

  /** Why a source of a consolidation can read the records. */
  const source = (el: Element, sheetPart: string): string | undefined => {
    const id = attr(el, 'r:id');
    if (id !== undefined && relationshipsOf(pkg, sheetPart).find((r) => r.id === id)?.external)
      return undefined;
    const name = xstringAttr(el, 'name');
    const sheet = xstringAttr(el, 'sheet');
    const ref = attr(el, 'ref');
    const named = name ? reads(name, undefined) : undefined;
    if (named) return named;
    if (ref === undefined) return name ? undefined : 'a consolidation source names no range';
    // A range without a sheet does not say which sheet it reads.
    if (sheet && sheetNameKey(sheet) !== block.sheet) return undefined;
    const box = tableRange(ref);
    return !box || meets(box, block) ? `a consolidation reads ${ref} by position` : undefined;
  };

  /** Why an element of a linked part or of a control list can read the records. */
  const linked = (root: Element, host: string | undefined): string | undefined => {
    const below = carriers(root, () => true, undefined, undefined, undefined, false);
    for (const el of [root, ...below.map((found) => found.el)]) {
      for (const a of el.attrs) {
        const reference = REFERENCE_ATTRS.has(a.local);
        const why = reference && a.value.trim() ? reads(formulaOf(a.value), host) : undefined;
        if (why) return why;
        if (!reference && !WORDS.has(a.local) && textMentions(a.value, needles))
          return `the attribute ${a.local} names the sorted sheet`;
      }
      const text = ownText(el);
      if (!text.trim()) continue;
      const why = REFERENCE_ELEMENTS.has(el.local)
        ? reads(formulaOf(text), host)
        : // The words of a shape (`a:t`, 21.1.2.3.11) are not a reference.
          el.local !== 't' && textMentions(text, needles)
          ? `the element ${el.local} names the sorted sheet`
          : undefined;
      if (why) return why;
    }
    return undefined;
  };
  const linkedPart = (partName: string, host: string | undefined): string | undefined => {
    const part = pkg.parts.get(partName);
    if (!part) return undefined;
    const root = partRoot(part);
    if (root) return linked(root, host);
    return partMentions(part, needles)
      ? 'a part that does not read names the sorted sheet'
      : undefined;
  };

  for (const entry of index.sheets) {
    const part = entry.kind === 'worksheet' ? xmlPartOf(pkg, entry.partName) : undefined;
    if (!part) continue;
    const host = sheetNameKey(decodeXstring(entry.name));
    const about: StructureSubject = { kind: 'sheet-content', name: entry.name };
    for (const { el } of carriers(
      part.root,
      (e) => e.ns === NS.x && (e.local === 'dataRef' || e.local === 'controlPr'),
      undefined,
      (e) => e.ns === NS.x && e.local !== 'dataConsolidate' && e.local !== 'controls'
    )) {
      if (el.local === 'dataRef') {
        const why = source(el, part.partName);
        const range = attr(el, 'ref');
        if (why)
          return no(`${entry.name}: dataRef`, why, { ...about, ...(range ? { range } : {}) });
        continue;
      }
      for (const name of ['linkedCell', 'listFillRange']) {
        const text = attr(el, name);
        const why = text?.trim() ? reads(formulaOf(text), host) : undefined;
        if (why) return no(`${entry.name}: ${name}`, why, { kind: 'control', name: entry.name });
      }
    }
    if (host === block.sheet) continue;
    for (const rel of relationshipsOf(pkg, part.partName)) {
      const kind = LINKING_RELS.get(rel.type);
      const why = kind && rel.target ? linkedPart(rel.target, host) : undefined;
      if (why) return no(`${rel.target} (${entry.name})`, why, { kind: kind!, name: entry.name });
    }
  }

  const about: StructureSubject = { kind: 'workbook-content' };
  for (const n of xmlPartOf(pkg, index.mainPart)?.root.children ?? [])
    if (n.type === 'element' && !(n.ns === NS.x && WORKBOOK_SAFE.has(n.local)))
      if (mentions(n, needles))
        return no(`the workbook: ${n.local}`, 'an element names the sorted sheet', about);
  for (const rel of relationshipsOf(pkg, index.mainPart)) {
    if (WORKBOOK_RELS.has(rel.type) || CHECKED_RELS.has(rel.type) || !rel.target) continue;
    const why = linkedPart(rel.target, undefined);
    if (why) return no(rel.target, why, about);
  }
  return undefined;
}

const no = (subject: string, detail: string, about: StructureSubject): OpRejection => ({
  code: 'table-reference',
  subject,
  detail,
  about,
});

/** A reference as written in an attribute, without the `=` that a writer can put before it. */
const formulaOf = (text: string): string => text.trim().replace(/^=/, '');
