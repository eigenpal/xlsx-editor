// New workbooks: a blank workbook with one worksheet, and a workbook made from a template.
//
// A blank workbook has the parts that a workbook needs to open and edit: the content types
// (ECMA-376 Part 2, 7.2.3), the package relationship to the Workbook part (Part 1, 12.3.23), the
// workbook (`x:workbook`, `CT_Workbook`, 18.2.27) with one `x:sheet` (`CT_Sheet`, 18.2.19), the
// worksheet (`x:worksheet`, `CT_Worksheet`, 18.3.1.99) with an empty `x:sheetData` (18.3.1.80),
// a Styles part (12.3.20) with the Normal cell format, and a Theme part (Part 1, 14.2.7). The
// sheet name goes through the store's `renameSheet` op, so it takes the rules of a new sheet name.
//
// A workbook from a template is a separate document: new bytes, with the main part's content type
// changed from the template type to the workbook type of 12.3.23 (macro-enabled stays
// macro-enabled), in the `Override` element of the main part (Part 2, 7.2.3.2.5). The template
// bytes are never changed. Only the designated input ranges are reset, through one `clearValues`
// transaction of the document store. A reset is refused when its range holds a formula (`x:f`,
// `CT_CellFormula`, 18.3.1.40) or a locked cell of a protected sheet (`x:sheetProtection`,
// `CT_SheetProtection`, 18.3.1.85). Names, number formats, protection, formulas, and every part
// that the engine does not model stay as they are.

import { asciiFold, normalizePartName } from '@eigenpal/ooxml-core';
import { CONTENT_TYPE, NS } from '../package/namespaces.ts';
import {
  CONTENT_TYPES_PART,
  contentTypeOf,
  readXlsx,
  xmlPartOf,
  type PackagePart,
  type XlsxPackage,
} from '../package/package.ts';
import { attr } from '../package/query.ts';
import { parseXmlPart } from '../package/tree.ts';
import { isTemplateType, workbookTypeOf } from '../package/main-part-type.ts';
import { workbookBytes } from '../package/workbook-bytes.ts';
import { saveXlsx } from '../package-write/save.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import { protectionRefusal } from '../store/sheet-protection.ts';
import { rangeBounds, type RangeBox } from '../store/clear-range.ts';
import { withAttr } from '../store/tree-edit.ts';
import { sheetByName, workbookIndex } from '../workbook/workbook-index.ts';
import { sheetIndex } from '../workbook/sheet-index.ts';
import { cellMayHoldFormula } from '../workbook/cell-formula.ts';
import { formatCellRef } from '../cell-ref.ts';
import type { WorkbookOp } from '../store/ops.ts';

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const NS_X = NS.x;
const NS_R = NS.r;
const NS_A = NS.a;
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE_RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
/** The sheet name of the blank package before the rename: never shown, never saved. */
const PLACEHOLDER = 'S';

function blankParts(): Map<string, string> {
  const color = (name: string, value: string) =>
    `<a:${name}><a:srgbClr val="${value}"/></a:${name}>`;
  const fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
  const line = '<a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>';
  const effect = '<a:effectStyle><a:effectLst/></a:effectStyle>';
  const font = (kind: string) =>
    `<a:${kind}><a:latin typeface="Carlito"/><a:ea typeface=""/><a:cs typeface=""/></a:${kind}>`;
  return new Map([
    [
      '[Content_Types].xml',
      `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        `<Override PartName="/xl/workbook.xml" ContentType="${CONTENT_TYPE.workbook}"/>` +
        `<Override PartName="/xl/worksheets/sheet1.xml" ContentType="${CONTENT_TYPE.worksheet}"/>` +
        `<Override PartName="/xl/styles.xml" ContentType="${CONTENT_TYPE.styles}"/>` +
        `<Override PartName="/xl/theme/theme1.xml" ContentType="${CONTENT_TYPE.theme}"/>` +
        '</Types>',
    ],
    [
      '_rels/.rels',
      `${XML}<Relationships xmlns="${PACKAGE_RELS}">` +
        `<Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/>` +
        '</Relationships>',
    ],
    [
      'xl/workbook.xml',
      `${XML}<workbook xmlns="${NS_X}" xmlns:r="${NS_R}"><workbookPr/>` +
        '<bookViews><workbookView activeTab="0"/></bookViews>' +
        `<sheets><sheet name="${PLACEHOLDER}" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    ],
    [
      'xl/_rels/workbook.xml.rels',
      `${XML}<Relationships xmlns="${PACKAGE_RELS}">` +
        `<Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/>` +
        `<Relationship Id="rId2" Type="${R}/styles" Target="styles.xml"/>` +
        `<Relationship Id="rId3" Type="${R}/theme" Target="theme/theme1.xml"/>` +
        '</Relationships>',
    ],
    [
      'xl/worksheets/sheet1.xml',
      `${XML}<worksheet xmlns="${NS_X}" xmlns:r="${NS_R}">` +
        '<sheetViews><sheetView tabSelected="1" workbookViewId="0"/></sheetViews>' +
        '<sheetFormatPr defaultRowHeight="15"/><sheetData/></worksheet>',
    ],
    [
      'xl/styles.xml',
      `${XML}<styleSheet xmlns="${NS_X}">` +
        '<fonts count="1"><font><sz val="11"/><color theme="1"/><name val="Carlito"/><family val="2"/><scheme val="minor"/></font></fonts>' +
        '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
        '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>' +
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
        '<dxfs count="0"/><tableStyles count="0"/></styleSheet>',
    ],
    [
      'xl/theme/theme1.xml',
      `${XML}<a:theme xmlns:a="${NS_A}" name="Blank"><a:themeElements>` +
        '<a:clrScheme name="Blank">' +
        '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>' +
        '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>' +
        color('dk2', '44546A') +
        color('lt2', 'E7E6E6') +
        color('accent1', '4472C4') +
        color('accent2', 'ED7D31') +
        color('accent3', 'A5A5A5') +
        color('accent4', 'FFC000') +
        color('accent5', '5B9BD5') +
        color('accent6', '70AD47') +
        color('hlink', '0563C1') +
        color('folHlink', '954F72') +
        '</a:clrScheme>' +
        `<a:fontScheme name="Blank">${font('majorFont')}${font('minorFont')}</a:fontScheme>` +
        '<a:fmtScheme name="Blank">' +
        `<a:fillStyleLst>${fill}${fill}${fill}</a:fillStyleLst>` +
        `<a:lnStyleLst>${line}${line}${line}</a:lnStyleLst>` +
        `<a:effectStyleLst>${effect}${effect}${effect}</a:effectStyleLst>` +
        `<a:bgFillStyleLst>${fill}${fill}${fill}</a:bgFillStyleLst>` +
        '</a:fmtScheme></a:themeElements></a:theme>',
    ],
  ]);
}

/** The blank package, read once: the package is immutable, so every new workbook shares it. */
let blankPackage: XlsxPackage | undefined;

function blank(): XlsxPackage {
  if (blankPackage) return blankPackage;
  const parts = new Map<string, PackagePart>();
  // Each part goes through the bounded XML read of an opened file.
  for (const [name, text] of blankParts()) {
    const partName = `/${name}`;
    const read = parseXmlPart(partName, text);
    if (!read.ok)
      throw new Error(`the blank workbook part ${partName} does not read: ${read.reason}`);
    parts.set(partName, { kind: 'xml', partName, xml: read.part });
  }
  blankPackage = { parts };
  return blankPackage;
}

/**
 * Why a new workbook was not made. `sheet-name-invalid`, `sheet-name-too-long`, and the other
 * store codes come from the store op that wrote the change.
 *
 * - `not-a-template`: the bytes are a workbook, not a template.
 * - `not-a-package`: the bytes do not read as a workbook package.
 * - `template-content-type`: the main part takes its content type from a default, not from an
 *   `Override` element, so the engine cannot change it alone.
 * - `too-many-resets`: more reset ranges than `MAX_TEMPLATE_RESETS`.
 * - `reset-formula`: a reset range holds a formula.
 * - `save-failed`: the editor cannot write a valid copy after the reset.
 *
 * @public
 */
export interface NewWorkbookRefusal {
  readonly ok: false;
  readonly code: string;
  readonly detail?: string;
}

/** @public */
export type NewWorkbookResult =
  | { readonly ok: true; readonly bytes: Uint8Array<ArrayBuffer>; readonly resetRanges: number }
  | NewWorkbookRefusal;

/**
 * The bytes of a blank workbook with one empty worksheet named `sheetName`. A host passes a
 * translated name, such as the editor's new sheet name. The name takes the rules of a new sheet
 * name, so a refused name gives the store's refusal code.
 *
 * @public
 */
export function blankWorkbook(sheetName: string): NewWorkbookResult {
  const store = new WorkbookDocumentStore(blank());
  if (sheetName !== PLACEHOLDER) {
    const renamed = store.transact([{ op: 'renameSheet', sheet: PLACEHOLDER, name: sheetName }], {
      origin: 'system',
    });
    if (!renamed.ok) return { ok: false, ...renamed.rejection };
  }
  return { ok: true, bytes: saveXlsx(store.package), resetRanges: 0 };
}

/**
 * One designated input range of a template: the sheet name and an `A1` or `A1:C3` reference.
 *
 * @public
 */
export interface TemplateReset {
  readonly sheet: string;
  readonly ref: string;
}

/** The most reset ranges of one new workbook. @public */
export const MAX_TEMPLATE_RESETS = 256;

/**
 * A new workbook from the bytes of a template: the main part becomes a workbook (a macro-enabled
 * template becomes a macro-enabled workbook), and the values of each `resets` range are cleared.
 * The template bytes are never changed. A range that holds a formula is refused with
 * `reset-formula`, a locked cell of a protected sheet with `locked`. Everything else in the
 * template stays: names, formats, protection, formulas, and every part that the engine does not
 * model.
 *
 * @public
 */
export function workbookFromTemplate(
  template: Uint8Array | ArrayBuffer,
  resets: readonly TemplateReset[] = []
): NewWorkbookResult {
  if (!Array.isArray(resets)) return { ok: false, code: 'bad-reference', detail: 'not a list' };
  if (resets.length > MAX_TEMPLATE_RESETS)
    return { ok: false, code: 'too-many-resets', detail: `${resets.length} ranges` };
  // Each reset comes from the host: check its shape before any read.
  for (const reset of resets as readonly unknown[])
    if (
      reset === null ||
      typeof reset !== 'object' ||
      typeof (reset as TemplateReset).sheet !== 'string' ||
      typeof (reset as TemplateReset).ref !== 'string'
    )
      return { ok: false, code: 'bad-reference', detail: 'a reset needs a sheet and a ref' };
  const read = readXlsx(workbookBytes(template));
  if (!read.ok) return { ok: false, code: 'not-a-package', detail: read.error.reason };
  const index = workbookIndex(read.pkg);
  if (!index) return { ok: false, code: 'not-a-package', detail: 'no workbook part' };
  const type = contentTypeOf(read.pkg, index.mainPart);
  if (!isTemplateType(type)) return { ok: false, code: 'not-a-template', detail: type ?? '' };
  const converted = withMainType(read.pkg, index.mainPart, workbookTypeOf(type));
  if (!converted) return { ok: false, code: 'template-content-type', detail: index.mainPart };
  const ops: WorkbookOp[] = [];
  const boxes = new Map<string, RangeBox[]>();
  for (const reset of resets) {
    const box = typeof reset.ref === 'string' ? rangeBounds(reset.ref) : undefined;
    if (!box) return { ok: false, code: 'bad-reference', detail: String(reset.ref) };
    const op: WorkbookOp = { op: 'clearValues', sheet: reset.sheet, ref: reset.ref };
    const locked = protectionRefusal(converted, op);
    if (locked)
      return { ok: false, code: locked.code, ...(locked.detail ? { detail: locked.detail } : {}) };
    ops.push(op);
    const list = boxes.get(reset.sheet) ?? [];
    list.push(box);
    boxes.set(reset.sheet, list);
  }
  const formula = formulaInResets(converted, boxes);
  if (formula) return { ok: false, code: 'reset-formula', detail: formula };
  const store = new WorkbookDocumentStore(converted);
  if (ops.length > 0) {
    // A new document: the resets are its first state, so they keep no history.
    const done = store.transact(ops, { origin: 'system' });
    if (!done.ok) return { ok: false, ...done.rejection };
  }
  // A reset can clear a source cell. Write @invalid on the save copy before the
  // new workbook opens (CT_PivotCacheDefinition, ECMA-376 Part 1, 18.10.1.67).
  try {
    return { ok: true, bytes: saveXlsx(store.saveCopy()), resetRanges: ops.length };
  } catch {
    return { ok: false, code: 'save-failed' };
  }
}

/**
 * The package with the `Override` of `mainPart` set to `type`, or undefined when no `Override`
 * names the main part.
 */
function withMainType(pkg: XlsxPackage, mainPart: string, type: string): XlsxPackage | undefined {
  const ct = xmlPartOf(pkg, CONTENT_TYPES_PART);
  if (!ct) return undefined;
  const key = asciiFold(mainPart);
  let found = false;
  const children = ct.root.children.map((node) => {
    if (node.type !== 'element' || node.ns !== NS.ct || node.local !== 'Override') return node;
    const name = normalizePartName(attr(node, 'PartName') ?? '');
    if (!name.ok || asciiFold(name.partName) !== key) return node;
    found = true;
    return withAttr(node, 'ContentType', type);
  });
  if (!found) return undefined;
  const parts = new Map(pkg.parts);
  parts.set(CONTENT_TYPES_PART, {
    kind: 'xml',
    partName: CONTENT_TYPES_PART,
    xml: { ...ct, root: { ...ct.root, children } },
  });
  return { parts };
}

/** The first cell, as `Sheet!A1`, with a formula in a reset range, or undefined. */
function formulaInResets(
  pkg: XlsxPackage,
  boxes: ReadonlyMap<string, readonly RangeBox[]>
): string | undefined {
  const index = workbookIndex(pkg);
  if (!index) return undefined;
  for (const [name, list] of boxes) {
    const entry = sheetByName(index, name);
    const part = xmlPartOf(pkg, entry?.partName);
    if (!part) continue;
    const sheet = sheetIndex(part);
    if (sheet.formulas === 0 && !hasWrapped(sheet)) continue;
    // Each cell that exists, never each cell that a range names.
    for (const cell of sheet.cells.values()) {
      if (
        !list.some(
          ([t, l, b, r]) => cell.row >= t && cell.row <= b && cell.col >= l && cell.col <= r
        )
      )
        continue;
      if (cellMayHoldFormula(cell.el)) return `${entry!.name}!${formatCellRef(cell)}`;
    }
  }
  return undefined;
}

/**
 * Whether a sheet can hold a formula that the formula count leaves out: a cell with a child in
 * another namespace (`mc:AlternateContent`, or an `mc:ProcessContent` wrapper), which the cell rule
 * (`cellMayHoldFormula`) reads.
 */
function hasWrapped(sheet: ReturnType<typeof sheetIndex>): boolean {
  for (const cell of sheet.cells.values())
    for (const n of cell.el.children) if (n.type === 'element' && n.ns !== NS.x) return true;
  return false;
}
