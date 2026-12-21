// Synthetic workbooks of the `files` checks. Each is built here from text by the repository's
// fixture builder, so no workbook of a user or of another application is involved, and the
// bytes are the same on every run (the ZIP writer writes no time).
//
// The content, by ECMA-376:
// - One worksheet `S` (Part 1, 18.2.19, `CT_Sheet`) with rows in order (18.3.1.73, `CT_Row`)
//   and a stored value in `x:c/x:v` (18.3.1.4, `CT_Cell`). A reset cell of a template can hold
//   a formula, `x:f` (18.3.1.40, `CT_CellFormula`).
// - A workbook whose one sheet is hidden (`x:sheet/@state`, Part 1, 18.18.68, `ST_SheetState`):
//   no visible worksheet, so its bytes do not open in the editor.
// - A Custom XML Data Storage part (Part 1, 15.2.5), the target of a workbook relationship
//   (12.3.23): content that the file inventory reports as kept and inert.
// - A template: the main part with the template content type of the Workbook part (Part 1,
//   12.3.23), set in its `Override` element (Part 2, 7.2.3.2.5). A macro-enabled template uses
//   the macro-enabled form, which ECMA-376 does not define.

import { readZip, writeZip } from '../../../../packages/ooxml-core/src/zip.ts';
import { buildXlsx, c, row } from '../../../fixtures/builder.ts';

/** The main-part `Override` of the builder: the workbook type, or its macro-enabled form. */
const MAIN_OVERRIDE = /(<Override PartName="\/xl\/workbook\.xml" ContentType="[^"]*\.)sheet(\.)/;
const CUSTOM_XML = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml';

/** One sheet `S`: A1 holds `value`, B1 the number 2. */
export function plainBook(value: number): Uint8Array {
  return buildXlsx({ sheets: [{ name: 'S', rows: row(1, [c('A1', value), c('B1', 2)]) }] });
}

/** One hidden sheet `S`: A1 holds 1. */
export function hiddenBook(): Uint8Array {
  return buildXlsx({ sheets: [{ name: 'S', state: 'hidden', rows: row(1, [c('A1', 1)]) }] });
}

/** `plainBook(1)` and one Custom XML Data Storage part. */
export function customXmlBook(): Uint8Array {
  return buildXlsx({
    sheets: [{ name: 'S', rows: row(1, [c('A1', 1), c('B1', 2)]) }],
    extraParts: [['/customXml/item1.xml', '', new TextEncoder().encode('<data/>'), CUSTOM_XML]],
  });
}

/** The number of ZIP entries of `bytes`: the parts that a read gives, the content types included. */
export function entryCount(bytes: Uint8Array): number {
  const zip = readZip(bytes);
  if (!zip.ok) throw new Error('a generated workbook does not read as a ZIP archive');
  return zip.entries.size;
}

/**
 * `bytes` with the template form of the main part's content type: the `sheet` segment of the
 * workbook type, or of its macro-enabled form, becomes `template`.
 */
function asTemplate(bytes: Uint8Array): Uint8Array {
  const zip = readZip(bytes);
  if (!zip.ok) throw new Error('a generated workbook does not read as a ZIP archive');
  const entries = new Map(zip.entries);
  const name = [...entries.keys()].find((k) => k.toLowerCase() === '/[content_types].xml');
  if (!name) throw new Error('a generated workbook has no content types');
  const text = new TextDecoder().decode(entries.get(name));
  if (!MAIN_OVERRIDE.test(text)) throw new Error('a generated workbook has no main type');
  entries.set(name, new TextEncoder().encode(text.replace(MAIN_OVERRIDE, '$1template$2')));
  return writeZip(entries);
}

/**
 * A template with one sheet `S`: A1 holds the input 5. With `formula`, B1 holds `A1*2` with the
 * stored value 10, so a reset of `A1:B1` meets a formula.
 */
export function template(opts: { readonly macro?: boolean; readonly formula?: boolean } = {}) {
  const b1 = opts.formula ? c('B1', 10, { f: 'A1*2' }) : c('B1', 2);
  const bytes = buildXlsx({
    sheets: [{ name: 'S', rows: row(1, [c('A1', 5), b1]) }],
    ...(opts.macro ? { macroEnabled: true } : {}),
  });
  return asTemplate(bytes);
}
