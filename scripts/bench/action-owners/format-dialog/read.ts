// An independent reader of saved bytes for the number format dialog checks. It does not use the
// engine's reader, so a defect in the store cannot confirm its own output. It reads only what a
// check asserts: the content of each cell of the first worksheet, its cell format record, and
// the custom number format codes.
//
// ECMA-376 Part 1 (Transitional schema `sml.xsd`):
// - A cell is `x:c` (18.3.1.4, `CT_Cell`): its type `@t` (`ST_CellType`, default `n`), its cell
//   format index `@s` (default 0), its formula `x:f` (18.3.1.40, `CT_CellFormula`), its value `x:v`
//   (18.3.1.96, `ST_Xstring`), and its inline string `x:is` (`CT_Rst`). The reader keeps the
//   type, the value, the formula and the inline string of each cell. The fixture has only numbers.
// - The index selects an `x:xf` (18.8.45, `CT_Xf`) of `x:cellXfs` (18.8.10, `CT_CellXfs`). The
//   reader keeps its `@numFmtId`, and the rest of the record (every other attribute, such as
//   `@fontId` and the `apply*` flags, and every child) as one canonical text.
// - `@numFmtId` names a built-in format, or an `x:numFmt` (18.8.30, `CT_NumFmt`) of `x:numFmts`
//   (18.8.31, `CT_NumFmts`) by its `@numFmtId`, with the code in `@formatCode`.
//
// The reader is bounded. It refuses a package over `MAX_BYTES`. It decompresses at most four
// parts: the workbook, its relationships and the styles part first, then the one worksheet part
// that the first `x:sheet` names, and it refuses a part whose stated decompressed size is over
// `MAX_PART_BYTES` before it decompresses it. It refuses a sheet with more than `MAX_CELLS`
// cells and a list with more than `MAX_FORMATS` records, and scans with linear expressions.
// Every input is the generated workbook or the editor's save of it.

import { strFromU8, unzipSync } from 'fflate';

const MAX_BYTES = 4 * 1024 * 1024;
const MAX_PART_BYTES = 4 * 1024 * 1024;
const MAX_CELLS = 1_000;
const MAX_FORMATS = 1_000;

/** One cell: its canonical content and its cell format index. */
export interface CellRead {
  /** The cell type and every child. Only a sole numeric value has a canonical representation. */
  readonly content: string;
  readonly xf: number;
}

/** One cell format record: its `@numFmtId`, and the rest of the record as canonical text. */
export interface XfRead {
  readonly numFmtId: number;
  /** The other attributes, sorted, as `name=value;...`, then `|` and the children as written. */
  readonly rest: string;
}

export interface StyleRead {
  readonly cells: ReadonlyMap<string, CellRead>;
  readonly xfs: readonly XfRead[];
  /** The custom codes by `@numFmtId`, with the XML escapes of `@formatCode` resolved. */
  readonly numFmts: ReadonlyMap<number, string>;
}

export type Read = { readonly ok: true; readonly facts: StyleRead } | { readonly ok: false };

// Match one complete attribute at a time. Both quote styles and spaces around = are legal.
function pairs(tag: string) {
  return [...tag.matchAll(/\s([\w:.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)].map(
    (m) => [m[1]!, m[2] ?? m[3]!] as const
  );
}
const attr = (tag: string, name: string): string | null =>
  pairs(tag).find(([key]) => key === name)?.[1] ?? null;

const ENTITIES: Readonly<Record<string, string>> = {
  amp: '&',
  lt: '<',
  gt: '>',
  quot: '"',
  apos: "'",
};
const unescape = (text: string): string =>
  text.replace(/&(amp|lt|gt|quot|apos);/g, (_, n: string) => ENTITIES[n]!);

/** The first cell format or number format list in a generated control file. */
function body(xml: string, list: 'cellXfs' | 'numFmts'): string {
  const pattern = list === 'cellXfs' ? /<(?:\w+:)?cellXfs[\s>]/ : /<(?:\w+:)?numFmts[\s>]/;
  const open = pattern.exec(xml);
  if (!open) return '';
  const close = xml.indexOf(list + '>', open.index + open[0].length);
  return xml.slice(open.index, close === -1 ? xml.length : close);
}

/** Match a whole item, including its body, or stop at its own self-closing tag. */
const ITEMS = {
  xf: /(<(?:\w+:)?xf(?:\s[^>]*?)?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?xf>)/g,
  numFmt: /(<(?:\w+:)?numFmt(?:\s[^>]*?)?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?numFmt>)/g,
  c: /(<(?:\w+:)?c(?:\s[^>]*?)?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?c>)/g,
};
function elements(xml: string, item: keyof typeof ITEMS): { tag: string; inner: string }[] {
  return [...xml.matchAll(ITEMS[item])].map((m) => ({ tag: m[1]!, inner: m[2] ?? '' }));
}

/** The attributes of a start tag but `skip`, sorted by name, as `name=value;...`. */
function attributes(tag: string, skip: string): string {
  const sorted = pairs(tag)
    .filter(([name]) => name !== skip)
    .sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0));
  return sorted.map(([n, v]) => `${n}=${v}`).join(';');
}

/** The first worksheet's part name, from the workbook and its relationships. */
function firstSheet(files: Record<string, Uint8Array>): string | null {
  const workbook = files['xl/workbook.xml'];
  const rels = files['xl/_rels/workbook.xml.rels'];
  if (!workbook || !rels) return null;
  const sheet = /<(?:\w+:)?sheet\s[^>]*>/.exec(strFromU8(workbook))?.[0];
  const id = sheet ? attr(sheet, 'r:id') : null;
  if (!id) return null;
  for (const rel of strFromU8(rels).match(/<Relationship\s[^>]*>/g) ?? []) {
    if (attr(rel, 'Id') !== id) continue;
    const target = attr(rel, 'Target');
    return target ? (target.startsWith('/') ? target.slice(1) : `xl/${target}`) : null;
  }
  return null;
}

/** The parts of `bytes` named in `names`, or null when one is too large or the zip is invalid. */
function unzipParts(
  bytes: Uint8Array,
  names: readonly string[]
): Record<string, Uint8Array> | null {
  let tooLarge = false;
  try {
    const files = unzipSync(bytes, {
      filter: (f) => {
        if (!names.includes(f.name)) return false;
        if (f.originalSize > MAX_PART_BYTES) tooLarge = true;
        return !tooLarge;
      },
    });
    return tooLarge ? null : files;
  } catch {
    return null;
  }
}

/** Reads the cells, the cell formats and the custom codes of `bytes`. */
export function readStyles(bytes: Uint8Array): Read {
  if (bytes.byteLength > MAX_BYTES) return { ok: false };
  const files = unzipParts(bytes, [
    'xl/workbook.xml',
    'xl/_rels/workbook.xml.rels',
    'xl/styles.xml',
  ]);
  const path = files ? firstSheet(files) : null;
  if (!files || !path) return { ok: false };
  const sheet = unzipParts(bytes, [path])?.[path];
  const styles = files['xl/styles.xml'];
  if (!sheet || !styles) return { ok: false };
  const stylesXml = strFromU8(styles);
  const xfEls = elements(body(stylesXml, 'cellXfs'), 'xf');
  const fmtEls = elements(body(stylesXml, 'numFmts'), 'numFmt');
  if (xfEls.length > MAX_FORMATS || fmtEls.length > MAX_FORMATS) return { ok: false };
  const numFmts = new Map<number, string>();
  for (const { tag } of fmtEls) {
    const id = Number(attr(tag, 'numFmtId'));
    const code = attr(tag, 'formatCode');
    if (!Number.isInteger(id) || code === null || numFmts.has(id)) return { ok: false };
    numFmts.set(id, unescape(code));
  }
  const xfs = xfEls.map(({ tag, inner }) => ({
    numFmtId: Number(attr(tag, 'numFmtId') ?? 0),
    rest: `${attributes(tag, 'numFmtId')}|${inner}`,
  }));
  const cells = new Map<string, CellRead>();
  for (const { tag, inner } of elements(strFromU8(sheet), 'c')) {
    const ref = attr(tag, 'r');
    if (!ref || cells.has(ref) || cells.size >= MAX_CELLS) return { ok: false };
    // A numeric cell in this fixture has exactly one value. A second value, an empty
    // formula, or any other extra child is a different result, even if the first value matches.
    const value = /^\s*<(?:\w+:)?v>([^<]*)<\/(?:\w+:)?v>\s*$/.exec(inner);
    const content = JSON.stringify([
      attr(tag, 't') ?? 'n',
      value ? 'value' : 'other',
      value?.[1] ?? inner,
    ]);
    cells.set(ref, { content, xf: Number(attr(tag, 's') ?? 0) });
  }
  return { ok: true, facts: { cells, xfs, numFmts } };
}

/** The effective format of a cell: its record and its custom code, or undefined when absent. */
export function formatOf(
  facts: StyleRead,
  ref: string
): { readonly id: number; readonly code: string | null; readonly rest: string } | undefined {
  const cell = facts.cells.get(ref);
  const xf = cell ? facts.xfs[cell.xf] : undefined;
  if (!xf) return undefined;
  return { id: xf.numFmtId, code: facts.numFmts.get(xf.numFmtId) ?? null, rest: xf.rest };
}
