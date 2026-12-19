// An independent reader of saved bytes for the route checks. It does not use the engine's
// reader, so a defect in the store cannot confirm its own output. It reads only what a check
// asserts: the stored value and the font weight and posture of one cell of the first worksheet.
//
// ECMA-376 Part 1: a cell is `x:c` (18.3.1.4, `CT_Cell`) with its cell format index `@s` and
// its value `x:v` (18.3.1.96). The index selects an `x:xf` of `x:cellXfs` (18.8.10), whose
// `@fontId` selects an `x:font` of `x:fonts` (18.8.23). Bold is `x:b` (18.8.2) and italic is
// `x:i` (18.8.26), both `CT_BooleanProperty`, whose `@val` defaults to true.
//
// The reader is bounded: it reads three parts, refuses a package over `MAX_BYTES`, and scans
// with linear expressions. Every input is a generated workbook or the editor's save of one.

import { unzipSync, strFromU8 } from 'fflate';

/** The largest package that the reader opens. The generated inputs are a few kilobytes. */
const MAX_BYTES = 4 * 1024 * 1024;

/** What the reader finds about one cell. */
export interface CellFacts {
  /** The text of `x:v`, or null when the cell or its value is absent. */
  readonly value: string | null;
  /** The cell format index, 0 when `@s` is absent. */
  readonly xf: number;
  readonly bold: boolean;
  readonly italic: boolean;
}

/** The facts of a saved package, or the reason it does not read. */
export type PackageFacts =
  | { readonly ok: true; readonly cells: ReadonlyMap<string, CellFacts> }
  | {
      readonly ok: false;
      readonly reason: 'too-large' | 'not-zip' | 'missing-part' | 'too-many-cells';
    };

/** The most cells that `readAllCells` reads. The generated inputs hold three. */
const MAX_CELLS = 1_000;

const attr = (tag: string, name: string): string | null =>
  new RegExp(`\\s${name}="([^"]*)"`).exec(tag)?.[1] ?? null;

/** The items of one list element (`x:cellXfs`, `x:fonts`), each as its whole XML. */
function items(xml: string, list: string, item: string): string[] {
  const open = new RegExp(`<(?:\\w+:)?${list}[\\s>]`).exec(xml);
  if (!open) return [];
  const close = xml.indexOf(`${list}>`, open.index + open[0].length);
  const body = xml.slice(open.index, close === -1 ? xml.length : close);
  // The attributes match lazily, so a self-closing item ends at its own `/>` and never runs on
  // to the closing tag of the next item.
  const re = new RegExp(
    `<(?:\\w+:)?${item}(?:\\s[^>]*?)?(?:/>|>[\\s\\S]*?</(?:\\w+:)?${item}>)`,
    'g'
  );
  return body.match(re) ?? [];
}

/** Whether a `CT_BooleanProperty` child is present and true. */
function flag(font: string, name: string): boolean {
  const m = new RegExp(`<(?:\\w+:)?${name}(\\s[^>]*)?/?>`).exec(font);
  if (!m) return false;
  const val = attr(m[0], 'val');
  return val === null || val === '1' || val === 'true';
}

/** The first worksheet's part name, from the workbook and its relationships. */
function firstSheetPath(files: Record<string, Uint8Array>): string | null {
  const workbook = files['xl/workbook.xml'];
  const rels = files['xl/_rels/workbook.xml.rels'];
  if (!workbook || !rels) return null;
  const sheet = /<(?:\w+:)?sheet\s[^>]*>/.exec(strFromU8(workbook))?.[0];
  const id = sheet ? /\sr:id="([^"]*)"/.exec(sheet)?.[1] : undefined;
  if (!id) return null;
  for (const rel of strFromU8(rels).match(/<Relationship\s[^>]*>/g) ?? []) {
    if (attr(rel, 'Id') !== id) continue;
    const target = attr(rel, 'Target');
    if (!target) return null;
    return target.startsWith('/') ? target.slice(1) : `xl/${target}`;
  }
  return null;
}

/** Reads the cells named in `refs` from the first worksheet of `bytes`. */
export function readCells(bytes: Uint8Array, refs: readonly string[]): PackageFacts {
  return readSheet(bytes, () => refs);
}

/**
 * Reads every cell that the first worksheet of `bytes` holds, and each cell of `refs` even when
 * it is absent, so a comparison of two saves sees a cell that one of them adds or drops.
 */
export function readAllCells(bytes: Uint8Array, refs: readonly string[]): PackageFacts {
  return readSheet(bytes, (sheetXml) => {
    const all = new Set(refs);
    for (const m of sheetXml.matchAll(/<(?:\w+:)?c\s[^>]*?\br="([A-Z]{1,3}[0-9]{1,7})"/g)) {
      all.add(m[1]!);
      if (all.size > MAX_CELLS) return null;
    }
    return [...all];
  });
}

function readSheet(
  bytes: Uint8Array,
  refsOf: (sheetXml: string) => readonly string[] | null
): PackageFacts {
  if (bytes.byteLength > MAX_BYTES) return { ok: false, reason: 'too-large' };
  let files: Record<string, Uint8Array>;
  try {
    files = unzipSync(bytes, {
      filter: (f) =>
        f.name === 'xl/workbook.xml' ||
        f.name === 'xl/_rels/workbook.xml.rels' ||
        f.name === 'xl/styles.xml' ||
        f.name === '[Content_Types].xml' ||
        /^xl\/worksheets\/[\w.-]+\.xml$/.test(f.name),
    });
  } catch {
    return { ok: false, reason: 'not-zip' };
  }
  const sheetPath = firstSheetPath(files);
  const sheet = sheetPath ? files[sheetPath] : undefined;
  const styles = files['xl/styles.xml'];
  if (!sheet || !styles || !files['[Content_Types].xml'])
    return { ok: false, reason: 'missing-part' };
  const stylesXml = strFromU8(styles);
  const xfs = items(stylesXml, 'cellXfs', 'xf');
  const fonts = items(stylesXml, 'fonts', 'font');
  const sheetXml = strFromU8(sheet);
  const refs = refsOf(sheetXml);
  if (!refs) return { ok: false, reason: 'too-many-cells' };
  const cells = new Map<string, CellFacts>();
  for (const ref of refs) {
    const m = new RegExp(
      `<(?:\\w+:)?c\\s[^>]*r="${ref}"[^>]*?(?:/>|>([\\s\\S]*?)</(?:\\w+:)?c>)`
    ).exec(sheetXml);
    const tag = m ? /^<[^>]*>/.exec(m[0])![0] : '';
    const xf = Number(attr(tag, 's') ?? 0);
    const value = m?.[1] ? (/<(?:\w+:)?v>([^<]*)</.exec(m[1])?.[1] ?? null) : null;
    const fontId = Number(attr(xfs[xf] ?? '', 'fontId') ?? 0);
    const font = fonts[fontId] ?? '';
    cells.set(ref, { value, xf, bold: flag(font, 'b'), italic: flag(font, 'i') });
  }
  return { ok: true, cells };
}
