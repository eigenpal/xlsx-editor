// An independent reader of saved command workbooks (change `workbook-action-performance`, task
// 4.1). It checks the result of an action without the store reader of the engine: it unzips with
// `fflate` and reads the few elements that the checks need with plain text matching. It reads
// only packages that the editor saved from `commandWorkbook` (`workbooks.ts`), never input from
// outside the bench, and it bounds the parts and cells that it reads.
//
// The elements, by ECMA-376 Part 1: `x:sheet` (18.2.19) and the workbook relationships give the
// part of each sheet; `x:c` (18.3.1.4) with `x:f` (18.3.1.40), `x:v` (18.3.1.96) and `x:is`
// (18.3.1.53); `x:si` (18.4.8) of the shared string table; `x:col` (18.3.1.13); `x:calcPr`
// (18.2.2); `x:sheetProtection` (18.3.1.85); and `x:xf` (18.8.45) and `x:font` (18.8.22) with
// `x:sz` (18.4.11, `CT_FontSize`) for the font size of a cell.

import { unzipSync } from 'fflate';
import type { ModelCell } from './workbooks.ts';

/** The most parts and cells that one read accepts: far above any command workbook. */
const MAX_PARTS = 64;
const MAX_CELLS = 1_000_000;

const ENTITIES: Readonly<Record<string, string>> = {
  amp: '&',
  lt: '<',
  gt: '>',
  quot: '"',
  apos: "'",
};

function unescape(text: string): string {
  return text.replace(/&(amp|lt|gt|quot|apos);/g, (_, name: string) => ENTITIES[name]!);
}

/** The attributes of one start tag, by local name, unescaped. */
function attrs(tag: string): Map<string, string> {
  const out = new Map<string, string>();
  for (const m of tag.matchAll(/([A-Za-z_:][\w:.-]*)="([^"]*)"/g)) out.set(m[1]!, unescape(m[2]!));
  return out;
}

/** The text of every `t` element in `xml`, joined: the text of a string item or an inline string. */
function textOf(xml: string): string {
  let out = '';
  for (const m of xml.matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)) out += unescape(m[1]!);
  return out;
}

/** One saved cell: the model fields, and its cell format index. */
export interface SavedCell extends ModelCell {
  readonly style: number;
}

/** One saved sheet: the cells by reference, and the column records and protection. */
export interface SavedSheet {
  readonly partName: string;
  readonly cells: ReadonlyMap<string, SavedCell>;
  /** The attributes of each `x:col`, in document order. */
  readonly cols: readonly ReadonlyMap<string, string>[];
  readonly protectedSheet: boolean;
}

/** A saved command workbook, as the checks read it. */
export interface SavedWorkbook {
  readonly parts: ReadonlySet<string>;
  readonly sheets: ReadonlyMap<string, SavedSheet>;
  /** The attributes of `x:calcPr`. */
  readonly calcPr: ReadonlyMap<string, string>;
  /** Whether a workbook relationship or a content type override names the calculation chain. */
  readonly calcChainNamed: boolean;
  /** The font size of each cell format, by its index in `x:cellXfs`. */
  readonly xfFontSizes: readonly number[];
  /** The text of each part, for byte checks of a part that no command changes. */
  readonly bytes: ReadonlyMap<string, Uint8Array>;
}

const decoder = new TextDecoder();

/** Reads a saved command workbook. Throws for a package that it cannot read. */
export function readSaved(bytes: Uint8Array): SavedWorkbook {
  const files = unzipSync(bytes);
  const names = Object.keys(files);
  if (names.length > MAX_PARTS) throw new Error('the saved package has too many parts');
  const text = (name: string): string => {
    const part = files[name];
    if (!part) throw new Error(`the saved package has no ${name}`);
    return decoder.decode(part);
  };
  const workbook = text('xl/workbook.xml');
  const rels = text('xl/_rels/workbook.xml.rels');
  const types = text('[Content_Types].xml');
  const targets = new Map<string, string>();
  for (const m of rels.matchAll(/<Relationship\b[^>]*>/g)) {
    const a = attrs(m[0]);
    targets.set(a.get('Id')!, `xl/${a.get('Target')!.replace(/^\/?xl\//, '')}`);
  }

  const strings: string[] = [];
  if (files['xl/sharedStrings.xml'])
    for (const m of text('xl/sharedStrings.xml').matchAll(/<si>([\s\S]*?)<\/si>/g))
      strings.push(textOf(m[1]!));

  const sheets = new Map<string, SavedSheet>();
  let count = 0;
  for (const m of workbook.matchAll(/<sheet\b[^>]*>/g)) {
    const a = attrs(m[0]);
    const partName = targets.get(a.get('r:id')!)!;
    const xml = text(partName);
    const cells = new Map<string, SavedCell>();
    for (const c of xml.matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
      count += 1;
      if (count > MAX_CELLS) throw new Error('the saved package has too many cells');
      const ca = attrs(c[1]!);
      const body = c[2] ?? '';
      const f = /<f(?:\s[^>]*)?>([\s\S]*?)<\/f>/.exec(body);
      const v = /<v>([\s\S]*?)<\/v>/.exec(body);
      const type = ca.get('t');
      let value: string | undefined;
      if (type === 'inlineStr') value = textOf(body);
      else if (v) value = type === 's' ? strings[Number(unescape(v[1]!))] : unescape(v[1]!);
      const cell: SavedCell = {
        style: Number(ca.get('s') ?? 0),
        ...(value !== undefined ? { value } : {}),
        ...(f ? { formula: unescape(f[1]!) } : {}),
        ...(type === 's' ? { shared: true } : {}),
      };
      cells.set(ca.get('r')!, cell);
    }
    const cols = [...xml.matchAll(/<col\b[^>]*>/g)].map((x) => attrs(x[0]));
    sheets.set(a.get('name')!, {
      partName,
      cells,
      cols,
      protectedSheet: /<sheetProtection\b[^>]*\bsheet="(?:1|true)"/.test(xml),
    });
  }

  const styles = text('xl/styles.xml');
  const fontSizes = [
    ...(/<fonts\b[^>]*>([\s\S]*?)<\/fonts>/.exec(styles)?.[1] ?? '').matchAll(
      /<font\b[^>]*?(?:\/>|>([\s\S]*?)<\/font>)/g
    ),
  ].map((m) => Number(/<sz val="([^"]*)"/.exec(m[1] ?? '')?.[1] ?? Number.NaN));
  const xfFontSizes = [
    ...(/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(styles)?.[1] ?? '').matchAll(/<xf\b[^>]*>/g),
  ].map((m) => fontSizes[Number(attrs(m[0]).get('fontId') ?? 0)] ?? Number.NaN);

  const calcPrTag = /<calcPr\b[^>]*>/.exec(workbook)?.[0];
  return {
    parts: new Set(names),
    sheets,
    calcPr: calcPrTag ? attrs(calcPrTag) : new Map(),
    calcChainNamed: /calcChain/.test(rels) || /calcChain/.test(types),
    xfFontSizes,
    bytes: new Map(names.map((n) => [n, files[n]!])),
  };
}

/** Each difference between the stored cells of `sheet` and `model`, as text. Empty when none. */
export function modelDiff(sheet: SavedSheet, model: ReadonlyMap<string, ModelCell>): string[] {
  const out: string[] = [];
  const stored = new Map(
    [...sheet.cells].filter(([, c]) => c.value !== undefined || c.formula !== undefined)
  );
  for (const [ref, want] of model) {
    const got = stored.get(ref);
    if (!got) out.push(`${ref}: missing`);
    else if (
      got.value !== want.value ||
      got.formula !== want.formula ||
      Boolean(got.shared) !== Boolean(want.shared)
    )
      out.push(`${ref}: ${JSON.stringify(got)} is not ${JSON.stringify(want)}`);
  }
  for (const ref of stored.keys()) if (!model.has(ref)) out.push(`${ref}: not in the model`);
  return out;
}
