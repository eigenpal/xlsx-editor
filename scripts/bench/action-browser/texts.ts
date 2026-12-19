// Synthetic inputs of the browser cache calibration, shared by the page and the runner. They are
// pure functions with no DOM and no Node import, so the page and the runner make the same texts
// from the same numbers. No workbook, file, or user value enters the calibration.
//
// `advancesFromFont` is the independent answer for the measurer reads. It reads the font tables
// directly (`head`, `hhea`, `hmtx` and a format 4 `cmap` subtable of the OpenType font format) and
// never calls HarfBuzz or the layout lane. With ligatures and kerning off, the HarfBuzz advance of
// each character of the synthetic alphabet is the `hmtx` advance of its glyph, divided by the
// units per em. No ECMA-376 subclause applies: the advance cache is an internal detail of text
// measurement, and the standard does not describe it.

/** The characters of the synthetic texts: ASCII letters and digits, with no ligature or mark. */
export const TEXT_ALPHABET = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789';

/** The separator after the index of each text. */
export const TEXT_SEPARATOR = '-';

/** Every character that a synthetic text can hold. */
export const TEXT_CHARACTERS = `${TEXT_ALPHABET}${TEXT_SEPARATOR}`;

/** The shortest text: six index characters, a separator and at least one filler character. */
export const MIN_TEXT_LENGTH = 8;

/** The longest text that the calibration makes, far below the measurer's `MAX_TEXT`. */
export const MAX_TEXT_LENGTH = 256;

/** The largest text index: six base-36 digits. */
export const MAX_TEXT_INDEX = 36 ** 6 - 1;

/** The largest seed: a 31-bit whole number. */
export const MAX_SEED = 0x7fffffff;

/**
 * The synthetic text of `index` in the set of `seed`, `length` characters long. The first six
 * characters hold the index in base 36, so two indexes never give the same text. The rest comes
 * from a xorshift generator over the seed and the index, so texts of one set differ in more than
 * their first characters.
 */
export function syntheticText(seed: number, index: number, length: number): string {
  if (!Number.isInteger(seed) || seed < 0 || seed > MAX_SEED) throw new RangeError('bad seed');
  if (!Number.isInteger(index) || index < 0 || index > MAX_TEXT_INDEX)
    throw new RangeError('bad text index');
  if (!Number.isInteger(length) || length < MIN_TEXT_LENGTH || length > MAX_TEXT_LENGTH)
    throw new RangeError('bad text length');
  let state = (seed ^ Math.imul(index + 1, 0x9e3779b1)) >>> 0 || 1;
  // An array join gives one flat string. Repeated `+=` would give a chain of string nodes, whose
  // retained size depends on the engine's string representation.
  const chars = [...index.toString(36).padStart(6, '0'), TEXT_SEPARATOR];
  while (chars.length < length) {
    state ^= state << 13;
    state >>>= 0;
    state ^= state >>> 17;
    state ^= state << 5;
    state >>>= 0;
    chars.push(TEXT_ALPHABET[state % TEXT_ALPHABET.length]!);
  }
  return chars.join('');
}

/** The table records of an sfnt font, by tag. */
function tablesOf(view: DataView): Map<string, { offset: number; length: number }> {
  if (view.byteLength < 12) throw new Error('font: too short for a table directory');
  const count = view.getUint16(4);
  if (12 + count * 16 > view.byteLength) throw new Error('font: table directory past the end');
  const tables = new Map<string, { offset: number; length: number }>();
  for (let i = 0; i < count; i += 1) {
    const at = 12 + i * 16;
    const tag = String.fromCharCode(
      view.getUint8(at),
      view.getUint8(at + 1),
      view.getUint8(at + 2),
      view.getUint8(at + 3)
    );
    const offset = view.getUint32(at + 8);
    const length = view.getUint32(at + 12);
    if (offset + length > view.byteLength) throw new Error(`font: table ${tag} past the end`);
    tables.set(tag, { offset, length });
  }
  return tables;
}

/** The glyph of each code point of `wanted`, from the first format 4 Unicode BMP subtable. */
function glyphsOf(view: DataView, cmapAt: number, wanted: readonly number[]): Map<number, number> {
  const count = view.getUint16(cmapAt + 2);
  let subtable = -1;
  for (let i = 0; i < count && subtable < 0; i += 1) {
    const at = cmapAt + 4 + i * 8;
    const platform = view.getUint16(at);
    const encoding = view.getUint16(at + 2);
    const offset = view.getUint32(at + 4);
    const unicodeBmp = (platform === 3 && encoding === 1) || (platform === 0 && encoding === 3);
    if (unicodeBmp && view.getUint16(cmapAt + offset) === 4) subtable = cmapAt + offset;
  }
  if (subtable < 0) throw new Error('font: no format 4 Unicode cmap subtable');
  const segments = view.getUint16(subtable + 6) / 2;
  const ends = subtable + 14;
  const starts = ends + segments * 2 + 2;
  const deltas = starts + segments * 2;
  const ranges = deltas + segments * 2;
  const out = new Map<number, number>();
  for (const cp of wanted) {
    for (let s = 0; s < segments; s += 1) {
      if (cp > view.getUint16(ends + s * 2)) continue;
      const start = view.getUint16(starts + s * 2);
      if (cp < start) break;
      const delta = view.getInt16(deltas + s * 2);
      const rangeOffset = view.getUint16(ranges + s * 2);
      let glyph: number;
      if (rangeOffset === 0) glyph = (cp + delta) & 0xffff;
      else {
        const at = ranges + s * 2 + rangeOffset + (cp - start) * 2;
        const raw = view.getUint16(at);
        glyph = raw === 0 ? 0 : (raw + delta) & 0xffff;
      }
      out.set(cp, glyph);
      break;
    }
  }
  return out;
}

/** The units per em and the advance of each alphabet character of a font, from its tables. */
export interface FontAdvances {
  readonly unitsPerEm: number;
  /** The advance of each character of `TEXT_CHARACTERS`, in em. */
  readonly byChar: ReadonlyMap<string, number>;
}

/** Reads the advances of `TEXT_CHARACTERS` from the `hmtx` table of `bytes`. */
export function fontAdvances(bytes: Uint8Array): FontAdvances {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const tables = tablesOf(view);
  const need = (tag: string) => {
    const t = tables.get(tag);
    if (!t) throw new Error(`font: no ${tag} table`);
    return t.offset;
  };
  const unitsPerEm = view.getUint16(need('head') + 18);
  if (unitsPerEm < 16) throw new Error('font: bad unitsPerEm');
  const metrics = view.getUint16(need('hhea') + 34);
  const hmtx = need('hmtx');
  const chars = [...TEXT_CHARACTERS];
  const glyphs = glyphsOf(
    view,
    need('cmap'),
    chars.map((c) => c.codePointAt(0)!)
  );
  const byChar = new Map<string, number>();
  for (const c of chars) {
    const glyph = glyphs.get(c.codePointAt(0)!);
    if (!glyph) throw new Error(`font: no glyph for ${c}`);
    const at = hmtx + Math.min(glyph, metrics - 1) * 4;
    byChar.set(c, view.getUint16(at) / unitsPerEm);
  }
  return { unitsPerEm, byChar };
}

/** The independent advances of `text`, one for each character, in em. */
export function advancesFromFont(font: FontAdvances, text: string): number[] {
  return [...text].map((c) => {
    const advance = font.byChar.get(c);
    if (advance === undefined) throw new Error('text: a character outside the alphabet');
    return advance;
  });
}
