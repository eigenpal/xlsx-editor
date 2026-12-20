// The column part of a structured reference (change `workbook-table-editing`, task 2.1): which
// columns and special items a reference such as `Sales[[#This Row],[Qty]:[Price]]` names. The
// reference check (`references.ts`) reads it to decide whether a column edit changes what the
// reference names. It reads text only.
//
// The forms are the ones that the formula tokenizer reads as one structured reference
// (`formula/tokenizer.ts`, `readStructured`): after the table name, one bracketed body that is
// empty (`[]`), a special item (`[#All]`), a column (`[Qty]`), the current row shorthand
// (`[@Qty]`, `[@[Unit price]]`, `[@]`), or a list of bracketed items separated by `,` and `:`
// (`[[#Headers],[Qty]:[Price]]`). Inside a column name an apostrophe escapes the next character
// (`[Sales 'Q1']`), as the tokenizer reads it. Any other form is `undefined`: a caller that
// cannot read a reference treats it as one that names the change, never as one that does not.
//
// Padding: a column name is `x:tableColumn/@name` (`CT_TableColumn`, ECMA-376 Part 1, 18.5.1.3),
// an `ST_Xstring` (22.9.2.19) that can start or end with a space, such as ` Qty `. The formula
// grammar of 18.17.2 does not define the structured reference form, so the local standard does
// not say whether `[ Qty ]` names the column ` Qty ` or the column `Qty`. The reader keeps both:
// `name` is the trimmed name, and `padded` the name as written, when the two differ. A caller
// that compares names counts a padded item as naming either column, so an ambiguous reference
// refuses an edit of either one.

/**
 * One item of a structured reference. Column names are unescaped and not folded. `name`, `from`
 * and `to` are trimmed. The `padded` forms are the names as written, only when they differ.
 */
export type SpecItem =
  | { readonly kind: 'special'; readonly name: string }
  | { readonly kind: 'column'; readonly name: string; readonly padded?: string }
  | {
      readonly kind: 'range';
      readonly from: string;
      readonly to: string;
      readonly fromPadded?: string;
      readonly toPadded?: string;
    };

/** The names that a column item or a range end can name: the trimmed one, then the padded one. */
export function itemNames(name: string, padded: string | undefined): readonly string[] {
  return padded === undefined ? [name] : [name, padded];
}

/** The most items that one reference can hold before it is refused as unreadable. */
const MAX_ITEMS = 64;

/** The text of a column name with each `'` escape removed. */
function unescape(raw: string): string {
  let out = '';
  for (let i = 0; i < raw.length; i += 1) {
    if (raw.charCodeAt(i) === 39 /* ' */ && i + 1 < raw.length) i += 1;
    out += raw[i];
  }
  return out;
}

/** One bracketed item `[ ... ]` from `start` (the `[`): its content and the index after `]`. */
function bracketed(
  s: string,
  start: number
): { readonly text: string; readonly end: number } | undefined {
  if (s.charCodeAt(start) !== 91 /* [ */) return undefined;
  for (let i = start + 1; i < s.length; i += 1) {
    const c = s.charCodeAt(i);
    if (c === 39) i += 1;
    else if (c === 91) return undefined;
    else if (c === 93 /* ] */) return { text: s.slice(start + 1, i), end: i + 1 };
  }
  return undefined;
}

const item = (text: string): SpecItem | undefined => {
  const t = text.trim();
  if (t.length === 0) return undefined;
  if (t.charCodeAt(0) === 35 /* # */) return { kind: 'special', name: t.toUpperCase() };
  const name = unescape(t);
  const written = unescape(text);
  return written === name ? { kind: 'column', name } : { kind: 'column', name, padded: written };
};

/** A list of bracketed items separated by `,` and `:`, such as `[#Data],[A]:[B]`. */
function list(s: string): readonly SpecItem[] | undefined {
  // First pass: the bracketed items and the separator after each one.
  const items: SpecItem[] = [];
  const seps: number[] = [];
  let i = 0;
  for (;;) {
    while (s.charCodeAt(i) === 32) i += 1;
    const b = bracketed(s, i);
    const it = b ? item(b.text) : undefined;
    if (!b || !it || items.length >= MAX_ITEMS) return undefined;
    items.push(it);
    i = b.end;
    while (s.charCodeAt(i) === 32) i += 1;
    if (i >= s.length) break;
    const sep = s.charCodeAt(i);
    if (sep !== 44 /* , */ && sep !== 58 /* : */) return undefined;
    seps.push(sep);
    i += 1;
  }
  // Second pass: two columns around a `:` are one range; a range is never chained.
  const out: SpecItem[] = [];
  for (let k = 0; k < items.length;) {
    const it = items[k]!;
    if (seps[k] === 58) {
      const to = items[k + 1];
      if (it.kind !== 'column' || to?.kind !== 'column' || seps[k + 1] === 58) return undefined;
      out.push({
        kind: 'range',
        from: it.name,
        to: to.name,
        ...(it.padded === undefined ? {} : { fromPadded: it.padded }),
        ...(to.padded === undefined ? {} : { toPadded: to.padded }),
      });
      k += 2;
    } else {
      out.push(it);
      k += 1;
    }
  }
  return out;
}

/**
 * The items of the bracketed body of a structured reference, after its table name: `[...]`.
 * An empty list is the whole table without its header and totals (`Sales[]`). Undefined for a
 * form that this reader does not know.
 */
export function structuredItems(spec: string): readonly SpecItem[] | undefined {
  if (spec.charCodeAt(0) !== 91 || spec.charCodeAt(spec.length - 1) !== 93) return undefined;
  const body = spec.slice(1, -1);
  const trimmed = body.trim();
  if (trimmed.length === 0) return [];
  if (trimmed.charCodeAt(0) === 64 /* @ */) {
    // The text after `@` as written, with its padding, so that `[@ Qty ]` keeps ` Qty `.
    const after = body.slice(body.indexOf('@') + 1);
    const rest = after.trim();
    const thisRow: SpecItem = { kind: 'special', name: '#THIS ROW' };
    if (rest.length === 0) return [thisRow];
    if (rest.charCodeAt(0) === 91) {
      const items = list(rest);
      return items ? [thisRow, ...items] : undefined;
    }
    const it = item(after);
    return it && it.kind === 'column' ? [thisRow, it] : undefined;
  }
  if (trimmed.charCodeAt(0) === 91) return list(trimmed);
  const it = item(body);
  return it ? [it] : undefined;
}
