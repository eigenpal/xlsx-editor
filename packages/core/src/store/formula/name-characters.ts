// The characters of the names in typed formula text. The tokenizer reads each character past ASCII,
// `?` and `\` as part of a word, so that the text of a file stays readable. Typed `D5×E5` is then one
// name, and `“Kitchen”` too. This check finds the first character that no name holds, so that the
// formula is refused before it is written to `x:f` (`CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40).
//
// ECMA-376 Part 1:
// - 18.17.2.2: the operators. `×`, `÷` and `–` are not among them.
// - 18.17.2.5: a name has letters, digits, `_` and `.`, and can start with `\`.
// - 18.17.2.3: a sheet name with no apostrophes can hold more characters.
// - 18.17.2.1: text is between straight double quotes, and can hold any character.
//
// The grammar gives only Latin letters. Workbooks also use the letters, marks and digits of other
// scripts, so this check permits them, as `isTableName` does. It refuses only symbols, punctuation,
// spaces, hidden characters and numbers such as `²`. A name that the workbook holds is always
// permitted, with any character.
//
// Security (AGENTS.md, "Security"): the text is attacker-controlled. The scan is one forward pass.
// Each expression tests one character, and each name is compared in a `Set`.

import { wordEnd } from './tokenizer.ts';
import type { FormulaScope } from './references.ts';

/** Text without one of these has no character to check: `?`, `\`, or a character past ASCII. */
const SUSPECT = /[?\\\u0080-\uffff]/;
/** A character that no name holds. `$` marks an absolute reference, and `_` is `\p{Pc}`. */
const SYMBOL = /^(?:[^$_.\P{S}]|[^_.\P{P}]|[\p{Z}\p{Cc}\p{Cf}\p{No}])$/u;
/** Connector punctuation, and the joiners that some scripts need between letters. */
const JOINER = /^[\p{Pc}\u200c\u200d]$/u;
/** Punctuation that is part of a word between two letters, such as `l·l`. */
const INNER = /^[\u00b7\u0387\u05f3\u05f4\u0f0b\u2027\u30fb\uff65]$/;
const LETTER = /^[\p{L}\p{M}]$/u;

const fold = (s: string): string => s.toUpperCase();

/** Where the characters of `word` that no name holds are: the start of the first, the end of the last. */
function symbolsIn(word: string): { readonly first: number; readonly end: number } | null {
  if (!SUSPECT.test(word)) return null;
  const chars = [...word];
  let first = -1;
  let end = 0;
  let at = 0;
  for (let i = 0; i < chars.length; i += 1) {
    const c = chars[i]!;
    const next = at + c.length;
    const inner =
      INNER.test(c) && LETTER.test(chars[i - 1] ?? '') && LETTER.test(chars[i + 1] ?? '');
    if (SYMBOL.test(c) && !JOINER.test(c) && !inner && !(c === '\\' && i === 0)) {
      if (first < 0) first = at;
      end = next;
    }
    at = next;
  }
  return first < 0 ? null : { first, end };
}

/** The offset after the quoted text at `i`, where the mark is doubled inside. */
function quotedEnd(s: string, i: number): number {
  const mark = s[i];
  let j = i + 1;
  while (j < s.length && (s[j] !== mark || s[j + 1] === mark)) j += s[j] === mark ? 2 : 1;
  return j + 1;
}

/** The offset after the brackets at `i`. An apostrophe escapes the next character. */
function bracketEnd(s: string, i: number): number {
  let depth = 0;
  for (let j = i; j < s.length; j += 1) {
    if (s[j] === "'") j += 1;
    else if (s[j] === '[') depth += 1;
    else if (s[j] === ']' && --depth === 0) return j + 1;
  }
  return s.length;
}

/** The offset after `Sheet!` or `First:Last!` at `i`, or -1. */
function prefixEnd(s: string, i: number): number {
  let end = wordEnd(s, i);
  if (end > i && s[end] === ':') end = Math.max(end, wordEnd(s, end + 1));
  return end > i && s[end] === '!' ? end + 1 : -1;
}

/**
 * The offset in typed formula text (without its `=`) of the first character that cannot be there,
 * or -1. It reads the text of an incomplete formula too. It says nothing about a sheet name that
 * the workbook does not hold: `checkFormulaReferences` refuses that one.
 */
export function formulaSymbolAt(text: string, scope: FormulaScope): number {
  if (!SUSPECT.test(text)) return -1;
  let i = 0;
  while (i < text.length) {
    const c = text[i]!;
    if (c === '"' || c === "'") {
      i = quotedEnd(text, i);
      continue;
    }
    if (c === '[') {
      const structured = i > 0 && wordEnd(text, i - 1) === i;
      i = bracketEnd(text, i);
      // `[1]Sheet!`: the sheet of another workbook. Its names are not known here.
      if (!structured) i = Math.max(i, prefixEnd(text, i));
      continue;
    }
    // The one error literal that holds a character of a word (18.17.3).
    if (c === '#' && fold(text.slice(i, i + 6)) === '#NAME?') {
      i += 6;
      continue;
    }
    const end = wordEnd(text, i);
    if (end === i) {
      i += 1;
      continue;
    }
    const word = text.slice(i, end);
    const symbols = symbolsIn(word);
    if (!symbols) {
      i = end;
      continue;
    }
    const prefix = prefixEnd(text, i);
    const sheets = prefix > 0 ? text.slice(i, prefix - 1).split(':') : [];
    if (sheets.length > 0 && sheets.every((s) => scope.sheets.has(fold(s)))) {
      i = prefix;
      continue;
    }
    if (text[end] === '!') {
      // `D5×Data!E5` and `‘Data’!E5`: symbols around the name of a sheet. Any other name is an
      // unknown sheet.
      const name = word.slice(symbols.end) || word.slice(1, -1);
      if (scope.sheets.has(fold(name))) return i + symbols.first;
    } else {
      const names = text[end] === '[' ? [scope.tables] : [scope.names, scope.wrapped];
      if (!names.some((known) => known?.has(fold(word)))) return i + symbols.first;
    }
    i = end;
  }
  return -1;
}
