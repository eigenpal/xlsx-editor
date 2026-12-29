// Function name completion and argument help for a formula that a user types. It reads the draft
// text only: no DOM, no workbook, and no evaluation. A suggestion or a hint says how to write a
// call. It never says that this engine calculates the function.
//
// ECMA-376 Part 1, 18.17.2.4 gives the call grammar that both functions follow: a function-name,
// "(" with no space before it (18.17.2), and arguments between commas. The other subclauses:
// - 18.17.2.1: in a string-constant, `""` is one quote. An array-constant holds constants only, and
//   its commas separate constants, not arguments.
// - 18.17.2.2: a comma in a parenthesized group is the union operator, not an argument separator.
// - 18.17.2.3: a sheet name in apostrophes doubles an apostrophe, and a workbook name is in brackets.
// - 18.17.5.1: `LOG10` alone is a cell reference, and `LOG10(` is a call.
// The text comes from the grid or the formula bar and, with its `=`, becomes `x:f`
// (`CT_CellFormula`, 18.3.1.40).
//
// A signature is formula notation: the parameter names of the "Syntax" section of each function,
// with `[ ]` around an option (18.17.7). It is not help text, so it takes no translation. Prose
// about a function belongs in the i18n catalog.
//
// Work: one forward pass that stops at the caret, over text no longer than the tokenizer's cap.
// The draft is incomplete by nature, so the strict tokenizer cannot read it.

import { PREDEFINED_FUNCTIONS } from '../store/formula/predefined-functions.generated.ts';
import { isA1Cell, MAX_FORMULA_DEPTH, MAX_FORMULA_LENGTH } from '../store/formula/tokenizer.ts';
import { functionCorrections } from './formula-corrections.ts';

/** One function that can complete the name at the caret. @internal */
export interface FormulaSuggestion {
  /** The function name, in upper case. */
  readonly name: string;
  /** The call in formula notation, such as `SUMIF(cell-range, selection-criteria, [sum-range])`. */
  readonly signature: string;
  /** The whole draft after the choice, with its `=` and the `(` of the call. */
  readonly text: string;
  /** The caret after the `(`, or after `()` for a function that takes no arguments. */
  readonly caret: number;
  /**
   * The draft has this whole name and its `(` already, so the choice changes no more than the case
   * of the name, and a caller can commit the formula with no choice. Such a row is always first.
   */
  readonly complete?: true;
  /**
   * The draft has another name, which this function only can stand for (`formulaCorrections`). No key
   * takes such a row before the user moves to it.
   */
  readonly correction?: true;
}

/** The call around the caret. @internal */
export interface FormulaHint {
  /** The function name, in upper case. */
  readonly name: string;
  /**
   * The parameters, with `[ ]` around an optional one. A list that repeats is written out to the
   * active argument and ends with `…`.
   */
  readonly args: readonly string[];
  /** The 0-based argument at the caret. It is past `args` when the call has too many arguments. */
  readonly active: number;
}

/** A required argument that a call does not have, in the words of its argument help. @internal */
export interface MissingArgument {
  /** The function name, in upper case, such as `ROUND`. */
  readonly function: string;
  /** The first parameter with no argument, such as `number-digits`. */
  readonly argument: string;
  /** The call in formula notation, such as `ROUND(x, number-digits)`. */
  readonly signature: string;
}

// Cap expansion of the draft even when a later catalogue adds more functions. The test in
// formula-suggest.test.ts checks that each initial still fits. ECMA-376 Part 1, 18.17.2.4
// defines function names. It does not specify the number or order of the choices.
/** Maximum number of function choices from the fixed list. @internal */
export const MAX_SUGGESTIONS = 24;

/** The most arguments a hint writes out or a press adds: the count that 18.17.2.4 gives as guidance. */
export const MAX_ARGUMENTS = 255;

/**
 * The offered functions, the most common first: the order of the list is the order of the
 * suggestions. Each row has the parameters of the "Syntax" section that its comment cites, all in
 * ECMA-376 Part 1. Parameters with `#` repeat as a group, numbered from 1. `argument-#` is the
 * argument-list of 18.17.2.4, which has at least one argument.
 */
/*!
 * The function and parameter names below come from the syntax of predefined functions in
 * ECMA-376 Part 1, 5th edition (2016), 18.17.7.1 to 18.17.7.356, (c) Ecma International. They are
 * a derivative work under item (iv) of the Ecma copyright notice, and the Ecma terms below apply
 * to them, not the Apache License of @xlsx-editor.dev/core.
 *
 * COPYRIGHT NOTICE
 *
 * © Ecma International
 *
 * By obtaining and/or copying this work, you (the licensee) agree that you have read, understood,
 * and will comply with the following terms and conditions.
 *
 * This document may be copied, published and distributed to others, and certain derivative works
 * of it may be prepared, copied, published, and distributed, in whole or in part, provided that
 * the above copyright notice and this Copyright License and Disclaimer are included on all such
 * copies and derivative works. The only derivative works that are permissible under this Copyright
 * License and Disclaimer are:
 *
 * (i) works which incorporate all or portion of this document for the purpose of providing
 * commentary or explanation (such as an annotated version of the document),
 *
 * (ii) works which incorporate all or portion of this document for the purpose of incorporating
 * features that provide accessibility,
 *
 * (iii) translations of this document into languages other than English and into different formats
 * and
 *
 * (iv) works by making use of this specification in standard conformant products by implementing
 * (e.g. by copy and paste wholly or partly) the functionality therein.
 *
 * However, the content of this document itself may not be modified in any way, including by
 * removing the copyright notice or references to Ecma International, except as required to
 * translate it into languages other than English or into a different format.
 *
 * The official version of an Ecma International document is the English language version on the
 * Ecma International website. In the event of discrepancies between a translated version and the
 * official version, the official version shall govern.
 *
 * The limited permissions granted above are perpetual and will not be revoked by Ecma
 * International or its successors or assigns.
 *
 * This document and the information contained herein is provided on an "AS IS" basis and ECMA
 * INTERNATIONAL DISCLAIMS ALL WARRANTIES, EXPRESS OR IMPLIED, INCLUDING BUT NOT LIMITED TO ANY
 * WARRANTY THAT THE USE OF THE INFORMATION HEREIN WILL NOT INFRINGE ANY OWNERSHIP RIGHTS OR ANY
 * IMPLIED WARRANTIES OF MERCHANTABILITY OR FITNESS FOR A PARTICULAR PURPOSE.
 */
const SIGNATURES: ReadonlyMap<string, string> = new Map([
  ['SUM', 'argument-#'], // 18.17.7.306
  ['SUMIF', 'cell-range,selection-criteria,[sum-range]'], // 18.17.7.307
  ['SUMIFS', 'sum-range,cell-range-#,selection-criteria-#'], // 18.17.7.308
  ['SUBTOTAL', 'function-number,argument-#'], // 18.17.7.305
  ['AVERAGE', 'argument-#'], // 18.17.7.18
  ['ROUND', 'x,number-digits'], // 18.17.7.278
  ['IF', 'logical-value,[value-if-true],[value-if-false]'], // 18.17.7.147
  ['IFERROR', 'value,value-if-error'], // 18.17.7.148
  ['COUNT', 'argument-#'], // 18.17.7.52
  ['COUNTA', 'argument-#'], // 18.17.7.53
  ['COUNTIF', 'cell-range,selection-criteria'], // 18.17.7.55
  // 18.17.7.56. The "Syntax" line starts with a count-range, but each example of the subclause is
  // pairs of a range and a criterion only, such as COUNTIFS(B2:D2,"=Yes"). This row follows the
  // examples: a first range with no criterion would make each of them wrong.
  ['COUNTIFS', 'cell-range-#,selection-criteria-#'],
  ['MIN', 'argument-#'], // 18.17.7.212
  ['MAX', 'argument-#'], // 18.17.7.205
  ['AND', 'argument-#'], // 18.17.7.9
  ['OR', 'argument-#'], // 18.17.7.246
  ['NOT', 'logical-value'], // 18.17.7.233
  ['VLOOKUP', 'lookup-value,table-array,col-index-num,[range-lookup-flag]'], // 18.17.7.343
  // 18.17.7.166, the reference form. The array form has the same positions without the last one.
  ['INDEX', 'reference,[row-number],[column-number],[area-number]'],
  ['MATCH', 'lookup-value,lookup-array,[match-type]'], // 18.17.7.204
  ['DATE', 'year,month,day'], // 18.17.7.74
  ['TODAY', ''], // 18.17.7.326
  ['TEXT', 'value,format'], // 18.17.7.322
  ['LEFT', 'string,[number-chars]'], // 18.17.7.191
  ['RIGHT', 'string,[number-chars]'], // 18.17.7.275
  ['MID', 'string,start-pos,number-chars'], // 18.17.7.210
  ['LEN', 'string'], // 18.17.7.193
  ['TRIM', 'string'], // 18.17.7.329
  ['CONCATENATE', 'argument-#'], // 18.17.7.46

  // Arithmetic and rounding.
  ['SUMPRODUCT', 'argument-#'], // 18.17.7.309
  ['AVERAGEIF', 'cell-range,selection-criteria,[average-range]'], // 18.17.7.20
  ['AVERAGEIFS', 'average-range,cell-range-#,selection-criteria-#'], // 18.17.7.21
  ['ROUNDUP', 'x,number-digits'], // 18.17.7.280
  ['ROUNDDOWN', 'x,number-digits'], // 18.17.7.279
  ['ABS', 'x'], // 18.17.7.1
  ['INT', 'x'], // 18.17.7.169
  ['MOD', 'x,y'], // 18.17.7.218
  ['TRUNC', 'x,[number-digits]'], // 18.17.7.332
  ['CEILING', 'x,significance'], // 18.17.7.33
  ['FLOOR', 'x,significance'], // 18.17.7.125
  ['MROUND', 'x,multiple'], // 18.17.7.221
  ['PRODUCT', 'argument-#'], // 18.17.7.261
  ['QUOTIENT', 'dividend,divisor'], // 18.17.7.265
  ['POWER', 'x,y'], // 18.17.7.255
  ['SQRT', 'x'], // 18.17.7.296
  ['CONVERT', 'number,from-unit,to-unit'], // 18.17.7.48
  ['COUNTBLANK', 'cell-range'], // 18.17.7.54
  ['MEDIAN', 'argument-#'], // 18.17.7.209
  ['LARGE', 'array,k'], // 18.17.7.189
  ['SMALL', 'array,k'], // 18.17.7.295
  ['RANK', 'number,number-list,[order]'], // 18.17.7.269
  ['PERCENTILE', 'array,k'], // 18.17.7.248
  ['QUARTILE', 'array,result-category'], // 18.17.7.264
  ['MODE', 'argument-#'], // 18.17.7.219
  ['STDEV', 'argument-#'], // 18.17.7.299
  ['STDEVP', 'argument-#'], // 18.17.7.301
  ['VAR', 'argument-#'], // 18.17.7.338
  ['VARP', 'argument-#'], // 18.17.7.340
  ['SUMSQ', 'argument-#'], // 18.17.7.310
  ['SIGN', 'x'], // 18.17.7.289
  ['EVEN', 'x'], // 18.17.7.111
  ['ODD', 'x'], // 18.17.7.240
  ['EXP', 'x'], // 18.17.7.113
  ['LN', 'x'], // 18.17.7.196
  ['LOG', 'x,[base]'], // 18.17.7.197
  ['LOG10', 'x'], // 18.17.7.198
  ['PI', ''], // 18.17.7.252
  ['RAND', ''], // 18.17.7.267
  ['RANDBETWEEN', 'lower-bound,upper-bound'], // 18.17.7.268

  // Dates and times.
  ['YEAR', 'date-value'], // 18.17.7.351
  ['MONTH', 'date-value'], // 18.17.7.220
  ['DAY', 'date-value'], // 18.17.7.78
  ['EOMONTH', 'start-date,month-offset'], // 18.17.7.107
  ['EDATE', 'start-date,month-offset'], // 18.17.7.105
  ['NOW', ''], // 18.17.7.234
  ['DATEDIF', 'start-date,end-date,unit'], // 18.17.7.75
  ['DATEVALUE', 'date-time-string'], // 18.17.7.76
  ['NETWORKDAYS', 'start-date,end-date,[holidays]'], // 18.17.7.226
  ['WORKDAY', 'start-date,day-offset,[holidays]'], // 18.17.7.347
  ['WEEKDAY', 'serial-value,[weekday-start-flag]'], // 18.17.7.344
  ['WEEKNUM', 'serial-value,[weekday-start-flag]'], // 18.17.7.345
  ['YEARFRAC', 'start-date,end-date,[basis]'], // 18.17.7.352
  ['DAYS360', 'start-date,end-date,[method-flag]'], // 18.17.7.79
  ['TIME', 'hour,minute,second'], // 18.17.7.323
  ['TIMEVALUE', 'date-time-string'], // 18.17.7.324
  ['HOUR', 'time-value'], // 18.17.7.144
  ['MINUTE', 'time-value'], // 18.17.7.214
  ['SECOND', 'time-value'], // 18.17.7.287

  // Text.
  ['SUBSTITUTE', 'string,old-string,new-string,[occurrence]'], // 18.17.7.304
  ['REPLACE', 'string-1,start-pos,number-chars,string-2'], // 18.17.7.272
  ['FIND', 'string-1,string-2,[start-pos]'], // 18.17.7.119
  ['SEARCH', 'string-1,string-2,[start-pos]'], // 18.17.7.285
  ['UPPER', 'string'], // 18.17.7.335
  ['LOWER', 'string'], // 18.17.7.203
  ['PROPER', 'string'], // 18.17.7.262
  ['VALUE', 'string'], // 18.17.7.337
  ['FIXED', 'number,[num-decimal],[suppress-commas-flag]'], // 18.17.7.124
  ['EXACT', 'string-1,string-2'], // 18.17.7.112
  ['REPT', 'string,replication-count'], // 18.17.7.274
  ['CLEAN', 'string'], // 18.17.7.40
  ['CHAR', 'x'], // 18.17.7.35
  ['CODE', 'string'], // 18.17.7.41

  // Lookup and tests of a value.
  ['HLOOKUP', 'lookup-value,table-array,row-index-num,[range-lookup-flag]'], // 18.17.7.143
  ['CHOOSE', 'index,argument-#'], // 18.17.7.39
  ['ROW', '[reference]'], // 18.17.7.281
  ['ROWS', 'array'], // 18.17.7.282
  ['COLUMN', '[reference]'], // 18.17.7.42
  ['COLUMNS', 'array'], // 18.17.7.43
  ['OFFSET', 'reference,rows,cols,[height],[width]'], // 18.17.7.245
  ['INDIRECT', 'ref-text,[A1-ref-style-flag]'], // 18.17.7.167
  ['TRANSPOSE', 'array'], // 18.17.7.327
  ['ISBLANK', 'value'], // 18.17.7.174
  ['ISNUMBER', 'value'], // 18.17.7.181
  ['ISTEXT', 'value'], // 18.17.7.186
  ['ISERROR', 'value'], // 18.17.7.176
  ['ISNA', 'value'], // 18.17.7.179
  ['ISERR', 'value'], // 18.17.7.175
  ['NA', ''], // 18.17.7.224

  // Loans, cash flows and depreciation.
  ['PMT', 'rate,nper,pv,[fv],[type]'], // 18.17.7.253
  ['PV', 'rate,nper,pmt,[fv],[type]'], // 18.17.7.263
  ['FV', 'rate,nper,pmt,[pv],[type]'], // 18.17.7.129
  ['NPV', 'rate,argument-#'], // 18.17.7.236
  ['IRR', 'values,[guess]'], // 18.17.7.173
  ['NPER', 'rate,pmt,pv,[fv],[type]'], // 18.17.7.235
  ['RATE', 'nper,pmt,pv,[fv],[type],[guess]'], // 18.17.7.270
  ['IPMT', 'rate,per,nper,pv,[fv],[type]'], // 18.17.7.172
  ['PPMT', 'rate,per,nper,pv,[fv],[type]'], // 18.17.7.256
  ['XNPV', 'rate,values,dates'], // 18.17.7.350
  ['XIRR', 'values,dates,[guess]'], // 18.17.7.349
  ['MIRR', 'values,finance-rate,reinvest-rate'], // 18.17.7.216
  ['SLN', 'cost,salvage,life'], // 18.17.7.293
  ['SYD', 'cost,salvage,life,per'], // 18.17.7.314
  ['DB', 'cost,salvage,life,period,[month]'], // 18.17.7.80
  ['DDB', 'cost,salvage,life,period,[factor]'], // 18.17.7.83
  ['EFFECT', 'nominal-rate,npery'], // 18.17.7.106
  ['NOMINAL', 'effect-rate,npery'], // 18.17.7.228
]);

/** The parameters of a row, with a repeated group written out to the argument `active`. */
function parameters(row: string, active: number): string[] {
  const all = row === '' ? [] : row.split(',');
  const args = all.filter((name) => !name.endsWith('#'));
  const group = all.filter((name) => name.endsWith('#')).map((name) => name.slice(0, -1));
  if (group.length === 0) return args;
  const last = Math.min(active, MAX_ARGUMENTS - 1);
  for (let n = 1; n <= 2 || args.length <= last; n += 1)
    for (const name of group) args.push(n === 1 ? `${name}1` : `[${name}${n}]`);
  args.push('…');
  return args;
}

/** The call of the offered function `name` in formula notation. */
const signatureOf = (name: string): string =>
  `${name}(${parameters(SIGNATURES.get(name)!, 0).join(', ')})`;

const isLetter = (c: number): boolean => (c >= 65 && c <= 90) || (c >= 97 && c <= 122);
const isDigit = (c: number): boolean => c >= 48 && c <= 57;

/** The end of the run of name, number and reference characters at `i`, as the tokenizer splits it. */
function wordEnd(text: string, i: number): number {
  for (; i < text.length; i += 1) {
    const c = text.charCodeAt(i);
    if (!isLetter(c) && !isDigit(c) && c <= 127 && !'_.\\?$'.includes(text[i]!)) break;
  }
  return i;
}

/** The end of the quoted text at `i`, whose quote is doubled inside, or past the text if open. */
function quotedEnd(text: string, i: number): number {
  const quote = text[i];
  for (let j = i + 1; j < text.length; j += 1) {
    if (text[j] !== quote) continue;
    if (text[j + 1] !== quote) return j + 1;
    j += 1;
  }
  return text.length + 1;
}

/** The end of the brackets at `i`, where an apostrophe escapes the next character, or past the text. */
function bracketEnd(text: string, i: number): number {
  let depth = 0;
  for (let j = i; j < text.length; j += 1) {
    if (text[j] === "'") j += 1;
    else if (text[j] === '[') depth += 1;
    else if (text[j] === ']') {
      depth -= 1;
      if (depth === 0) return j + 1;
    }
  }
  return text.length + 1;
}

/** The end of the error constant at `i`, complete or not: `#N/A`, `#DIV/0!`, `#REF!`, `#NA`. */
function errorEnd(text: string, i: number): number {
  let j = i + 1;
  while (isLetter(text.charCodeAt(j)) || text[j] === '_') j += 1;
  if (text[j] === '/' && /^#(N|DIV)$/i.test(text.slice(i, Math.min(j, i + 5)))) {
    j += 1;
    if (text[j] === '0' || text[j] === 'A' || text[j] === 'a') j += 1;
  }
  return text[j] === '!' || text[j] === '?' ? j + 1 : j;
}

/** An open `(` or `{`: a call has its function name as typed. */
interface Frame {
  readonly kind: 'call' | 'group' | 'array';
  readonly name: string;
  commas: number;
}

/** What is at the caret. */
interface Place {
  /** The open brackets before the caret, outermost first. */
  readonly open: readonly Frame[];
  /** The start of the word that the caret is in or after, where a new operand can start, or -1. */
  readonly word: number;
}

/** Read a draft up to `caret`, or null when it is not a formula or its brackets do not match. */
function placeAt(text: string, caret: number): Place | null {
  if (text[0] !== '=' || text.length - 1 > MAX_FORMULA_LENGTH) return null;
  if (!Number.isInteger(caret) || caret < 1 || caret > text.length) return null;
  const open: Frame[] = [];
  // Whether a call can start here: after an operator, a `(` or an argument separator. Not after
  // an operand, nor after `:`, `!` or `]`, where the word is part of an address.
  let free = true;
  let i = 1;
  while (i < caret) {
    const c = text[i]!;
    const top = open[open.length - 1];
    let end = i + 1;
    switch (c) {
      case ' ':
      case '\t':
      case '\n':
      case '\r':
        break;
      case '"':
      case "'":
        end = quotedEnd(text, i);
        free = false;
        break;
      case '[':
        end = bracketEnd(text, i);
        free = false;
        break;
      case '#':
        end = errorEnd(text, i);
        free = false;
        break;
      case '(':
      case '{':
        open.push({ kind: c === '(' ? 'group' : 'array', name: '', commas: 0 });
        free = c === '(';
        break;
      case ')':
      case '}':
        if (!top || (top.kind === 'array') !== (c === '}')) return null;
        open.pop();
        free = false;
        break;
      case ',':
        if (top) top.commas += 1;
        free = top !== undefined;
        break;
      case '+':
      case '-':
      case '*':
      case '/':
      case '^':
      case '&':
      case '=':
      case '<':
      case '>':
        free = true;
        break;
      default: {
        const word = wordEnd(text, i);
        if (word === i) {
          // `:`, `!`, `%`, `;` and text that no formula holds.
          free = false;
          break;
        }
        if (word >= caret) return { open, word: free && top?.kind !== 'array' ? i : -1 };
        end = word;
        const qualified = text[i - 1] === '!' || text[i - 1] === ']';
        free = text[word] === '(' && !qualified;
        if (free) {
          open.push({ kind: 'call', name: text.slice(i, word), commas: 0 });
          end += 1;
        }
      }
    }
    if (open.length > MAX_FORMULA_DEPTH) return null;
    // The caret is inside a string, a quoted sheet name, brackets or an error constant.
    if (end > caret) break;
    i = end;
  }
  return { open, word: -1 };
}

/**
 * The key of a function name, which is not case-sensitive (18.17.2.4), or an empty string. Only
 * ASCII folds: a Unicode mapping would turn another name, such as one with a long s, into `SUM`.
 */
function functionKey(word: string): string {
  return /^[A-Za-z][A-Za-z0-9.]*$/.test(word) ? word.toUpperCase() : '';
}

// ECMA-376 Part 1, 18.17.2.4. The syntax of a function such as TODAY (18.17.7.326)
// has no argument-list. Supply both parentheses for it. Always keep existing arguments.
function choiceFor(text: string, from: number, to: number, name: string): FormulaSuggestion {
  const after = text.slice(to);
  const empty = SIGNATURES.get(name) === '';
  const tail = after.startsWith('(') ? after : (empty ? '()' : '(') + after;
  return {
    name,
    signature: signatureOf(name),
    text: text.slice(0, from) + name + tail,
    caret: from + name.length + (empty && tail.startsWith('()') ? 2 : 1),
  };
}

/**
 * The functions that can complete the name at the caret of the draft `text`, with an
 * exact match first and then the most common. `start` and `end` are the selection of the field.
 *
 * None for a selection that is not a caret, and where the caret is not after the first letters of a
 * function name: in or after an address, a sheet name, a string, a number, brackets or an array. The
 * text cannot show an open input composition, so a caller asks for none while one is open.
 *
 * A choice replaces the whole name around the caret, and it matches that whole name, so it drops
 * nothing that the user typed. It uses a `(` that follows the name.
 *
 * A whole name with its `(` is a call that can stay as it is. With the caret at its end, it is the
 * first suggestion, marked `complete`, before the longer names that it starts. There is no list when
 * no longer name exists, and none for a function with no known parameters, such as `T`: a list
 * without that name would only offer to replace a finished call. @internal
 */
export function formulaSuggestions(
  text: string,
  start: number,
  end: number
): readonly FormulaSuggestion[] {
  const from = start === end ? (placeAt(text, start)?.word ?? -1) : -1;
  if (from < 0) return [];
  const to = wordEnd(text, from);
  const typed = functionKey(text.slice(from, to));
  if (typed === '') return [];
  const called = text[to] === '(';
  const complete = called && PREDEFINED_FUNCTIONS.has(typed);
  if (complete) {
    if (start !== to || !SIGNATURES.has(typed)) return [];
  } else if (!called) {
    // The end of a range, a sheet or table name, or a cell. A `(` after a space is not the `(` of
    // this name (18.17.2), so a choice would leave two of them.
    if (/^(?:[:![]|\s+\()/.test(text.slice(to)) || isA1Cell(typed)) return [];
  }
  const names = [...SIGNATURES.keys()].filter((name) => name !== typed && name.startsWith(typed));
  if (SIGNATURES.has(typed)) names.unshift(typed);
  const out: FormulaSuggestion[] = [];
  for (const name of names.slice(0, MAX_SUGGESTIONS)) {
    const choice = choiceFor(text, from, to, name);
    if (choice.text.length - 1 > MAX_FORMULA_LENGTH) continue;
    out.push(complete && name === typed ? { ...choice, complete } : choice);
  }
  return complete && out.length === 1 ? [] : out;
}

/**
 * The functions that the name around the caret can stand for when no function starts with it, such
 * as `AVERAGE` for `=AVERGE` and `SUM` for `=total`. `start` and `end` are the selection.
 *
 * None in each place where `formulaSuggestions` gives none. None too while more letters can finish
 * the name of a function: `=TREN` is no error yet. The caller finds out whether the workbook holds
 * the name, which then needs no correction (18.17.2.5). A choice replaces the name and no other
 * text, and it uses a `(` that follows the name. @internal
 */
export function formulaCorrections(
  text: string,
  start: number,
  end: number
): readonly FormulaSuggestion[] {
  const from = start === end ? (placeAt(text, start)?.word ?? -1) : -1;
  if (from < 0) return [];
  const to = wordEnd(text, from);
  const typed = functionKey(text.slice(from, to));
  const after = text.slice(to);
  const called = after.startsWith('(');
  if (typed === '' || (!called && (/^(?:[:![]|\s+\()/.test(after) || isA1Cell(typed)))) return [];
  return functionCorrections(typed, !called)
    .filter((name) => SIGNATURES.has(name))
    .map((name) => ({ ...choiceFor(text, from, to, name), correction: true as const }))
    .filter((choice) => choice.text.length - 1 <= MAX_FORMULA_LENGTH);
}

/**
 * The name at `caret` of the draft `text` that starts or is the name of an offered function, and that
 * has no `(`, or null. It is not a call yet (18.17.2.4), so it reads as a name (18.17.2.5): the
 * caller finds out whether the workbook defines that name. @internal
 */
export function unfinishedCallAt(text: string, caret: number): string | null {
  const from = placeAt(text, caret)?.word ?? -1;
  if (from < 0) return null;
  const to = wordEnd(text, from);
  if (text[to] === '(' || formulaSuggestions(text, caret, caret).length === 0) return null;
  return text.slice(from, to);
}

/**
 * The innermost function call around `caret` in the draft `text`, with its parameters and the
 * argument that the caret is in. A group in parentheses or an array constant belongs to the
 * argument that holds it. Null outside a call, and in a call to a function that is not in the list
 * above: the call around that one is not the call that the user writes. @internal
 */
export function formulaHint(text: string, caret: number): FormulaHint | null {
  const open = placeAt(text, caret)?.open ?? [];
  let at = open.length - 1;
  while (at >= 0 && open[at]!.kind !== 'call') at -= 1;
  const call = open[at];
  const name = functionKey(call?.name ?? '');
  const row = SIGNATURES.get(name);
  if (!call || row === undefined) return null;
  return { name, args: parameters(row, call.commas), active: call.commas };
}

/**
 * The first required argument that a call to `name` with `places` arguments does not have, or null.
 * An empty argument is one of the `places`. Each row above has its required parameters first. Null
 * for a function that is not in the list. @internal
 */
export function neededArgument(name: string, places: number): MissingArgument | null {
  const key = functionKey(name);
  const row = SIGNATURES.get(key);
  const argument = row === undefined ? undefined : parameters(row, 0)[places];
  if (argument === undefined || argument.startsWith('[') || argument === '…') return null;
  return { function: key, argument, signature: signatureOf(key) };
}

/** The parameters above that take text, without the number of a repeated one. */
const TEXT_PARAMETERS: ReadonlySet<string> = new Set([
  'selection-criteria',
  'value-if-true',
  'value-if-false',
  'value-if-error',
  'lookup-value',
  'string',
  'old-string',
  'new-string',
  'date-time-string',
  'format',
  'unit',
  'from-unit',
  'to-unit',
]);

/**
 * Whether the argument at `place`, from 0, of a call to `name` can be text by the "Syntax" section
 * of the function. False for a function that is not in the list. @internal
 */
export function takesText(name: string, place: number): boolean {
  const key = functionKey(name);
  if (key === 'CONCATENATE' || (key === 'CHOOSE' && place > 0)) return true;
  return TEXT_PARAMETERS.has(parameterAt(key, place));
}

/** Whether the argument at `place`, from 0, of a call to `name` is a criterion. @internal */
export const takesCriterion = (name: string, place: number): boolean =>
  parameterAt(functionKey(name), place) === 'selection-criteria';

/** The parameter at `place` of a row above, without its brackets and its number, or ''. */
function parameterAt(key: string, place: number): string {
  const row = SIGNATURES.get(key);
  if (row === undefined || place >= MAX_ARGUMENTS) return '';
  return (parameters(row, place)[place] ?? '').replace(/^\[|\]$/g, '').replace(/-?\d+$/, '');
}

/**
 * Whether a call to `name` can have exactly `places` arguments, also empty ones. A repeated group
 * must be complete: `COUNTIFS` takes pairs. Null for a function that is not in the list. @internal
 */
export function takesArguments(name: string, places: number): boolean | null {
  const row = SIGNATURES.get(functionKey(name));
  if (row === undefined) return null;
  const names = row === '' ? [] : row.split(',');
  const single = names.filter((name) => !name.endsWith('#'));
  const group = names.length - single.length;
  const least = single.filter((name) => !name.startsWith('[')).length + group;
  if (places < least) return false;
  return group === 0 ? places <= single.length : (places - single.length) % group === 0;
}

/**
 * Whether `caret` is inside the parentheses of a call or a group, or in an array, of the draft
 * `text`. The parentheses can be open. False when the brackets before it do not match. @internal
 */
export function inParentheses(text: string, caret: number): boolean {
  return !!placeAt(text, caret)?.open.length;
}

/**
 * The 0-based argument at `caret`, when a call directly around it takes a list of arguments there
 * (the argument-list of 18.17.2.4), such as each argument of `SUM` or each one after the first of
 * `SUBTOTAL`. Null in a group or an array, where a comma separates no arguments, in a call where the
 * position gives an argument its meaning, and in a function that is not in the list above. @internal
 */
export function listArgumentAt(text: string, caret: number): number | null {
  const call = placeAt(text, caret)?.open.at(-1);
  if (call?.kind !== 'call') return null;
  const names = SIGNATURES.get(functionKey(call.name))?.split(',') ?? [];
  const list = names.findIndex((name) => name.endsWith('#'));
  // A group of more than one name, such as a range and its criterion, repeats by position.
  return list >= 0 && list === names.length - 1 && call.commas >= list ? call.commas : null;
}
