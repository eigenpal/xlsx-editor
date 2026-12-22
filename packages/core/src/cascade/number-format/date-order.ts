// The order in which a number format code shows a day and a month as numbers, for typed dates.
// The code is the `x:numFmt/@formatCode` of a cell format (`CT_NumFmt`, sml.xsd; ECMA-376 Part 1,
// 18.8.30). It is attacker-controlled: the parser caps its length and its sections, and each
// function here takes time linear in the code or in its parsed tokens.

import type { Section } from '../../store/number-format/parse.ts';
import { parsedFormat } from './format.ts';

/** How a format code orders the numeric parts of a date. */
export interface NumericDateOrder {
  /** `d`, `m`, and `y` in the order that the code shows them. No `y` when it shows no year. */
  readonly order: string;
  /** Whether `.` separates the parts, as in `dd.mm.yyyy`. */
  readonly dot: boolean;
  /** Whether the code shows the year with two digits (`yy`). */
  readonly shortYear: boolean;
}

/**
 * The day, month, and year order that a format code states, or undefined when it states none.
 * A section states an order when it shows the day and the month as numbers, once each. A month
 * name (`mmm`), a weekday (`ddd`), a clock, and a text section state nothing. A code whose
 * sections state different orders, or that shows a part twice, states no order.
 */
export function numericDateOrder(code: string): NumericDateOrder | undefined {
  const format = parsedFormat(code);
  if ('code' in format) return undefined;
  const bare = hasBareLetters(code);
  let found: NumericDateOrder | undefined;
  for (const section of format.sections) {
    const next = section.kind === 'date' ? sectionOrder(section, bare) : 'none';
    if (next === 'none') continue;
    if (next === 'unclear' || (found && found.order !== next.order)) return undefined;
    found ??= next;
  }
  return found;
}

/**
 * Whether a code that parses has a letter that is no part of a date or a clock and that is not
 * marked as text (in quotes, after `\`, `_` or `*`, or in brackets). Such a letter can be the
 * year of another calendar (`e`, `b`), which the parser keeps as text.
 */
export function hasBareLetters(code: string): boolean {
  const rest = withoutLiterals(code).replace(/am\/pm|a\/p/gi, '');
  return /(?![dmyhs])\p{L}/iu.test(rest);
}

/**
 * The code without its quoted text, its brackets, and each `\`, `_`, or `*` with the character
 * after it (ECMA-376 Part 1, 18.8.31), in the order that the parser reads them. One scan with no
 * step back: a quote or a bracket with no end keeps the rest of the code, and the scan stops, so
 * a long run of `[` or `"` takes linear time.
 */
function withoutLiterals(code: string): string {
  let rest = '';
  let i = 0;
  while (i < code.length) {
    const ch = code[i]!;
    if (ch === '"' || ch === '[') {
      const end = code.indexOf(ch === '"' ? '"' : ']', i + 1);
      if (end < 0) return rest + code.slice(i);
      i = end + 1;
    } else if (ch === '\\' || ch === '_' || ch === '*') i += 2;
    else {
      rest += ch;
      i += 1;
    }
  }
  return rest;
}

function sectionOrder(section: Section, bare: boolean): NumericDateOrder | 'none' | 'unclear' {
  let order = '';
  let shortYear = false;
  let dot = true;
  let gap = '';
  let repeated = false;
  for (const t of section.tokens) {
    if (t.kind === 'lit') gap += t.text;
    if (t.kind !== 'date') continue;
    const { part, length } = t;
    if (part !== 'd' && part !== 'm' && part !== 'y') continue;
    // A weekday name is no part of the order, and a month name leaves no two numbers to order.
    if (part === 'd' && length > 2) continue;
    if (part === 'm' && length > 2) return 'none';
    if (order.includes(part)) repeated = true;
    if (order !== '' && gap.trim() !== '.') dot = false;
    if (part === 'y') shortYear = length <= 2;
    order += part;
    gap = '';
  }
  if (!order.includes('d') || !order.includes('m')) return 'none';
  if (repeated) return 'unclear';
  // With no `y`, a bare letter can be the year, so its place is not known.
  if (!order.includes('y') && bare) return 'none';
  return { order, dot, shortYear };
}
