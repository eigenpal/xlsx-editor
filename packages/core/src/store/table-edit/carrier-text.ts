// The texts that a reader can take from a formula carrier that holds elements (change
// `workbook-table-editing`, task 2.1).
//
// Formula text is simple content: `x:f` (`CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40) and
// `x:definedName` (`CT_DefinedName`, 18.2.5) extend `ST_Formula` (18.18.35), and the formulas of
// rules, validations and tables are `ST_Formula` elements too. So a carrier holds no element in
// SpreadsheetML. Markup Compatibility (Part 3) can still put one there:
// - an element of an ignorable namespace (7.2) is removed with its content, or, when
//   `mc:ProcessContent` (7.3) names it, replaced by its content (9.2);
// - an `mc:AlternateContent` (7.5) gives the content of one `mc:Choice` (7.6), or of its
//   `mc:Fallback` (7.7), which is selected when no `mc:Choice` is; only one with no
//   `mc:Fallback` can give nothing (9.3).
// Which one a reader takes depends on what it understands, so a check reads each text. A carrier
// with only text has one reading: its text. The readings are built from the elements that exist,
// with a depth limit and a limit on their number; past a limit the carrier has no readings, and
// the check refuses it as text that it cannot read.

import { NS } from '../package/namespaces.ts';
import type { Element } from '../package/tree.ts';

/** The most readings of one carrier, and the deepest element that the readings read. */
export const MAX_CARRIER_READINGS = 16;
const MAX_DEPTH = 8;

/** Each text of `options` after each text of `acc`, or undefined past the limit. */
function joined(acc: readonly string[], options: readonly string[]): string[] | undefined {
  const out: string[] = [];
  for (const a of acc)
    for (const o of options) {
      const text = a + o;
      if (out.includes(text)) continue;
      if (out.length === MAX_CARRIER_READINGS) return undefined;
      out.push(text);
    }
  return out;
}

/** The readings of the content of `el`, or undefined past a limit. */
function readingsOf(el: Element, depth: number): string[] | undefined {
  let acc: string[] = [''];
  for (const n of el.children) {
    let options: string[] | undefined;
    if (n.type === 'text') options = [n.value];
    else if (depth >= MAX_DEPTH) return undefined;
    else if (n.ns === NS.mc && n.local === 'AlternateContent') {
      // One branch. The `mc:Fallback` is selected when no `mc:Choice` is (9.3), so only an
      // `mc:AlternateContent` with no `mc:Fallback` can give nothing.
      options = [];
      let fallback = false;
      for (const b of n.children) {
        if (b.type !== 'element' || b.ns !== NS.mc) continue;
        if (b.local !== 'Choice' && b.local !== 'Fallback') continue;
        if (b.local === 'Fallback') fallback = true;
        const inner = readingsOf(b, depth + 1);
        if (!inner) return undefined;
        options = [...new Set([...options, ...inner])];
        if (options.length > MAX_CARRIER_READINGS) return undefined;
      }
      if (!fallback && !options.includes('')) options.push('');
    } else {
      // An element in another namespace, removed or unwrapped. An element in SpreadsheetML is
      // not valid here; it is read both ways too, so that no text of it is lost.
      const inner = readingsOf(n, depth + 1);
      if (!inner) return undefined;
      options = [...new Set(['', ...inner])];
    }
    if (options.length > MAX_CARRIER_READINGS) return undefined;
    const next = joined(acc, options);
    if (!next) return undefined;
    acc = next;
  }
  return acc;
}

/**
 * The texts that a reader can take from the formula carrier `el`: its text when it holds only
 * text, else each text that Markup Compatibility processing can give (Part 3, 9.2 and 9.3), or
 * undefined when there are more than {@link MAX_CARRIER_READINGS} or the content is too deep.
 */
export function carrierReadings(el: Element): readonly string[] | undefined {
  let text = '';
  for (const n of el.children) {
    if (n.type !== 'text') return readingsOf(el, 0);
    text += n.value;
  }
  return [text];
}
