// The shared group index of a formula (`x:f/@si`, `CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40),
// read as the number that it is. The schema type is the W3C XML Schema `unsignedInt`, whose
// whitespace facet is `collapse`: `0`, `00`, `+0` and ` 0 ` all name group 0, and a master and a
// follower match by that number, never by their text. Every reader of a shared group (the
// unshare of a master, the formula bar, the structural edits, the table reference check) keys
// the group with `sharedIndexKey`, so they all see the same groups.
//
// A text that is not an `unsignedInt` names no group that the editor can prove, so a shared
// formula with one is refused by each edit that would need its group.

import type { Element } from '../package/tree.ts';
import { attr } from '../package/query.ts';

const MAX_UNSIGNED_INT = 4294967295;

const isSpace = (c: number): boolean => c === 0x20 || c === 0x09 || c === 0x0a || c === 0x0d;

/**
 * The canonical decimal text of an `unsignedInt` lexical form, or undefined when `raw` is not
 * one: XML whitespace around it is collapsed, a `+` sign is allowed, and a `-` sign only before
 * a zero. The loop reads the characters of the attribute that exists.
 */
export function sharedIndexKey(raw: string | undefined): string | undefined {
  if (raw === undefined) return undefined;
  let start = 0;
  let end = raw.length;
  while (start < end && isSpace(raw.charCodeAt(start))) start += 1;
  while (end > start && isSpace(raw.charCodeAt(end - 1))) end -= 1;
  let negative = false;
  if (start < end && (raw[start] === '+' || raw[start] === '-')) {
    negative = raw[start] === '-';
    start += 1;
  }
  if (start === end) return undefined;
  let value = 0;
  for (let i = start; i < end; i += 1) {
    const c = raw.charCodeAt(i);
    if (c < 0x30 || c > 0x39) return undefined;
    value = value * 10 + (c - 0x30);
    if (value > MAX_UNSIGNED_INT) return undefined;
  }
  if (negative && value !== 0) return undefined;
  return String(value);
}

/** The group key of a shared formula `x:f`: its `@si` as a number, or undefined. */
export const sharedKeyOf = (f: Element | undefined): string | undefined =>
  sharedIndexKey(attr(f, 'si'));

/**
 * Whether a formula element holds an element. `ST_Formula` (18.18.35) is text only, so an
 * element there is Markup Compatibility content (ECMA-376 Part 3, 7.3 and 7.5): its text is not
 * one formula, and an edit that rewrites the element would drop that content.
 */
export const formulaHoldsElement = (f: Element | undefined): boolean =>
  f !== undefined && f.children.some((n) => n.type === 'element');
