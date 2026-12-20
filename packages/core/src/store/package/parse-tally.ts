// The parse tally of one XML part: the elements that the tree builder made and the typed cells
// among them. Only a counted package read (`readXlsxCounted`) asks for one. The tree builder
// counts at the element it already visits, so a tally adds no scan and no parse.
//
// Not on the `store` entry: the tally travels with the call-local limits object of one part read,
// so the public parse functions keep their signatures. A read that registers no tally pays one
// `WeakMap` lookup for each part and one null check for each element.
import type { XmlLimits } from '@eigenpal/ooxml-core';

/** The counts of one part. Each is at most the element budget of the part read. */
export interface ParseTally {
  /** Elements that the tree builder made. */
  elements: number;
  /**
   * Typed cells: `x:c` (`CT_Cell`, ECMA-376 Part 1, 18.3.1.4) in `x:row` (`CT_Row`, 18.3.1.73) in
   * `x:sheetData` (`CT_SheetData`, 18.3.1.80) of a worksheet. A cell inside a markup-compatibility
   * wrapper (Part 3, 7.5) is `generic`, not typed, and is not counted.
   */
  cells: number;
}

/** The tree builder's id counter, with the tally of the part when one was asked for. */
export interface ParseCounter {
  next: number;
  readonly tally?: ParseTally;
}

const tallies = new WeakMap<object, ParseTally>();

/** A copy of `limits` that carries `tally` to the tree builder of one part read. */
export function talliedLimits(limits: XmlLimits, tally: ParseTally): XmlLimits {
  const own: XmlLimits = { ...limits };
  tallies.set(own, tally);
  return own;
}

/** The tally that `limits` carries, or undefined for any other limits object. */
export function tallyOf(limits: XmlLimits | undefined): ParseTally | undefined {
  return limits === undefined ? undefined : tallies.get(limits);
}
