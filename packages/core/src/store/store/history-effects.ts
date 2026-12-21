// The effects with no inverse that `applyOps` applies at the end of a transaction (`ops.ts`),
// as the history charge models them (`history-charge.ts`, change `workbook-action-performance`,
// task 4.3). An undo or a redo is a transaction too, so its effects make copies of the parts
// that it puts back, and the moved entry then holds those copies:
// - The calculation chain drop (design D5): a restore of the workbook relationships or of the
//   content types can put back a reference to the chain part (`x:calcChain`, CT_CalcChain,
//   ECMA-376 Part 1, 18.6.2) that the edit dropped. `withoutDanglingCalcChain` drops it again.
// - The stale flag (design D3): `x:calcPr/@fullCalcOnLoad` (CT_CalcPr, 18.2.2). A restore of the
//   workbook part keeps the flag of the part that it replaces, and a value change with a formula
//   sets it. No undo clears it.
// Each read here is counted through `count`, for the work probe of the charge.

import type { PackagePart, XlsxPackage } from '../package/package.ts';
import { CONTENT_TYPES_PART, relsPartName } from '../package/package.ts';
import type { Element, XmlPart } from '../package/tree.ts';
import { boolAttr, child } from '../package/query.ts';
import {
  partHasFormula,
  rowHasFormula,
  withFullCalcOnLoadPart,
  withoutCalcChain,
  withoutDanglingCalcChain,
  type SlotCount,
} from './calc.ts';

/** The content of a part: the root of an XML part, or a binary part itself. */
export type Content = Element | Extract<PackagePart, { kind: 'binary' }>;

export function contentOf(part: PackagePart | XmlPart | null | undefined): Content | undefined {
  if (!part) return undefined;
  if (!('kind' in part)) return part.root;
  return part.kind === 'xml' ? part.xml.root : part;
}

/** The effects of `applyOps` for the parts of one package, by the name of its workbook part. */
export interface Effects {
  /** The name of the workbook part. */
  readonly main: string | undefined;
  /** Counts the list slots that the charge reads. */
  readonly count: SlotCount;
  /**
   * The part of a root that the charge reads: the part that it read the root from, or for a copy
   * that it made of a sheet part with rows put back (`withRows`), a part for that copy.
   */
  xmlPart(root: Element, name: string): XmlPart;
  /** The parts whose restore can put back a reference to a dropped chain part. */
  readonly chainRefs: readonly string[];
  /** Whether a workbook part root has the stale flag; undefined for no root. */
  stale(content: Content | undefined): boolean | undefined;
  /** The copy of a workbook part root with the flag, as `withFullCalcOnLoad` makes it. */
  flagged(root: Element): Element | undefined;
  /** Whether rows that a state put back, or the content that it put back, hold a formula. */
  formula(rows: Iterable<Element | undefined>, put: Content | undefined): boolean;
  /**
   * The parts of `parts` that the chain drop replaces, by name, with undefined for a part that
   * it removes; undefined when it changes nothing. With `formula`, the transaction changed a
   * formula, so the chain goes whole (`withoutCalcChain`); else only a chain whose part is gone.
   */
  chain(
    parts: ReadonlyMap<string, PackagePart>,
    formula: boolean
  ): Map<string, PackagePart | undefined> | undefined;
  /**
   * The most that a later stale flag can add to a moved entry for one workbook part root that it
   * holds without the flag, in the weights of `history-charge.ts`: the attribute that the copy
   * adds to `x:calcPr`, or a new `x:calcPr` with it.
   */
  room(root: Content | undefined): number;
}

/** The weights of `history-charge.ts` that `room` reads. */
interface Weights {
  readonly element: number;
  readonly attr: number;
  readonly list: number;
  readonly ref: number;
  str(s: string): number;
}

/**
 * The effects for a package whose workbook part is `main`. `xmlOf` maps each part root that the
 * charge read to its part, and gets each copy that the effects make.
 */
export function effectsOf(
  main: string | undefined,
  xmlOf: Map<Element, XmlPart>,
  count: SlotCount,
  w: Weights
): Effects {
  const calcPr = (root: Element): Element | undefined => {
    count(root.children.length);
    return child(root, 'x:calcPr');
  };
  return {
    main,
    count,
    xmlPart: (root, name) => xmlOf.get(root) ?? { partName: name, root, nextId: 0 },
    chainRefs: main === undefined ? [] : [relsPartName(main), CONTENT_TYPES_PART],
    stale(content) {
      if (!content || !('type' in content)) return undefined;
      const el = calcPr(content);
      count(el?.attrs.length ?? 0);
      return boolAttr(el, 'fullCalcOnLoad') === true;
    },
    flagged(root) {
      const xml = xmlOf.get(root);
      const next = xml && withFullCalcOnLoadPart(xml, count);
      if (next) xmlOf.set(next.root, next);
      return next?.root;
    },
    formula(rows, put) {
      for (const node of rows) if (rowHasFormula(node, count)) return true;
      const xml = put && 'type' in put ? xmlOf.get(put) : undefined;
      return xml !== undefined && partHasFormula(xml);
    },
    chain(parts, formula) {
      // The package copy, and the scans of the parts, the relationships and the content types.
      count(2 * parts.size);
      const pkg: XlsxPackage = { parts: new Map(parts) };
      const next = formula ? withoutCalcChain(pkg) : withoutDanglingCalcChain(pkg);
      if (!next) return undefined;
      const changed = new Map<string, PackagePart | undefined>();
      for (const [name, part] of parts) {
        const now = next.parts.get(name);
        if (now === part) continue;
        changed.set(name, now);
        if (now?.kind === 'xml') {
          count(now.xml.root.children.length);
          xmlOf.set(now.xml.root, now.xml);
        }
      }
      return changed.size > 0 ? changed : undefined;
    },
    room(root) {
      if (!root || !('type' in root)) return 0;
      const el = calcPr(root);
      const attr = w.attr + w.str('1') + w.ref;
      if (el) return attr;
      const id = `n${xmlOf.get(root)?.nextId ?? 0}`;
      return w.element + w.str(id) + 3 * w.list + w.ref + attr;
    },
  };
}
