// The relationships of a part as its relationships part writes them (ECMA-376 Part 2, 6.5), for
// the drawing previews and for the structural refusals that read what a drawing links to.
//
// `relationshipsOf` (`package.ts`) drops a relationship whose target it cannot resolve, and maps
// every target of the part on each call. Two problems follow for a reader that looks up one id:
// a dropped duplicate hides that the id is ambiguous, and a lookup costs one probe for each
// relationship of the part. This index keeps every relationship, groups them by id once for each
// relationships part tree, and resolves only the relationship that a caller asks for, from its
// own `Target`.
//
// The index follows the content model of the part (Part 2, 6.5.3.3 and 6.5.3.4, schema
// `opc-relationships.xsd`): the root is `Relationships` (`CT_Relationships`) and holds only
// `Relationship` elements. A part with another root or another child is not read: the index is
// undefined, as for a part kept as bytes. `Id` is an `xsd:ID`: an NCName after its XML white
// space collapses, so ` rId1 ` and `rId1` are one id and two relationships with them are a
// duplicate. An id that is not an NCName after the collapse, such as `1rid`, `r Id`, `r:id`, or
// one with U+00A0, is not valid. Every written relationship stays in the index, valid or not,
// so the structural scan still reads it and refuses it.
// `TargetMode` is `Internal` or `External` (`ST_TargetMode`, an `xsd:string`, so no white space
// is removed). A relationship with another mode, or without `Id`, `Type`, or `Target`, is kept
// and marked not valid: a reader refuses it, never guesses its mode.

import { resolveInternalTarget } from '@eigenpal/ooxml-core';
import type { Element, XmlPart } from '../package/tree.ts';
import { attr } from '../package/query.ts';
import { NS } from '../package/namespaces.ts';
import { isNcName } from '../package/xml-names.ts';
import { equivalentPartName, partOf, relsPartName, type XlsxPackage } from '../package/package.ts';

/** One relationship as the relationships part writes it. Missing attributes read as ''. */
export interface WrittenRelationship {
  /** `Id`, with its XML white space collapsed (`xsd:ID`). */
  readonly id: string;
  readonly type: string;
  readonly target: string;
  /** `TargetMode` is `External`. */
  readonly external: boolean;
  /**
   * `Id` is an NCName after the collapse, `Type` and `Target` are present, and `TargetMode` is
   * absent or valid.
   */
  readonly valid: boolean;
}

/** The relationships of one source part, in document order and by id. */
export interface WrittenRelationships {
  readonly list: readonly WrittenRelationship[];
  readonly byId: ReadonlyMap<string, readonly WrittenRelationship[]>;
}

const EMPTY: WrittenRelationships = Object.freeze({ list: [], byId: new Map() });
const index = new WeakMap<XmlPart, WrittenRelationships>();

/**
 * The relationships of `source` as written, or undefined when its relationships part is kept as
 * bytes, so that no relationship of it can be read. Built once for each relationships part tree.
 */
export function writtenRelationships(
  pkg: XlsxPackage,
  source: string
): WrittenRelationships | undefined {
  const rels = partOf(pkg, relsPartName(source));
  if (!rels) return EMPTY;
  if (rels.kind !== 'xml') return undefined;
  const hit = index.get(rels.xml);
  if (hit) return hit;
  const root = rels.xml.root;
  if (root.ns !== NS.rel || root.local !== 'Relationships') return undefined;
  const list: WrittenRelationship[] = [];
  const byId = new Map<string, WrittenRelationship[]>();
  for (const n of root.children) {
    if (n.type !== 'element') continue;
    if (n.ns !== NS.rel || n.local !== 'Relationship') return undefined;
    const el: Element = n;
    const rawId = attr(el, 'Id');
    const type = attr(el, 'Type');
    const target = attr(el, 'Target');
    const mode = attr(el, 'TargetMode');
    // `xsd:ID` collapses XML white space only (space, tab, CR, LF): runs become one space, and
    // a space at either end goes. Other space, such as U+00A0, stays and makes the id not valid.
    const id = rawId?.replace(/[ \t\r\n]+/g, ' ').replace(/^ | $/g, '') ?? '';
    const rel: WrittenRelationship = {
      id,
      type: type ?? '',
      target: target ?? '',
      external: mode === 'External',
      valid:
        isNcName(id) &&
        type !== undefined &&
        target !== undefined &&
        (mode === undefined || mode === 'External' || mode === 'Internal'),
    };
    list.push(rel);
    const same = byId.get(rel.id);
    if (same) same.push(rel);
    else byId.set(rel.id, [rel]);
  }
  const out = { list, byId };
  index.set(rels.xml, out);
  return out;
}

/**
 * An internal Target must be a relative reference (ECMA-376 Part 2, 6.5.3.4, Relationship,
 * CT_Relationship). A URI scheme or an authority cannot name a package part. Do not copy
 * such an address into a refusal, even if the file calls it internal or adds padding.
 */
export function addressTarget(rel: WrittenRelationship): boolean {
  return rel.external || /^(?:[a-z][a-z0-9+.-]*:|[\\/]{2})/i.test(rel.target.trimStart());
}

/**
 * The part that an internal relationship of `source` names, in the spelling of the package, or
 * undefined: the relationship is external, its target does not resolve, or no part has it.
 */
export function writtenTarget(
  pkg: XlsxPackage,
  source: string,
  rel: WrittenRelationship
): string | undefined {
  if (addressTarget(rel) || !rel.valid || rel.target.length === 0) return undefined;
  const resolved = resolveInternalTarget(source === '/' ? '/x' : source, rel.target);
  return resolved.ok ? equivalentPartName(pkg, resolved.partName) : undefined;
}

/**
 * The part name that an internal relationship of `source` names, for user text, whether or not a
 * part has it, or undefined when the relationship is external or its target does not resolve.
 */
export function writtenTargetName(
  pkg: XlsxPackage,
  source: string,
  rel: WrittenRelationship
): string | undefined {
  if (addressTarget(rel) || rel.target.length === 0) return undefined;
  const resolved = resolveInternalTarget(source === '/' ? '/x' : source, rel.target);
  if (!resolved.ok) return undefined;
  return equivalentPartName(pkg, resolved.partName) ?? resolved.partName;
}
