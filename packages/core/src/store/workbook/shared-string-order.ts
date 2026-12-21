// ECMA-376 Part 1, 18.4.9: x:sst (CT_Sst) contains x:si items (CT_Rst, 18.4.8)
// followed by at most one x:extLst (CT_ExtensionList, 18.2.10). A string cell x:c
// (CT_Cell, 18.3.1.4) stores its index in x:v (ST_Xstring, 18.3.1.96).
import { NS } from '../package/namespaces.ts';
import { attr } from '../package/query.ts';
import type { Element } from '../package/tree.ts';
import { countWork } from '../work-probe.ts';

declare const __XLSX_SHIPPING__: true | undefined;

export interface SharedStringOrder {
  readonly count: number;
  readonly insertAt: number;
}

type Names = ReadonlyMap<string, ReadonlySet<string>>;

/** Resolve a list in the scope that declares it. Prefix aliases can name the same namespace. */
function processNames(element: Element, inherited: ReadonlyMap<string, string>): Names | undefined {
  const value = attr(element, 'mc:ProcessContent');
  if (!value) return undefined;
  const prefixes = new Map(element.nsDecls.map((d) => [d.prefix, d.uri]));
  const names = new Map<string, Set<string>>();
  for (const token of value.split(/[ \t\n\r]+/)) {
    const colon = token.indexOf(':');
    if (colon < 1) continue;
    const prefix = token.slice(0, colon);
    const uri = prefixes.get(prefix) ?? inherited.get(prefix);
    if (!uri) continue;
    let locals = names.get(uri);
    if (!locals) names.set(uri, (locals = new Set()));
    locals.add(token.slice(colon + 1));
  }
  return names;
}

function processes(names: Names | undefined, item: Element): boolean {
  const locals = names?.get(item.ns);
  return !!locals && (locals.has('*') || locals.has(item.local));
}

/**
 * Visit each indexed item once. An ignorable element can have the local name of
 * either child. A choice or a wrapper that can contribute children prevents us
 * from proving the order (ECMA-376 Part 3, 7.2, 7.3, 7.5, 9.2 and 9.3).
 */
export function sharedStringOrder(
  root: Element,
  visit?: (item: Element, index: number) => void
): SharedStringOrder | undefined {
  const end = root.children.length;
  const prefixes = new Map(root.nsDecls.map((d) => [d.prefix, d.uri]));
  const process = processNames(root, prefixes);
  let insertAt = end;
  let count = 0;
  for (let i = 0; i < end; i += 1) {
    // The index supplies a visitor. A save only checks the order.
    if (typeof __XLSX_SHIPPING__ === 'undefined' && visit) countWork('sharedStringIndexItems');
    const item = root.children[i]!;
    if (item.type !== 'element') continue;
    if (item.kind === 'stringItem') {
      if (insertAt !== end) return undefined;
      visit?.(item, count);
      count += 1;
    } else if (item.ns === NS.x && item.local === 'extLst') {
      if (insertAt !== end) return undefined;
      insertAt = i;
    } else if (
      item.ns === NS.x ||
      (item.ns === NS.mc && item.local === 'AlternateContent') ||
      (item.children.length > 0 &&
        (processes(process, item) || processes(processNames(item, prefixes), item)))
    ) {
      return undefined;
    }
  }
  return { count, insertAt };
}
