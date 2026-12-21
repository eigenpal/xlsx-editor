// Bounded readers of the route registries: the chrome slot registry (`CHROME_GROUPS`), the
// adapter ref members of the parity contract and the members of the automation compatibility
// manifest. A registry that the reader cannot enumerate in full records a gap, and a gap makes
// the inventory incomplete. A truncated or partly read registry then never proves the absence of
// a route (workbook-action-performance, diagnostic contract: "A clean static check cannot
// establish a work count").

import ts from 'typescript';

import type { ChromeSlotFact, FileFacts, MenuEntryFact } from './facts.ts';
import { safeToken, sha256 } from './redact.ts';
import { nodeDigest, propName, stringOf, unwrap } from './syntax.ts';
import type { SkipReason } from './types.ts';

/** The most entries that one registry list may hold. A longer list is a gap, never a slice. */
export const REGISTRY_LIMIT = 500;
/** The name of the chrome slot registry. A declaration of it is always read as a registry. */
export const CHROME_REGISTRY = 'CHROME_GROUPS';
/**
 * The name of the menu row registry. A declaration of it is always read as a registry: every
 * menu, entry and nested item must resolve to a literal shape, or the reader records a gap.
 */
export const MENU_REGISTRY = 'CHROME_MENUS';
export const PARITY_PATH = 'scripts/parity/parity.contract.json';
export const MANIFEST_PATH = 'packages/editor-api/compat/manifest.json';

/**
 * Why a registry was not read in full. `registry-limit`: a list holds more than
 * `REGISTRY_LIMIT` entries. `registry-shape`: an entry is not a literal of the supported shape,
 * for example a spread, a constant ID or a member that is not a string. `malformed-data`: a
 * registry data file does not parse, or its root is not an object.
 */
export type RegistryGapCode = 'registry-limit' | 'registry-shape' | 'malformed-data';

export interface RegistryGapFact {
  /** The registry name: a declaration name, or `ref` and `symbols` for the data files. */
  readonly registry: string;
  readonly code: RegistryGapCode;
}

/** The skip reason that each gap code reports in `Inventory.skipped`. */
const GAP_REASON: Readonly<Record<RegistryGapCode, SkipReason>> = {
  'registry-limit': 'parse-limit',
  'registry-shape': 'parse-limit',
  'malformed-data': 'unreadable',
};

/** Add a gap once per registry and code. */
export function addGap(gaps: RegistryGapFact[], registry: string, code: RegistryGapCode): void {
  if (!gaps.some((g) => g.registry === registry && g.code === code)) gaps.push({ registry, code });
}

const isRecord = (v: unknown): v is Record<string, unknown> =>
  typeof v === 'object' && v !== null && !Array.isArray(v);

export interface RefMember {
  readonly member: string;
  /** True for a member that only the React adapter has (`deferredInVue`). */
  readonly deferred: boolean;
}

/** The adapter ref members of the parity contract, or none when it has no `ref`. */
export function parityMembers(json: unknown): {
  members: RefMember[];
  gaps: RegistryGapFact[];
} {
  const gaps: RegistryGapFact[] = [];
  const members: RefMember[] = [];
  if (!isRecord(json)) return { members, gaps: [{ registry: 'ref', code: 'malformed-data' }] };
  if (!Object.hasOwn(json, 'ref')) return { members, gaps };
  const ref = json.ref;
  if (!isRecord(ref)) return { members, gaps: [{ registry: 'ref', code: 'registry-shape' }] };
  const paired: unknown[] = [];
  if (Object.hasOwn(ref, 'paired'))
    if (Array.isArray(ref.paired)) paired.push(...ref.paired);
    else addGap(gaps, 'ref', 'registry-shape');
  const deferred: string[] = [];
  if (Object.hasOwn(ref, 'deferredInVue'))
    if (isRecord(ref.deferredInVue)) deferred.push(...Object.keys(ref.deferredInVue));
    else addGap(gaps, 'ref', 'registry-shape');
  if (paired.length + deferred.length > REGISTRY_LIMIT) {
    addGap(gaps, 'ref', 'registry-limit');
    return { members, gaps };
  }
  const deferredSet = new Set(deferred);
  for (const m of [...paired, ...deferred]) {
    if (typeof m !== 'string') {
      addGap(gaps, 'ref', 'registry-shape');
      continue;
    }
    members.push({ member: safeToken(m), deferred: deferredSet.has(m) });
  }
  return { members, gaps };
}

export interface AutomationMember {
  /** `Class#member`, or the class name of a function symbol. */
  readonly name: string;
  readonly namespace: string;
}

/** The automation members of the compatibility manifest, or none when it has no `symbols`. */
export function manifestMembers(json: unknown): {
  members: AutomationMember[];
  gaps: RegistryGapFact[];
} {
  const gaps: RegistryGapFact[] = [];
  const members: AutomationMember[] = [];
  if (!isRecord(json)) return { members, gaps: [{ registry: 'symbols', code: 'malformed-data' }] };
  if (!Object.hasOwn(json, 'symbols')) return { members, gaps };
  const symbols = json.symbols;
  if (!isRecord(symbols))
    return { members, gaps: [{ registry: 'symbols', code: 'registry-shape' }] };
  const classes = Object.keys(symbols);
  if (classes.length > REGISTRY_LIMIT) {
    addGap(gaps, 'symbols', 'registry-limit');
    return { members, gaps };
  }
  for (const cls of classes) {
    const entry = symbols[cls];
    if (!isRecord(entry)) {
      addGap(gaps, 'symbols', 'registry-shape');
      continue;
    }
    const name = safeToken(cls);
    const namespace = typeof entry.namespace === 'string' ? safeToken(entry.namespace) : 'workbook';
    if (Object.hasOwn(entry, 'namespace') && typeof entry.namespace !== 'string')
      addGap(gaps, 'symbols', 'registry-shape');
    if (entry.isFunction === true) {
      members.push({ name, namespace });
      continue;
    }
    if (!Object.hasOwn(entry, 'members')) continue;
    const list = entry.members;
    if (!Array.isArray(list)) {
      addGap(gaps, 'symbols', 'registry-shape');
      continue;
    }
    if (list.length > REGISTRY_LIMIT) {
      addGap(gaps, 'symbols', 'registry-limit');
      continue;
    }
    for (const m of list) {
      if (typeof m !== 'string') {
        addGap(gaps, 'symbols', 'registry-shape');
        continue;
      }
      members.push({ name: `${name}#${safeToken(m)}`, namespace });
    }
  }
  return { members, gaps };
}

/** The gaps of the registries that one file declares. */
export function registryGaps(f: FileFacts): readonly RegistryGapFact[] {
  const gaps = [...f.registryGaps];
  if (f.path === PARITY_PATH) gaps.push(...parityMembers(f.json).gaps);
  if (f.path === MANIFEST_PATH) gaps.push(...manifestMembers(f.json).gaps);
  return gaps;
}

/** The skip entries of the registry gaps of one file, one entry per reason. */
export function registrySkips(f: FileFacts): { path: string; reason: SkipReason }[] {
  const reasons = new Set(registryGaps(f).map((g) => GAP_REASON[g.code]));
  return [...reasons].sort().map((reason) => ({ path: f.path, reason }));
}

// The source registries: the chrome slot registry and the menu row registry, read from the
// syntax of their declarations (`facts.ts` calls these readers for each top-level constant).

/** The part of the file facts that the source registry readers fill. */
export interface RegistrySource {
  readonly sf: ts.SourceFile;
  /** Same-file functions that return an object with `kind: 'item'`: menu row factories. */
  readonly factories: ReadonlySet<string>;
  /** The row nodes that the menu row registry reads, so no other reader reports them again. */
  readonly menuRows: Set<ts.Node>;
  readonly facts: {
    readonly aliases: ReadonlyMap<string, readonly string[]>;
    readonly chromeSlots: ChromeSlotFact[];
    readonly menuEntries: MenuEntryFact[];
    readonly registryGaps: RegistryGapFact[];
  };
}

/**
 * A top-level array of groups with `id` and `controls`: a chrome slot registry. The array is a
 * registry when it is `CHROME_GROUPS` or when any group literal has a `controls` property. In a
 * registry, each group and each control must be an object literal with a string literal `id`
 * and a literal `controls` array. Any other entry, such as a spread, a constant ID or a hole,
 * records a `registry-shape` gap. More than `REGISTRY_LIMIT` slots record a `registry-limit`
 * gap. The valid entries stay as slots, and a gap makes the inventory incomplete.
 */
export function chromeRegistry(
  name: string,
  init: ts.ArrayLiteralExpression,
  ctx: RegistrySource
): void {
  const isGroup = (e: ts.Expression): boolean => {
    const g = ts.isSpreadElement(e) ? undefined : unwrap(e);
    return !!g && ts.isObjectLiteralExpression(g) && hasProp(g, 'controls');
  };
  if (name !== CHROME_REGISTRY && !init.elements.some(isGroup)) return;
  const gap = (code: RegistryGapFact['code']): void => addGap(ctx.facts.registryGaps, name, code);
  let count = 0;
  for (const g of init.elements) {
    const group = ts.isSpreadElement(g) ? undefined : unwrap(g);
    const id =
      group && ts.isObjectLiteralExpression(group) ? stringOf(prop(group, 'id')) : undefined;
    const controls =
      group && ts.isObjectLiteralExpression(group) ? prop(group, 'controls') : undefined;
    const list = controls && unwrap(controls);
    const spread = (o: ts.Node | undefined): boolean =>
      !!o && ts.isObjectLiteralExpression(o) && o.properties.some(ts.isSpreadAssignment);
    if (id === undefined || !list || !ts.isArrayLiteralExpression(list) || spread(group)) {
      gap('registry-shape');
      continue;
    }
    for (const c of list.elements) {
      const control = ts.isSpreadElement(c) ? undefined : unwrap(c);
      const cid =
        control && ts.isObjectLiteralExpression(control)
          ? stringOf(prop(control, 'id'))
          : undefined;
      if (control === undefined || cid === undefined || spread(control)) {
        gap('registry-shape');
        continue;
      }
      if (++count > REGISTRY_LIMIT) return gap('registry-limit');
      ctx.facts.chromeSlots.push({
        registry: name,
        slot: safeToken(`${id}.${cid}`),
        digest: sha256(`${id}|${nodeDigest(control, ctx.sf)}`),
      });
    }
  }
}

/** A `CHROME_GROUPS` declaration whose value is no array literal records a shape gap. */
export function chromeRegistryDeclared(d: ts.VariableDeclaration, ctx: RegistrySource): void {
  const init = d.initializer && unwrap(d.initializer);
  if (!init || !ts.isArrayLiteralExpression(init))
    addGap(ctx.facts.registryGaps, CHROME_REGISTRY, 'registry-shape');
}

/** The deepest chain of constants, aliases and nested panels that the menu reader follows. */
const MENU_DEPTH = 8;

/**
 * The menu row registry, `CHROME_MENUS`: an array of menus, each an object literal with a
 * string `id` and an `entries` array. An entry is a call of a row factory (a same-file function
 * that returns `kind: 'item'`, or an alias of one), an object literal of kind `item`,
 * `separator` or `submenu`, a module constant that holds an entry, or a spread of a module
 * constant array. A slot or a chord is a string literal or a module constant that holds one. The
 * reader follows constants, aliases, spreads and nested `items` to `MENU_DEPTH`. Any other
 * shape, such as a computed slot or a spread of a call, records a `registry-shape` gap, and more
 * than `REGISTRY_LIMIT` rows record a `registry-limit` gap. The rows that resolve keep their
 * routes. A row written as literals keeps the unit, container and digest of the plain row reader.
 */
export function menuRegistry(d: ts.VariableDeclaration, ctx: RegistrySource): void {
  const { sf } = ctx;
  const gap = (code: RegistryGapFact['code']): void =>
    addGap(ctx.facts.registryGaps, MENU_REGISTRY, code);
  const init = d.initializer && unwrap(d.initializer);
  if (!init || !ts.isArrayLiteralExpression(init)) return gap('registry-shape');
  const constants = new Map<string, ts.Expression>();
  for (const st of sf.statements)
    if (ts.isVariableStatement(st) && st.declarationList.flags & ts.NodeFlags.Const)
      for (const decl of st.declarationList.declarations)
        if (ts.isIdentifier(decl.name) && decl.initializer)
          constants.set(decl.name.text, decl.initializer);
  /** A module constant's value through aliases, or undefined. */
  const constant = (name: string, depth: number): ts.Expression | undefined => {
    if (depth > MENU_DEPTH) return undefined;
    const alias = ctx.facts.aliases.get(name);
    if (alias) return alias.length === 1 ? constant(alias[0]!, depth + 1) : undefined;
    const value = constants.get(name);
    return value && unwrap(value);
  };
  /** A string literal, or a module constant that holds one; `via` notes an indirection. */
  const text = (
    expr: ts.Expression | undefined,
    via: { indirect: boolean }
  ): string | undefined => {
    let e = expr && unwrap(expr);
    for (let depth = 0; e && ts.isIdentifier(e) && depth <= MENU_DEPTH; depth += 1) {
      via.indirect = true;
      e = constant(e.text, depth);
    }
    return e ? stringOf(e) : undefined;
  };
  /** True for a row factory, called by its name or through an alias. */
  const factory = (callee: ts.Expression): boolean => {
    const e = unwrap(callee);
    if (!ts.isIdentifier(e)) return false;
    if (ctx.factories.has(e.text)) return true;
    const alias = ctx.facts.aliases.get(e.text);
    return alias !== undefined && alias.length === 1 && ctx.factories.has(alias[0]!);
  };
  let rows = 0;
  let full = false;
  /**
   * Where an indirect entry stands in the registry: the referencing node and its menu. A
   * direct entry, written in the registry itself, has none and keeps the plain row facts.
   */
  interface Via {
    readonly site: ts.Node;
    readonly container: string;
  }
  const row = (
    node: ts.Node,
    via: Via | undefined,
    slotExpr: ts.Expression | undefined,
    chordExpr: ts.Expression | undefined,
    factory = ''
  ): void => {
    const through = { indirect: via !== undefined };
    const slot = text(slotExpr, through);
    const chord = chordExpr === undefined ? undefined : text(chordExpr, through);
    if (slot === undefined || (chordExpr !== undefined && chord === undefined))
      return gap('registry-shape');
    if (++rows > REGISTRY_LIMIT) {
      full = true;
      return gap('registry-limit');
    }
    const site = via?.site ?? node;
    ctx.menuRows.add(node);
    ctx.facts.menuEntries.push({
      unit: MENU_REGISTRY,
      container: via?.container ?? containerOf(node, MENU_REGISTRY),
      slot: safeToken(slot),
      chord: chord === undefined ? null : safeToken(chord),
      digest: through.indirect
        ? sha256([nodeDigest(site, sf), nodeDigest(node, sf), slot, chord ?? '', factory].join('|'))
        : rowDigest(node, sf, factory),
    });
  };
  /** The elements of a list: an array literal, or a module constant that holds one. */
  const list = (
    expr: ts.Expression | undefined,
    depth: number
  ): ts.NodeArray<ts.Expression> | undefined => {
    let e = expr && unwrap(expr);
    if (e && ts.isIdentifier(e)) e = constant(e.text, depth);
    return e && ts.isArrayLiteralExpression(e) ? e.elements : undefined;
  };
  /** The indirection of a node of the registry: its own menu, or the one already followed. */
  const viaOf = (node: ts.Node, via: Via | undefined): Via =>
    via ?? { site: node, container: containerOf(node, MENU_REGISTRY) };
  const entry = (node: ts.Expression, via: Via | undefined, depth: number): void => {
    if (full) return;
    if (depth > MENU_DEPTH) return gap('registry-shape');
    if (ts.isSpreadElement(node)) {
      const items = list(node.expression, depth);
      if (!items) return gap('registry-shape');
      for (const el of items) entry(el, viaOf(node, via), depth + 1);
      return;
    }
    const e = unwrap(node);
    if (ts.isIdentifier(e)) {
      const value = constant(e.text, depth);
      return value ? entry(value, viaOf(node, via), depth + 1) : gap('registry-shape');
    }
    if (ts.isCallExpression(e)) {
      if (!factory(e.expression) || e.arguments.some(ts.isSpreadElement))
        return gap('registry-shape');
      const callee = unwrap(e.expression) as ts.Identifier;
      return row(
        e,
        via,
        e.arguments[0],
        e.arguments[1],
        factoryDigest(sf, ctx.facts.aliases, callee.text)
      );
    }
    if (!ts.isObjectLiteralExpression(e) || e.properties.some(ts.isSpreadAssignment))
      return gap('registry-shape');
    const kind = text(prop(e, 'kind'), { indirect: false });
    if (kind === 'separator') return;
    if (kind === 'item') return row(e, via, prop(e, 'slot'), prop(e, 'shortcut'));
    if (kind !== 'submenu') return gap('registry-shape');
    const listed = prop(e, 'items');
    const items = list(listed, depth);
    if (!items) return gap('registry-shape');
    // Rows held in a constant stand for the submenu, inside the menu that holds it.
    const held = listed !== undefined && !ts.isArrayLiteralExpression(unwrap(listed));
    for (const el of items) entry(el, held ? viaOf(e, via) : via, depth + 1);
  };
  for (const m of init.elements) {
    const node = ts.isSpreadElement(m) ? undefined : unwrap(m);
    const menu = node && ts.isIdentifier(node) ? constant(node.text, 0) : node;
    const id = menu && ts.isObjectLiteralExpression(menu) ? stringOf(prop(menu, 'id')) : undefined;
    const listed = menu && ts.isObjectLiteralExpression(menu) ? prop(menu, 'entries') : undefined;
    const items = list(listed, 0);
    // A spread can replace the entries or the id: the menu is then no literal shape.
    const spread =
      !!menu && ts.isObjectLiteralExpression(menu) && menu.properties.some(ts.isSpreadAssignment);
    if (!node || id === undefined || !items || spread) {
      gap('registry-shape');
      continue;
    }
    // A menu or a list of entries held in a constant stands for its reference in the registry,
    // and its rows take the menu's `id`.
    const held = menu !== node || !ts.isArrayLiteralExpression(unwrap(listed!));
    const via = held ? { site: node, container: safeToken(id) } : undefined;
    for (const el of items) entry(el, via, 0);
  }
}

/** True when the object literal names the property, in any form, spread aside. */
export function hasProp(obj: ts.ObjectLiteralExpression, name: string): boolean {
  return obj.properties.some((p) => !ts.isSpreadAssignment(p) && propName(p.name) === name);
}

export function prop(obj: ts.ObjectLiteralExpression, name: string): ts.Expression | undefined {
  for (const p of obj.properties)
    if (ts.isPropertyAssignment(p) && propName(p.name) === name) return p.initializer;
  return undefined;
}

/** The menu that holds a row: the nearest object with an `id` literal, else the unit. */
export function containerOf(n: ts.Node, unitName: string): string {
  for (let p = n.parent; p; p = p.parent) {
    if (ts.isObjectLiteralExpression(p)) {
      const id = stringOf(prop(p, 'id'));
      if (id !== undefined) return safeToken(id);
    }
  }
  return unitName;
}

/**
 * The digest of the declaration of a same-file row factory, through its aliases, or `''` when
 * the file declares none. A row digest holds it, so a changed factory body changes every row.
 */
export function factoryDigest(
  sf: ts.SourceFile,
  aliases: ReadonlyMap<string, readonly string[]>,
  name: string
): string {
  for (let depth = 0; depth < 8; depth += 1) {
    const alias = aliases.get(name);
    if (!alias || alias.length !== 1) break;
    name = alias[0]!;
  }
  for (const st of sf.statements) {
    if (ts.isFunctionDeclaration(st) && st.name?.text === name) return nodeDigest(st, sf);
    if (ts.isVariableStatement(st))
      for (const d of st.declarationList.declarations)
        if (ts.isIdentifier(d.name) && d.name.text === name) return nodeDigest(d, sf);
  }
  return '';
}

/** A row's digest: its node, and the body of its factory when a factory makes it. */
export function rowDigest(node: ts.Node, sf: ts.SourceFile, factory: string): string {
  return factory === '' ? nodeDigest(node, sf) : sha256(`${nodeDigest(node, sf)}|${factory}`);
}
