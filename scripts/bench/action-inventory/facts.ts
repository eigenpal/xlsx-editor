// The facts of one source file, by syntax only: imports, exports, top-level units with their
// calls and stored references resolved through local aliases and scopes, dynamic sites, key
// handlers, binding tables, the chrome slot registry, menu rows, slot case clauses and the
// members of the editor entry interface. Facts are plain data and depend on the file text
// alone, so a watcher can keep them by file digest and link them again (`link.ts`).

import ts from 'typescript';

import {
  eventFacts,
  registeredHandlers,
  type EventFact,
  type EventGapFact,
} from './event-facts.ts';
import {
  keyFacts,
  keyParam,
  typedKeyParam,
  type KeyRuleFact,
  type TableRowFact,
} from './key-facts.ts';
import { safeToken, sha256 } from './redact.ts';
import {
  chromeRegistry,
  chromeRegistryDeclared,
  CHROME_REGISTRY,
  containerOf,
  factoryDigest,
  menuRegistry,
  MENU_REGISTRY,
  prop,
  rowDigest,
  type RegistryGapFact,
} from './registry.ts';
import {
  accessPath,
  boundNames,
  isFunctionLike,
  isTypeOnly,
  nodeDigest,
  parse,
  propName,
  stringOf,
  tokens,
  unwrap,
} from './syntax.ts';
import type { DynamicForm } from './types.ts';

export interface ImportFact {
  readonly local: string;
  readonly specifier: string;
  /** The imported name, `*` for a namespace import, or `default`. */
  readonly imported: string;
}

export interface ExportFact {
  readonly exported: string;
  /** The local name, for a declaration or `export { a as b }`. */
  readonly local?: string;
  /** The module of a re-export. */
  readonly specifier?: string;
  /** The re-exported name, or `*` for `export * as ns`. */
  readonly imported?: string;
}

export type RefFact =
  | {
      readonly form: 'call' | 'reference';
      readonly path: readonly string[];
      readonly aliased: boolean;
      readonly bracket: boolean;
    }
  | { readonly form: 'member-call'; readonly member: string }
  | { readonly form: 'dynamic'; readonly dynamic: DynamicForm };

/** One top-level unit: a function, a constant, a class method, or the module body. */
export interface UnitFact {
  readonly name: string;
  /** The top-level declaration name that imports reach. */
  readonly top: string;
  /** A function whose body is one call: a thin wrapper, followed across files. */
  readonly thin: boolean;
  /** A function-like unit: a helper when it is not exported or is thin. */
  readonly fn: boolean;
  readonly digest: string;
  readonly refs: readonly RefFact[];
  /** Direct enumerations inside key handlers and subscription callbacks of the unit. */
  readonly enumerations: number;
}

export interface KeyHandlerFact {
  readonly unit: string;
  /** The unit, and the local name of a nested handler, such as `SheetTabs/onKeyDown`. */
  readonly context: string;
  readonly rules: readonly KeyRuleFact[];
}

export interface ChromeSlotFact {
  readonly registry: string;
  readonly slot: string;
  readonly digest: string;
}

export interface MenuEntryFact {
  readonly unit: string;
  readonly container: string;
  readonly slot: string;
  readonly chord: string | null;
  readonly digest: string;
}

export interface CaseFact {
  readonly unit: string;
  readonly literal: string;
  readonly digest: string;
  /** Same-file function units that the clause calls. */
  readonly helpers: readonly string[];
  /** The shared control flow of the dispatcher around the clause (`SharedFlow`), if any. */
  readonly shared?: SharedFlow;
}

export interface PrefixFact {
  readonly unit: string;
  readonly prefix: string;
  readonly digest: string;
  readonly helpers: readonly string[];
  readonly shared?: SharedFlow;
}

/**
 * The control flow that every clause of a dispatcher shares: the enclosing function with the
 * case blocks of its switch statements cut out. An early return before the switch, a changed
 * discriminant or a call after it reaches every slot of the dispatcher. A change inside one case
 * block changes only that clause.
 */
export interface SharedFlow {
  readonly digest: string;
  /** Same-file function units that the shared flow calls. */
  readonly helpers: readonly string[];
}

export interface MemberFact {
  readonly iface: string;
  readonly member: string;
  readonly digest: string;
}

export interface FileFacts {
  readonly path: string;
  readonly digest: string;
  /** `core`, `react`, `vue` or another package directory, from the path. */
  readonly pkg: string;
  readonly imports: readonly ImportFact[];
  readonly exports: readonly ExportFact[];
  /** Top-level constants that hold another module-scope value, such as `const read = sheetIndex`. */
  readonly aliases: ReadonlyMap<string, readonly string[]>;
  readonly units: readonly UnitFact[];
  readonly keyHandlers: readonly KeyHandlerFact[];
  readonly tables: ReadonlyMap<
    string,
    { readonly rows: readonly TableRowFact[]; readonly digest: string }
  >;
  readonly objects: ReadonlyMap<
    string,
    { readonly entries: readonly { key: string; value: string | null }[]; readonly digest: string }
  >;
  readonly chromeSlots: readonly ChromeSlotFact[];
  readonly menuEntries: readonly MenuEntryFact[];
  readonly cases: readonly CaseFact[];
  readonly prefixes: readonly PrefixFact[];
  readonly members: readonly MemberFact[];
  /** Pointer, clipboard, composition and lifecycle binding sites (`event-facts.ts`). */
  readonly events: readonly EventFact[];
  /** Listeners whose event type is no literal. */
  readonly eventGaps: readonly EventGapFact[];
  /** Chrome slot registries that the facts do not hold in full (`registry.ts`). */
  readonly registryGaps: readonly RegistryGapFact[];
  /** The parsed value of a JSON data file. `undefined` when the text does not parse. */
  readonly json?: unknown;
}

/** Interfaces whose members are public editor entry points. */
export const ENTRY_INTERFACES: ReadonlySet<string> = new Set(['XlsxEditorInstance']);
/** Method names that subscribe a listener: subscription readers match them by name. */
export const SUBSCRIBE_MEMBERS: ReadonlySet<string> = new Set([
  'subscribe',
  'on',
  'addEventListener',
]);
/**
 * The subscription members that count when a method is only read, as a value or out of a
 * pattern. `on` counts only when it is called or bound: read alone, `n.on` is mostly a flag.
 */
const HELD_MEMBERS: ReadonlySet<string> = new Set(['subscribe', 'addEventListener']);
/** Function methods that call or bind a method: `e.subscribe.bind(e)` takes a subscription. */
const BINDERS: ReadonlySet<string> = new Set(['bind', 'call', 'apply']);
const ENUMERATING = new Set([
  'forEach',
  'map',
  'filter',
  'reduce',
  'flatMap',
  'some',
  'every',
  'find',
]);

type Binding =
  { readonly kind: 'local' } | { readonly kind: 'alias'; readonly path: readonly string[] };

const exported = (node: ts.Node): boolean =>
  ts.canHaveModifiers(node) &&
  (ts.getModifiers(node) ?? []).some((m) => m.kind === ts.SyntaxKind.ExportKeyword);
const isDefault = (node: ts.Node): boolean =>
  ts.canHaveModifiers(node) &&
  (ts.getModifiers(node) ?? []).some((m) => m.kind === ts.SyntaxKind.DefaultKeyword);

/** The facts of one file. A JSON data file keeps its parsed value only. */
export function fileFacts(path: string, text: string): FileFacts {
  const pkg = /^packages\/([a-z0-9-]+)\//.exec(path)?.[1] ?? 'repo';
  const base = {
    path,
    digest: sha256(text),
    pkg,
    imports: [] as ImportFact[],
    exports: [] as ExportFact[],
    aliases: new Map<string, readonly string[]>(),
    units: [] as UnitFact[],
    keyHandlers: [] as KeyHandlerFact[],
    tables: new Map<string, { rows: readonly TableRowFact[]; digest: string }>(),
    objects: new Map<
      string,
      { entries: { key: string; value: string | null }[]; digest: string }
    >(),
    chromeSlots: [] as ChromeSlotFact[],
    menuEntries: [] as MenuEntryFact[],
    cases: [] as CaseFact[],
    prefixes: [] as PrefixFact[],
    members: [] as MemberFact[],
    events: [] as EventFact[],
    eventGaps: [] as EventGapFact[],
    registryGaps: [] as RegistryGapFact[],
  };
  if (path.endsWith('.json')) {
    // A registry data file that does not parse keeps `json: undefined`; `registryGaps` in
    // `registry.ts` then reports it as `malformed-data`, so the inventory is incomplete.
    try {
      return { ...base, json: JSON.parse(text) as unknown };
    } catch {
      return { ...base, json: undefined };
    }
  }
  const sf = parse(path, text);
  const moduleNames = new Set<string>();
  const functionUnits = new Set<string>();
  // Pass 1: imports, exports and top-level names.
  for (const st of sf.statements) {
    if (ts.isImportDeclaration(st)) {
      const specifier = stringOf(st.moduleSpecifier);
      const clause = st.importClause;
      if (!specifier || !clause || clause.isTypeOnly) continue;
      if (clause.name)
        base.imports.push({ local: clause.name.text, specifier, imported: 'default' });
      const nb = clause.namedBindings;
      if (nb && ts.isNamespaceImport(nb))
        base.imports.push({ local: nb.name.text, specifier, imported: '*' });
      if (nb && ts.isNamedImports(nb))
        for (const el of nb.elements)
          if (!el.isTypeOnly)
            base.imports.push({
              local: el.name.text,
              specifier,
              imported: (el.propertyName ?? el.name).text,
            });
      for (const imp of base.imports) moduleNames.add(imp.local);
    } else if (ts.isExportDeclaration(st)) {
      if (st.isTypeOnly) continue;
      const specifier = stringOf(st.moduleSpecifier);
      const clause = st.exportClause;
      if (!clause) {
        if (specifier) base.exports.push({ exported: '*', specifier, imported: '*' });
      } else if (ts.isNamespaceExport(clause)) {
        if (specifier) base.exports.push({ exported: clause.name.text, specifier, imported: '*' });
      } else
        for (const el of clause.elements) {
          if (el.isTypeOnly) continue;
          const from = (el.propertyName ?? el.name).text;
          base.exports.push(
            specifier
              ? { exported: el.name.text, specifier, imported: from }
              : { exported: el.name.text, local: from }
          );
        }
    } else if (ts.isFunctionDeclaration(st) && st.name) {
      moduleNames.add(st.name.text);
      functionUnits.add(st.name.text);
      if (exported(st))
        base.exports.push({
          exported: isDefault(st) ? 'default' : st.name.text,
          local: st.name.text,
        });
    } else if (ts.isClassDeclaration(st) && st.name) {
      moduleNames.add(st.name.text);
      if (exported(st))
        base.exports.push({
          exported: isDefault(st) ? 'default' : st.name.text,
          local: st.name.text,
        });
    } else if (ts.isVariableStatement(st)) {
      for (const d of st.declarationList.declarations)
        for (const name of boundNames(d.name)) {
          moduleNames.add(name);
          if (exported(st)) base.exports.push({ exported: name, local: name });
          const init = d.initializer && unwrap(d.initializer);
          if (init && (ts.isArrowFunction(init) || ts.isFunctionExpression(init)))
            functionUnits.add(name);
        }
    } else if (ts.isEnumDeclaration(st)) {
      moduleNames.add(st.name.text);
      if (exported(st)) base.exports.push({ exported: st.name.text, local: st.name.text });
    }
  }
  const factories = new Set<string>();
  for (const st of sf.statements) {
    const names = ts.isFunctionDeclaration(st)
      ? [st.name?.text ?? '']
      : ts.isVariableStatement(st)
        ? st.declarationList.declarations.flatMap((d) =>
            ts.isIdentifier(d.name) ? [d.name.text] : []
          )
        : [];
    if (names.some((n) => functionUnits.has(n)) && /kind:\s*'item'/.test(st.getText(sf)))
      for (const n of names) factories.add(n);
  }
  // Module-scope aliases, before the units read them: `const read = sheetIndex` and
  // `const { sheetIndex: read } = C`. A unit declared above an alias resolves it as well.
  for (const st of sf.statements)
    if (ts.isVariableStatement(st))
      for (const d of st.declarationList.declarations) moduleAliases(d, moduleNames, base.aliases);
  const ctx: Ctx = {
    sf,
    path,
    moduleNames,
    functionUnits,
    factories,
    menuRows: new Set(),
    facts: base,
  };
  // The menu row registry first: it claims the rows that it reads, also those of the constants
  // that it follows, so the plain row reader of a unit never reports a row twice.
  for (const st of sf.statements)
    if (ts.isVariableStatement(st))
      for (const d of st.declarationList.declarations)
        if (ts.isIdentifier(d.name) && d.name.text === MENU_REGISTRY) menuRegistry(d, ctx);
  // Pass 2: units.
  for (const st of sf.statements) unitsOf(st, ctx);
  return base;
}

interface Ctx {
  readonly sf: ts.SourceFile;
  readonly path: string;
  readonly moduleNames: ReadonlySet<string>;
  readonly functionUnits: ReadonlySet<string>;
  /** Same-file functions that return an object with `kind: 'item'`: menu row factories. */
  readonly factories: ReadonlySet<string>;
  /** The row nodes that the menu row registry read (`RegistrySource.menuRows`). */
  readonly menuRows: Set<ts.Node>;
  readonly facts: {
    aliases: Map<string, readonly string[]>;
    units: UnitFact[];
    keyHandlers: KeyHandlerFact[];
    tables: Map<string, { rows: readonly TableRowFact[]; digest: string }>;
    objects: Map<string, { entries: { key: string; value: string | null }[]; digest: string }>;
    chromeSlots: ChromeSlotFact[];
    menuEntries: MenuEntryFact[];
    cases: CaseFact[];
    prefixes: PrefixFact[];
    members: MemberFact[];
    imports: ImportFact[];
    pkg: string;
    events: EventFact[];
    eventGaps: EventGapFact[];
    registryGaps: RegistryGapFact[];
  };
  /** The class of the member units being read, for close and dispose methods. */
  cls?: { readonly name: string; readonly decl: ts.ClassDeclaration };
}

function unitsOf(st: ts.Statement, ctx: Ctx): void {
  const { sf } = ctx;
  if (ts.isImportDeclaration(st) || ts.isExportDeclaration(st) || ts.isTypeAliasDeclaration(st))
    return;
  if (ts.isInterfaceDeclaration(st)) {
    if (ENTRY_INTERFACES.has(st.name.text))
      for (const m of st.members) {
        const name = propName(m.name);
        if (name)
          ctx.facts.members.push({
            iface: st.name.text,
            member: safeToken(name),
            digest: nodeDigest(m, sf),
          });
      }
    return;
  }
  if (ts.isFunctionDeclaration(st) && st.name)
    return void unit(st.name.text, st.name.text, st, st, ctx);
  if (ts.isClassDeclaration(st) && st.name) {
    ctx.cls = { name: st.name.text, decl: st };
    for (const m of st.members) {
      const name = propName(m.name) ?? (ts.isConstructorDeclaration(m) ? 'constructor' : undefined);
      if (name)
        unit(
          `${st.name.text}.${safeToken(name)}`,
          st.name.text,
          m,
          isFunctionLike(m) ? m : null,
          ctx
        );
    }
    ctx.cls = undefined;
    return;
  }
  if (ts.isVariableStatement(st)) {
    for (const d of st.declarationList.declarations) {
      if (!ts.isIdentifier(d.name)) {
        // A destructuring of a module-scope value is aliases only (`moduleAliases`).
        const names = boundNames(d.name);
        if (names.length === 0 || !names.every((n) => ctx.facts.aliases.has(n)))
          unit('<module>', '<module>', d, null, ctx);
        continue;
      }
      const name = d.name.text;
      if (name === CHROME_REGISTRY) chromeRegistryDeclared(d, ctx);
      if (ctx.facts.aliases.has(name)) continue;
      const init = d.initializer && unwrap(d.initializer);
      const fn = init && (ts.isArrowFunction(init) || ts.isFunctionExpression(init)) ? init : null;
      if (init && ts.isObjectLiteralExpression(init)) objectTable(name, init, ctx);
      if (init && ts.isArrayLiteralExpression(init)) chromeRegistry(name, init, ctx);
      unit(name, name, d, fn, ctx);
    }
    return;
  }
  if (ts.isExportAssignment(st)) return void unit('default', 'default', st, null, ctx);
  unit('<module>', '<module>', st, null, ctx);
}

/**
 * The module-scope aliases of one top-level declaration: a name that holds another module-scope
 * value, as `const read = C.sheetIndex`, or a plain element of an object pattern over one, as
 * `const { sheetIndex: read } = C`. An element with a default value is an alias too: the default
 * applies only when the member is absent. A rest element, a nested pattern or a computed key is
 * no alias: its declaration stays a `<module>` unit.
 */
function moduleAliases(
  d: ts.VariableDeclaration,
  moduleNames: ReadonlySet<string>,
  aliases: Map<string, readonly string[]>
): void {
  const init = d.initializer && unwrap(d.initializer);
  const access = init ? accessPath(init) : undefined;
  if (!access || !moduleNames.has(access.path[0]!)) return;
  if (ts.isIdentifier(d.name)) {
    if (d.name.text !== access.path[0]) aliases.set(d.name.text, access.path);
    return;
  }
  if (!ts.isObjectBindingPattern(d.name)) return;
  for (const el of d.name.elements) {
    if (el.dotDotDotToken || !ts.isIdentifier(el.name)) continue;
    const key = el.propertyName ? propName(el.propertyName) : el.name.text;
    if (key !== undefined) aliases.set(el.name.text, [...access.path, key]);
  }
}

/** The subscription member that an access names: `e.subscribe` or `e['subscribe']`. */
function subscribeMember(expr: ts.Expression): string | undefined {
  const e = unwrap(expr);
  const member = ts.isPropertyAccessExpression(e)
    ? e.name.text
    : ts.isElementAccessExpression(e)
      ? stringOf(e.argumentExpression)
      : undefined;
  return member !== undefined && SUBSCRIBE_MEMBERS.has(member) ? member : undefined;
}

/** A top-level object of literal values: a lookup table that a key handler can read. */
function objectTable(name: string, init: ts.ObjectLiteralExpression, ctx: Ctx): void {
  const entries: { key: string; value: string | null }[] = [];
  for (const p of init.properties) {
    if (!ts.isPropertyAssignment(p)) return;
    const key = propName(p.name);
    if (key === undefined) return;
    const v = stringOf(unwrap(p.initializer));
    entries.push({ key: safeToken(key), value: v === undefined ? null : safeToken(v) });
  }
  if (entries.length > 0)
    ctx.facts.objects.set(name, { entries, digest: nodeDigest(init, ctx.sf) });
}

/** The facts of one unit: refs, key handlers, menu rows and slot case clauses. */
function unit(
  name: string,
  top: string,
  node: ts.Node,
  fn: ts.FunctionLikeDeclaration | null,
  ctx: Ctx
): void {
  const { sf } = ctx;
  const refs: RefFact[] = [];
  const scopes: Map<string, Binding>[] = [];
  const counters = new Map<string, number>();
  let enumerations = 0;
  let frequentDepth = 0;
  // A key handler that the unit registers through `addEventListener` is a listener of the unit:
  // its routes take the unit as context, and a call of a callback parameter of the unit names
  // the unit, as `listenSaveKey.save()`.
  const listeners = registeredHandlers(fn && fn.body ? fn : node);
  const outerParams = new Set(fn ? fn.parameters.flatMap((p) => boundNames(p.name)) : []);

  const lookup = (root: string): Binding | undefined => {
    for (let i = scopes.length - 1; i >= 0; i -= 1) {
      const b = scopes[i]!.get(root);
      if (b) return b;
    }
    return undefined;
  };
  /** A module-scope path for an access expression, through local aliases. */
  const resolve = (
    expr: ts.Expression
  ): { path: string[]; aliased: boolean; bracket: boolean } | undefined => {
    const access = accessPath(expr);
    if (!access) return undefined;
    const [root, ...rest] = access.path;
    const b = lookup(root!);
    if (b?.kind === 'local') return undefined;
    if (b?.kind === 'alias')
      return { path: [...b.path, ...rest], aliased: true, bracket: access.bracket };
    return ctx.moduleNames.has(root!)
      ? { path: access.path, aliased: false, bracket: access.bracket }
      : undefined;
  };
  const resolvePath = (expr: ts.Expression): readonly string[] | undefined => resolve(expr)?.path;
  /**
   * The subscription member that a resolved path ends in through an alias, as `subscribe` in
   * `const { subscribe } = store` or `const listen = store.on`. Module aliases expand here so
   * that a unit above the alias sees it; the depth bound keeps a cycle finite.
   */
  const aliasedMember = (path: readonly string[]): string | undefined => {
    let p = path;
    for (let i = 0; i < 6; i += 1) {
      const alias = ctx.facts.aliases.get(p[0]!);
      if (!alias) break;
      p = [...alias, ...p.slice(1)];
    }
    const last = p[p.length - 1]!;
    return p.length > 1 && SUBSCRIBE_MEMBERS.has(last) ? last : undefined;
  };

  const declare = (scope: Map<string, Binding>, nodes: readonly ts.Node[]): void => {
    for (const n of nodes) {
      if (ts.isVariableStatement(n))
        for (const d of n.declarationList.declarations)
          for (const nm of boundNames(d.name)) scope.set(nm, { kind: 'local' });
      else if ((ts.isFunctionDeclaration(n) || ts.isClassDeclaration(n)) && n.name)
        scope.set(n.name.text, { kind: 'local' });
    }
  };
  const valueUse = (expr: ts.Expression | undefined): void => {
    if (!expr) return;
    const e = unwrap(expr);
    if (ts.isConditionalExpression(e)) return (valueUse(e.whenTrue), valueUse(e.whenFalse));
    if (ts.isBinaryExpression(e) && /^(\?\?|\|\||&&)$/.test(e.operatorToken.getText(sf)))
      return (valueUse(e.left), valueUse(e.right));
    // A subscription method passed or stored as a value, as `useStore(e.subscribe)`, subscribes
    // where the receiver of the value calls it: the site that hands it over is the consumer.
    const r = resolve(e);
    const held = subscribeMember(e) ?? (r && aliasedMember(r.path));
    if (held && HELD_MEMBERS.has(held)) refs.push({ form: 'member-call', member: held });
    if (r) refs.push({ form: 'reference', ...r });
  };

  const visit = (n: ts.Node): void => {
    if (isTypeOnly(n)) return;
    if (isFunctionLike(n)) {
      const scope = new Map<string, Binding>();
      for (const p of n.parameters)
        for (const nm of boundNames(p.name)) scope.set(nm, { kind: 'local' });
      if (n.body && ts.isBlock(n.body)) declare(scope, n.body.statements);
      scopes.push(scope);
      const param = keyParam(n);
      const frequent = param !== undefined || subscriptionCallback(n);
      const typed = param === undefined ? typedKeyParam(n) : undefined;
      if (param) handler(n, param);
      else if (typed) handler(n, typed, true);
      if (frequent) frequentDepth += 1;
      ts.forEachChild(n, visit);
      if (frequent) frequentDepth -= 1;
      scopes.pop();
      return;
    }
    if (ts.isBlock(n) || ts.isCaseBlock(n) || ts.isSourceFile(n)) {
      const scope = new Map<string, Binding>();
      declare(
        scope,
        ts.isCaseBlock(n) ? n.clauses.flatMap((c) => [...c.statements]) : [...n.statements]
      );
      scopes.push(scope);
      ts.forEachChild(n, visit);
      scopes.pop();
      return;
    }
    if (ts.isVariableDeclaration(n) && n.initializer) {
      visit(n.initializer);
      const init = unwrap(n.initializer);
      const scope = scopes[scopes.length - 1];
      const r = resolve(init);
      if (scope && ts.isIdentifier(n.name) && r)
        scope.set(n.name.text, { kind: 'alias', path: r.path });
      else if (scope && ts.isObjectBindingPattern(n.name) && r)
        for (const el of n.name.elements) {
          const key = el.propertyName
            ? propName(el.propertyName)
            : ts.isIdentifier(el.name)
              ? el.name.text
              : undefined;
          if (key && ts.isIdentifier(el.name) && !el.dotDotDotToken)
            scope.set(el.name.text, { kind: 'alias', path: [...r.path, key] });
        }
      else if (!r) valueUse(n.initializer);
      // `const { subscribe } = e` over a receiver with no module path takes the method out: the
      // declaration is the consumer, as for `e.subscribe` stored in a constant. A module path
      // keeps an alias instead, and the call or value use of the alias is the consumer.
      if (!r && ts.isObjectBindingPattern(n.name))
        for (const el of n.name.elements) {
          const key = el.propertyName
            ? propName(el.propertyName)
            : ts.isIdentifier(el.name)
              ? el.name.text
              : undefined;
          if (key !== undefined && HELD_MEMBERS.has(key))
            refs.push({ form: 'member-call', member: key });
        }
      return;
    }
    if (ts.isCallExpression(n)) call(n);
    if (ts.isForOfStatement(n) && frequentDepth > 0) enumerations += 1;
    if (ts.isSpreadElement(n) && frequentDepth > 0) enumerations += 1;
    if (ts.isPropertyAssignment(n)) valueUse(n.initializer);
    if (ts.isShorthandPropertyAssignment(n)) valueUse(n.name);
    if (ts.isArrayLiteralExpression(n)) n.elements.forEach((el) => valueUse(el));
    if (ts.isReturnStatement(n)) valueUse(n.expression);
    if (ts.isJsxExpression(n) && n.parent && ts.isJsxAttribute(n.parent)) valueUse(n.expression);
    if (ts.isBinaryExpression(n) && n.operatorToken.kind === ts.SyntaxKind.EqualsToken)
      valueUse(n.right);
    if (ts.isSwitchStatement(n)) switchFacts(n);
    if (ts.isCallExpression(n) || ts.isObjectLiteralExpression(n)) menuRow(n);
    ts.forEachChild(n, visit);
  };

  const call = (n: ts.CallExpression): void => {
    n.arguments.forEach((a) => valueUse(a));
    const callee = unwrap(n.expression);
    if (callee.kind === ts.SyntaxKind.ImportKeyword) {
      if (stringOf(n.arguments[0]) === undefined)
        refs.push({ form: 'dynamic', dynamic: 'dynamic-import' });
      return;
    }
    if (ts.isPropertyAccessExpression(callee)) {
      const member = callee.name.text;
      // `e.subscribe(f)`, and `e.subscribe.bind(e)`, `.call(e, f)` or `.apply(e, [f])`.
      const bound = BINDERS.has(member) ? subscribeMember(callee.expression) : undefined;
      if (SUBSCRIBE_MEMBERS.has(member)) refs.push({ form: 'member-call', member });
      else if (bound) refs.push({ form: 'member-call', member: bound });
      if (frequentDepth > 0 && ENUMERATING.has(member)) enumerations += 1;
      if ((member === 'call' || member === 'apply') && resolve(callee.expression)) {
        refs.push({ form: 'call', ...resolve(callee.expression)! });
        return;
      }
      const path = accessPath(callee)?.path.join('.');
      if (path === 'Reflect.apply') {
        const target = n.arguments[0] && resolve(n.arguments[0]);
        refs.push(
          target ? { form: 'call', ...target } : { form: 'dynamic', dynamic: 'reflective-call' }
        );
        return;
      }
      if (frequentDepth > 0 && /^(Object\.(keys|values|entries)|Array\.from)$/.test(path ?? ''))
        enumerations += 1;
    }
    if (ts.isElementAccessExpression(callee)) {
      const key = stringOf(callee.argumentExpression);
      // A computed member of a module-scope value can name any reader. Of a local receiver it can
      // name only a member-name reader, a subscription, which takes a listener: a call with an
      // argument, as `e[member](fn)`, is a dynamic site. An index, as `list[0](x)`, names no method.
      if (key === undefined) {
        const local = n.arguments.length > 0 && !ts.isNumericLiteral(callee.argumentExpression);
        if (resolve(callee.expression) || local)
          refs.push({ form: 'dynamic', dynamic: 'computed-member-call' });
        return;
      }
      if (SUBSCRIBE_MEMBERS.has(key)) refs.push({ form: 'member-call', member: key });
    }
    const r = resolve(callee);
    if (r) refs.push({ form: 'call', ...r });
    // A call of an alias of a subscription method: `const { subscribe } = store; subscribe(f)`.
    const held = r && !subscribeMember(callee) ? aliasedMember(r.path) : undefined;
    if (held) refs.push({ form: 'member-call', member: held });
  };

  // A handler found by its key event type alone (`typedKeyParam`) counts its contexts apart, as
  // `<name>@typed`, so it never renumbers the handlers that read a key.
  const handler = (n: ts.FunctionLikeDeclaration, param: string, typed = false): void => {
    const listener = n !== fn && listeners.has(n);
    const own = new Set(n.parameters.flatMap((p) => boundNames(p.name)));
    const qualify = listener
      ? { unit: safeToken(name), params: new Set([...outerParams].filter((p) => !own.has(p))) }
      : undefined;
    const { rules, rows } = keyFacts(n, param, sf, resolvePath, qualify);
    if (n === fn && rows.length > 0 && !typed)
      ctx.facts.tables.set(top, { rows, digest: nodeDigest(n, sf) });
    if (rules.length === 0) return;
    const local = n === fn || listener ? '' : `/${localName(n)}`;
    const base = `${name}${local}${typed ? '@typed' : ''}`;
    const k = (counters.get(base) ?? 0) + 1;
    counters.set(base, k);
    ctx.facts.keyHandlers.push({ unit: name, context: k === 1 ? base : `${base}#${k}`, rules });
  };

  const helpersOf = (n: ts.Node, skip?: ReadonlySet<ts.Node>): string[] => {
    const out = new Set<string>();
    const v = (m: ts.Node): void => {
      if (skip?.has(m)) return;
      if (
        ts.isCallExpression(m) &&
        ts.isIdentifier(m.expression) &&
        ctx.functionUnits.has(m.expression.text)
      )
        if (!lookup(m.expression.text)) out.add(m.expression.text);
      ts.forEachChild(m, v);
    };
    v(n);
    return [...out].sort();
  };

  const flows = new Map<ts.Node, SharedFlow>();
  /** The shared flow of the function that holds a switch, or undefined at module scope. */
  const sharedFlow = (n: ts.SwitchStatement): SharedFlow | undefined => {
    let owner: ts.Node | undefined = n.parent;
    while (owner && !isFunctionLike(owner)) owner = owner.parent;
    if (!owner) return undefined;
    const known = flows.get(owner);
    if (known) return known;
    const blocks = new Set<ts.Node>();
    const find = (m: ts.Node): void => {
      if (ts.isCaseBlock(m)) return void blocks.add(m);
      ts.forEachChild(m, find);
    };
    find(owner);
    const start = owner.getStart(sf);
    const text = owner.getText(sf);
    let shared = '';
    let at = 0;
    for (const b of [...blocks].sort((x, y) => x.getStart(sf) - y.getStart(sf))) {
      shared += `${text.slice(at, b.getStart(sf) - start)} {} `;
      at = b.end - start;
    }
    shared += text.slice(at);
    const flow = { digest: sha256(tokens(shared)), helpers: helpersOf(owner, blocks) };
    flows.set(owner, flow);
    return flow;
  };

  const switchFacts = (n: ts.SwitchStatement): void => {
    const clauses = n.caseBlock.clauses;
    const shared = sharedFlow(n);
    for (let i = 0; i < clauses.length; i += 1) {
      const c = clauses[i]!;
      // An empty clause falls through: it shares the body of the next clause with statements.
      let j = i;
      while (j < clauses.length - 1 && clauses[j]!.statements.length === 0) j += 1;
      const body = clauses[j]!;
      const digest = sha256(body.statements.map((s) => nodeDigest(s, sf)).join('|'));
      if (ts.isCaseClause(c)) {
        const lit = stringOf(unwrap(c.expression));
        if (lit !== undefined && lit.includes('.'))
          ctx.facts.cases.push({
            unit: name,
            literal: safeToken(lit),
            digest,
            helpers: helpersOf(body),
            ...(shared ? { shared } : {}),
          });
      } else {
        const find = (m: ts.Node): void => {
          if (
            ts.isCallExpression(m) &&
            ts.isPropertyAccessExpression(m.expression) &&
            m.expression.name.text === 'startsWith'
          ) {
            const prefix = stringOf(m.arguments[0]);
            if (prefix !== undefined)
              ctx.facts.prefixes.push({
                unit: name,
                prefix: safeToken(prefix),
                digest,
                helpers: helpersOf(c),
                ...(shared ? { shared } : {}),
              });
          }
          ts.forEachChild(m, find);
        };
        find(c);
      }
    }
  };

  const menuRow = (n: ts.CallExpression | ts.ObjectLiteralExpression): void => {
    // The registry reader (`menuRegistry`) reads the rows of `CHROME_MENUS` in full.
    if (top === MENU_REGISTRY || ctx.menuRows.has(n)) return;
    let slot: string | undefined;
    let chord: string | undefined;
    if (ts.isCallExpression(n)) {
      if (!ts.isIdentifier(n.expression) || !ctx.factories.has(n.expression.text)) return;
      slot = stringOf(n.arguments[0]);
      chord = stringOf(n.arguments[1]);
    } else {
      if (stringOf(prop(n, 'kind')) !== 'item') return;
      slot = stringOf(prop(n, 'slot'));
      chord = stringOf(prop(n, 'shortcut'));
    }
    if (slot === undefined) return;
    ctx.facts.menuEntries.push({
      unit: name,
      container: containerOf(n, name),
      slot: safeToken(slot),
      chord: chord === undefined ? null : safeToken(chord),
      digest: rowDigest(
        n,
        sf,
        ts.isCallExpression(n)
          ? factoryDigest(sf, ctx.facts.aliases, (n.expression as ts.Identifier).text)
          : ''
      ),
    });
  };

  scopes.push(new Map());
  if (fn && fn.body) visit(fn);
  else visit(node);
  scopes.pop();
  const ev = eventFacts(name, fn && fn.body ? fn : node, {
    sf,
    pkg: ctx.facts.pkg,
    moduleNames: ctx.moduleNames,
    imports: ctx.facts.imports,
    ...(ctx.cls ? { cls: ctx.cls } : {}),
  });
  ctx.facts.events.push(...ev.events);
  ctx.facts.eventGaps.push(...ev.gaps);
  const thin = fn !== null && isThin(fn);
  ctx.facts.units.push({
    name,
    top,
    thin,
    fn: fn !== null,
    digest: nodeDigest(node, sf),
    refs,
    enumerations,
  });
}

/** True for a function whose body is one call: `(x) => read(x)` or `{ return read(x); }`. */
function isThin(fn: ts.FunctionLikeDeclaration): boolean {
  const body = fn.body;
  if (!body) return false;
  if (!ts.isBlock(body)) return ts.isCallExpression(unwrap(body));
  if (body.statements.length !== 1) return false;
  const st = body.statements[0]!;
  return (
    ts.isReturnStatement(st) &&
    st.expression !== undefined &&
    ts.isCallExpression(unwrap(st.expression))
  );
}

/** True for an inline function passed to `subscribe`, `on` or `addEventListener`, or `['on']`. */
function subscriptionCallback(n: ts.Node): boolean {
  const parent = n.parent;
  return (
    parent !== undefined &&
    ts.isCallExpression(parent) &&
    parent.arguments.includes(n as ts.Expression) &&
    subscribeMember(parent.expression) !== undefined
  );
}

/**
 * The local name of a nested function: its variable, property, method or JSX attribute, through
 * up to three wrapping calls such as `useCallback(...)`, or the event of a listener.
 */
function localName(n: ts.Node): string {
  if (ts.isMethodDeclaration(n) || ts.isFunctionDeclaration(n))
    return safeToken(propName(n.name) ?? 'fn');
  let at: ts.Node = n;
  for (let i = 0; i < 4 && at.parent; i += 1) {
    const p: ts.Node = at.parent;
    if (ts.isVariableDeclaration(p) && ts.isIdentifier(p.name)) return safeToken(p.name.text);
    if (ts.isPropertyAssignment(p)) return safeToken(propName(p.name) ?? 'fn');
    if (ts.isJsxExpression(p) && p.parent && ts.isJsxAttribute(p.parent))
      return safeToken(p.parent.name.getText());
    if (ts.isCallExpression(p) && ts.isPropertyAccessExpression(p.expression) && i === 0) {
      const evt = stringOf(p.arguments[0]);
      if (SUBSCRIBE_MEMBERS.has(p.expression.name.text))
        return safeToken(`${p.expression.name.text}${evt ? `:${evt}` : ''}`);
    }
    if (!ts.isCallExpression(p) && !ts.isParenthesizedExpression(p) && !ts.isAsExpression(p)) break;
    at = p;
  }
  return 'fn';
}

export type { KeyRuleFact, TableRowFact };
