// Key bindings from the source of a key handler, by syntax only. A key handler is a function
// whose parameter is read as `<param>.key`. Each call that the handler makes under a guard
// becomes one rule: the guard in disjunctive normal form over key, modifier, table, helper
// result and other tokens, and the action call with its literal arguments. A helper function
// that returns literals by key (such as `historyShortcutOf`) becomes a binding table, and a
// handler that branches on its result gets the table's keys when `link.ts` expands the rules.
// A guard that names no key leaves the rule unresolved: `link.ts` reports it as a dynamic site
// for a runtime probe, never as a covered or absent route.

import ts from 'typescript';

import {
  accessField,
  CODE_FIELDS,
  DESTRUCTURED_KEY_EVENT,
  destructuredKeyParam,
  keyParam,
  MODIFIER_PROPS,
  patternFields,
  shadows,
  typedKeyParam,
  type Modifier,
} from './key-param.ts';
import { argumentToken, safeToken, sha256 } from './redact.ts';
import {
  accessPath,
  boundNames,
  isFunctionLike,
  stringOf,
  terminates,
  tokens,
  unwrap,
} from './syntax.ts';

export type Atom =
  | { readonly t: 'key'; readonly v: string }
  | { readonly t: 'mod'; readonly v: Modifier }
  | { readonly t: 'table'; readonly path: readonly string[] }
  | { readonly t: 'result'; readonly path: readonly string[]; readonly v: string | null }
  /** `d`: the digest of the source of a guard whose token drops text, such as `x === 'F4'`. */
  | { readonly t: 'when'; readonly v: string; readonly d?: string };

export interface Literal {
  readonly a: Atom;
  readonly neg: boolean;
}

type Bool =
  | { readonly k: 'atom'; readonly a: Atom }
  | { readonly k: 'not'; readonly e: Bool }
  | { readonly k: 'and' | 'or'; readonly es: readonly Bool[] }
  | { readonly k: 'const'; readonly v: boolean };

export type ArgFact =
  | { readonly lit: string }
  | { readonly table: readonly string[] }
  | { readonly result: readonly string[] }
  | { readonly other: true };

export interface ActionFact {
  /** The callee as safe tokens, for example `host.toggleFormat`. */
  readonly callee: string;
  readonly args: readonly ArgFact[];
}

/** A guard of an earlier statement that returns: a key it names, or null for any key. */
export interface EarlierGuard {
  readonly keys: readonly string[] | null;
  readonly digest: string;
  /** Module-scope paths of the functions that the guard calls, as in `KeyRuleFact.helpers`. */
  readonly helpers?: readonly (readonly string[])[];
}

export interface KeyRuleFact {
  /** The guard of the path to the call, in disjunctive normal form. */
  readonly terms: readonly (readonly Literal[])[];
  readonly action: ActionFact;
  /** Digest of the guard and the call tokens. */
  readonly digest: string;
  /** The guards of the earlier statements that return before this one. */
  readonly earlier: readonly EarlierGuard[];
  /**
   * Only for a rule whose own guard names no key: the guard with the key and modifier parts of
   * the earlier returns added, for a handler in guard clause form such as
   * `if (!mod) return; if (key !== 's') return; save();`. The other parts of the earlier returns
   * are preconditions shared by every key, so they give no `when` token.
   */
  readonly guarded?: readonly (readonly Literal[])[];
  /**
   * Module-scope paths of the functions that the guard calls, such as `['typesText']` for
   * `if (typesText(e)) ...`. Sorted, and absent when there are none. The guard holds only the
   * call tokens, so `link.ts` adds the bodies of these functions to the route fingerprint.
   */
  readonly helpers?: readonly (readonly string[])[];
  /**
   * True when the statement calls something that the rules cannot name, such as a call inside
   * an array or an object. `link.ts` reports the rule as an unresolved key binding, never as a
   * route or as an absence.
   */
  readonly unresolved?: true;
}

/**
 * Thrown when a guard needs more than `MAX_TERMS` terms. The inventory then skips the file
 * (`parse-limit`) and is incomplete: a dropped term would hide a shortcut.
 */
export class KeyTermLimitError extends Error {
  constructor() {
    super(`key guard: more than ${MAX_TERMS} terms`);
    this.name = 'KeyTermLimitError';
  }
}

/** A key handler registered by the unit that holds it: calls of the unit's parameters name it. */
export interface Qualifier {
  readonly unit: string;
  readonly params: ReadonlySet<string>;
}

export type RowValue =
  { readonly lit: string } | { readonly none: true } | { readonly forward: readonly string[] };

export interface TableRowFact {
  readonly terms: readonly (readonly Literal[])[];
  readonly value: RowValue;
}

/** Resolve a static access path to a module-scope path, or undefined for a local value. */
export type ResolvePath = (node: ts.Expression) => readonly string[] | undefined;

export const MAX_TERMS = 32;
export { DESTRUCTURED_KEY_EVENT, keyParam, typedKeyParam, type Modifier } from './key-param.ts';
const QUIET_MEMBERS = new Set(['preventDefault', 'stopPropagation', 'stopImmediatePropagation']);
const BOOKKEEPING_MEMBERS = new Set(['add', 'delete']);

/** What the handler's local constants mean for its guards. */
interface Env {
  readonly param: string;
  /** The event parameter and its aliases, `const ev = e`. */
  readonly events: Set<string>;
  readonly keyVars: Set<string>;
  readonly modVars: Map<string, Bool>;
  readonly carriers: Map<string, Bool>;
  /** `const v = cond ? value : null`: true only under `cond`. */
  readonly guarded: Map<string, Bool>;
  readonly results: Map<string, readonly string[]>;
  readonly quiet: Set<string>;
  /** Locals destructured from the event, each with its field: `const { key: k } = e`. */
  readonly fields: Map<string, string>;
  /** The `when` token of a guard call, such as `typesText()`, to the callee's module path. */
  readonly calls: Map<string, readonly string[]>;
  readonly resolve: ResolvePath;
  readonly qualify?: Qualifier;
}

/** The event field that an expression reads: `e.f`, `e['f']`, or a local destructured from `e`. */
function eventField(node: ts.Expression, env: Env): string | undefined {
  const e = unwrap(node);
  if (ts.isIdentifier(e)) return env.fields.get(e.text);
  const access = accessField(e);
  return access && env.events.has(access.root) ? access.field : undefined;
}

function isKeyExpr(node: ts.Expression, env: Env): boolean {
  const e = unwrap(node);
  if (ts.isIdentifier(e) && env.keyVars.has(e.text)) return true;
  if (eventField(e, env) === 'key') return true;
  if (ts.isCallExpression(e) && ts.isPropertyAccessExpression(e.expression))
    return (
      /^to(Lower|Upper)Case$/.test(e.expression.name.text) &&
      isKeyExpr(e.expression.expression, env)
    );
  return false;
}

function modifierOf(node: ts.Expression, env: Env): Modifier | undefined {
  const field = eventField(node, env);
  return field !== undefined && Object.hasOwn(MODIFIER_PROPS, field)
    ? MODIFIER_PROPS[field]
    : undefined;
}

/** A single-character key as its upper case; other key names as safe tokens. */
export function keyName(v: string): string {
  return [...v].length === 1 ? safeToken(v.toUpperCase()) : safeToken(v);
}

const atom = (a: Atom): Bool => ({ k: 'atom', a });
const when = (v: string, source?: ts.Node): Bool =>
  atom({
    t: 'when',
    v: safeToken(v),
    ...(source ? { d: sha256(tokens(source.getText())).slice(0, 16) } : {}),
  });

function toBool(node: ts.Expression, env: Env): Bool {
  const e = unwrap(node);
  if (e.kind === ts.SyntaxKind.TrueKeyword) return { k: 'const', v: true };
  if (e.kind === ts.SyntaxKind.FalseKeyword) return { k: 'const', v: false };
  if (ts.isPrefixUnaryExpression(e) && e.operator === ts.SyntaxKind.ExclamationToken)
    return { k: 'not', e: toBool(e.operand, env) };
  if (ts.isBinaryExpression(e)) {
    const op = e.operatorToken.kind;
    if (op === ts.SyntaxKind.BarBarToken) {
      const pair = [modifierOf(e.left, env), modifierOf(e.right, env)].sort().join('+');
      if (pair === 'Ctrl+Meta') return atom({ t: 'mod', v: 'Mod' });
      return { k: 'or', es: [toBool(e.left, env), toBool(e.right, env)] };
    }
    if (op === ts.SyntaxKind.AmpersandAmpersandToken)
      return { k: 'and', es: [toBool(e.left, env), toBool(e.right, env)] };
    const eq =
      op === ts.SyntaxKind.EqualsEqualsEqualsToken || op === ts.SyntaxKind.EqualsEqualsToken;
    const ne =
      op === ts.SyntaxKind.ExclamationEqualsEqualsToken ||
      op === ts.SyntaxKind.ExclamationEqualsToken;
    if (eq || ne) {
      const cmp = compare(e.left, e.right, env) ?? compare(e.right, e.left, env);
      const out = cmp ?? when(`${paramProp(e.left, env) ?? 'compare'}`, e);
      return ne ? { k: 'not', e: out } : out;
    }
    if (op === ts.SyntaxKind.InKeyword) return tableAtom(e.right, e.left, env);
    return when('expr', e);
  }
  const mod = modifierOf(e, env);
  if (mod) return atom({ t: 'mod', v: mod });
  if (ts.isIdentifier(e)) {
    if (env.fields.has(e.text)) return when(env.fields.get(e.text)!);
    if (env.modVars.has(e.text)) return env.modVars.get(e.text)!;
    if (env.results.has(e.text))
      return atom({ t: 'result', path: env.results.get(e.text)!, v: null });
    if (env.carriers.has(e.text)) return env.carriers.get(e.text)!;
    if (env.guarded.has(e.text)) return env.guarded.get(e.text)!;
    return when(e.text);
  }
  const field = eventField(e, env);
  if (field !== undefined) return when(field);
  if (ts.isCallExpression(e)) {
    const callee = accessPath(e.expression)?.path.join('.');
    if (callee === 'Object.hasOwn' && e.arguments.length === 2)
      return tableAtom(e.arguments[0]!, e.arguments[1]!, env);
    const token = safeToken(`${callee ?? 'call'}()`);
    const path = env.resolve(e.expression);
    if (path) env.calls.set(token, path);
    return when(token, e);
  }
  return when('expr', e);
}

/** `keyCode` for `<param>.keyCode`, `<param>['keyCode']` or a destructured `keyCode`. */
function paramProp(node: ts.Expression, env: Env): string | undefined {
  return eventField(node, env);
}

function compare(side: ts.Expression, other: ts.Expression, env: Env): Bool | undefined {
  const lit = stringOf(unwrap(other));
  if (lit === undefined) return undefined;
  if (isKeyExpr(side, env)) return atom({ t: 'key', v: keyName(lit) });
  const s = unwrap(side);
  if (ts.isIdentifier(s) && env.results.has(s.text))
    return atom({ t: 'result', path: env.results.get(s.text)!, v: safeToken(lit) });
  return undefined;
}

/** `Object.hasOwn(TABLE, carrier)` or `carrier in TABLE`: the table's keys, under the carrier's guard. */
function tableAtom(table: ts.Expression, carrier: ts.Expression, env: Env): Bool {
  const path = env.resolve(table);
  if (!path) return when('table', table.parent);
  const c = unwrap(carrier);
  const guard = ts.isIdentifier(c) ? env.carriers.get(c.text) : undefined;
  if (!guard && !isKeyExpr(carrier, env)) return when('table', table.parent);
  const t = atom({ t: 'table', path });
  return guard ? { k: 'and', es: [guard, t] } : t;
}

function negate(e: Bool): Bool {
  switch (e.k) {
    case 'const':
      return { k: 'const', v: !e.v };
    case 'not':
      return e.e;
    case 'atom':
      return { k: 'not', e };
    default:
      return { k: e.k === 'and' ? 'or' : 'and', es: e.es.map(negate) };
  }
}

/**
 * Disjunctive normal form, with contradictory terms removed. More than `MAX_TERMS` terms throw
 * `KeyTermLimitError`: a term past the bound is never dropped silently.
 */
function dnf(e: Bool): Literal[][] {
  switch (e.k) {
    case 'const':
      return e.v ? [[]] : [];
    case 'atom':
      return [[{ a: e.a, neg: false }]];
    case 'not':
      if (e.e.k === 'atom') return [[{ a: e.e.a, neg: true }]];
      return dnf(negate(e.e));
    case 'or': {
      const out: Literal[][] = [];
      for (const part of e.es) {
        out.push(...dnf(part));
        if (out.length > MAX_TERMS) throw new KeyTermLimitError();
      }
      return out;
    }
    case 'and': {
      let acc: Literal[][] = [[]];
      for (const part of e.es) {
        const right = dnf(part);
        const next: Literal[][] = [];
        // Equal terms count once: `A or A` is `A`. The first one keeps its place.
        const seen = new Set<string>();
        for (const left of acc)
          for (const r of right) {
            const term = simplify([...left, ...r]);
            if (!term) continue;
            const tag = termTag(term);
            if (seen.has(tag)) continue;
            seen.add(tag);
            next.push(term);
            if (next.length > MAX_TERMS) throw new KeyTermLimitError();
          }
        acc = next;
      }
      return acc;
    }
  }
}

const atomKey = (a: Atom): string => JSON.stringify(a);

/** A term's literals in a fixed order, so equal terms get equal tags. */
const termTag = (term: readonly Literal[]): string =>
  term
    .map((l) => `${l.neg ? '!' : ''}${atomKey(l.a)}`)
    .sort()
    .join('&');

/** One term without duplicates, or null when it contradicts itself. */
export function simplify(term: readonly Literal[]): Literal[] | null {
  const seen = new Map<string, Literal>();
  for (const l of term) {
    const k = atomKey(l.a);
    const prior = seen.get(k);
    if (prior && prior.neg !== l.neg) return null;
    seen.set(k, l);
  }
  const out = [...seen.values()];
  const keys = new Set(
    out.filter((l) => l.a.t === 'key' && !l.neg).map((l) => (l.a as { v: string }).v)
  );
  if (keys.size > 1) return null;
  // A positive key makes every other negative key true: drop them.
  return keys.size === 1 ? out.filter((l) => !(l.a.t === 'key' && l.neg)) : out;
}

function buildEnv(
  fn: ts.FunctionLikeDeclaration,
  param: string,
  resolve: ResolvePath,
  qualify: Qualifier | undefined
): Env {
  const env: Env = {
    param,
    events: new Set([param]),
    keyVars: new Set(),
    modVars: new Map(),
    carriers: new Map(),
    guarded: new Map(),
    results: new Map(),
    quiet: new Set(),
    fields: new Map(),
    calls: new Map(),
    resolve,
    ...(qualify ? { qualify } : {}),
  };
  const pattern = param === DESTRUCTURED_KEY_EVENT ? destructuredKeyParam(fn) : undefined;
  if (pattern) for (const [local, field] of patternFields(pattern)) env.fields.set(local, field);
  const visit = (node: ts.Node): void => {
    if (node !== fn.body && ts.isFunctionLike(node)) return;
    if (
      ts.isVariableDeclaration(node) &&
      ts.isObjectBindingPattern(node.name) &&
      node.initializer &&
      ts.isIdentifier(unwrap(node.initializer)) &&
      env.events.has((unwrap(node.initializer) as ts.Identifier).text)
    )
      for (const [local, field] of patternFields(node.name)) env.fields.set(local, field);
    // `k = e.key` after `let k;` holds the key, as a declaration does.
    if (
      ts.isBinaryExpression(node) &&
      node.operatorToken.kind === ts.SyntaxKind.EqualsToken &&
      ts.isIdentifier(node.left) &&
      isKeyExpr(node.right, env)
    )
      env.keyVars.add(node.left.text);
    if (ts.isVariableDeclaration(node) && ts.isIdentifier(node.name) && node.initializer) {
      const name = node.name.text;
      const init = unwrap(node.initializer);
      if (ts.isIdentifier(init) && env.events.has(init.text)) env.events.add(name);
      else if (isKeyExpr(init, env)) env.keyVars.add(name);
      else if (ts.isConditionalExpression(init) && isKeyExpr(init.whenTrue, env))
        env.carriers.set(name, toBool(init.condition, env));
      else if (ts.isConditionalExpression(init) && falsy(init.whenFalse))
        env.guarded.set(name, { k: 'and', es: [toBool(init.condition, env), when(name)] });
      else if (
        ts.isCallExpression(init) &&
        init.arguments.some((a) => ts.isIdentifier(a) && a.text === param)
      ) {
        const path = resolve(init.expression);
        if (path) env.results.set(name, path);
      } else if ((ts.isArrowFunction(init) || ts.isFunctionExpression(init)) && quietBody(init))
        env.quiet.add(name);
      else {
        const b = toBool(init, env);
        if (onlyModifiers(b)) env.modVars.set(name, b);
      }
    }
    ts.forEachChild(node, visit);
  };
  if (fn.body) visit(fn.body);
  return env;
}

function falsy(node: ts.Expression): boolean {
  const e = unwrap(node);
  return (
    e.kind === ts.SyntaxKind.NullKeyword ||
    e.kind === ts.SyntaxKind.FalseKeyword ||
    stringOf(e) === '' ||
    (ts.isIdentifier(e) && e.text === 'undefined')
  );
}

function onlyModifiers(b: Bool): boolean {
  if (b.k === 'atom') return b.a.t === 'mod';
  if (b.k === 'not') return onlyModifiers(b.e);
  if (b.k === 'and' || b.k === 'or') return b.es.every(onlyModifiers);
  return false;
}

function quietBody(fn: ts.ArrowFunction | ts.FunctionExpression): boolean {
  const calls: ts.CallExpression[] = [];
  const visit = (n: ts.Node): void => {
    if (ts.isCallExpression(n)) calls.push(n);
    ts.forEachChild(n, visit);
  };
  visit(fn.body);
  return (
    calls.length > 0 &&
    calls.every(
      (c) =>
        ts.isPropertyAccessExpression(c.expression) && QUIET_MEMBERS.has(c.expression.name.text)
    )
  );
}

function isQuietCall(call: ts.CallExpression, env: Env): boolean {
  const callee = unwrap(call.expression);
  if (ts.isIdentifier(callee)) return env.quiet.has(callee.text);
  if (!ts.isPropertyAccessExpression(callee)) return false;
  if (QUIET_MEMBERS.has(callee.name.text)) return true;
  // Bookkeeping of the event itself, such as `HANDLED.add(event)`: no action.
  const only = call.arguments.length === 1 ? unwrap(call.arguments[0]!) : undefined;
  return (
    BOOKKEEPING_MEMBERS.has(callee.name.text) &&
    only !== undefined &&
    ts.isIdentifier(only) &&
    only.text === env.param
  );
}

function actionOf(call: ts.CallExpression, env: Env): ActionFact {
  const path = accessPath(call.expression)?.path ?? ['call'];
  const args = call.arguments.map((a): ArgFact => {
    const e = unwrap(a);
    const lit = stringOf(e);
    if (lit !== undefined) return { lit: argumentToken(lit) };
    if (ts.isNumericLiteral(e)) return { lit: e.text };
    if (ts.isPrefixUnaryExpression(e) && ts.isNumericLiteral(e.operand))
      return { lit: `${e.operator === ts.SyntaxKind.MinusToken ? '-' : ''}${e.operand.text}` };
    if (ts.isIdentifier(e) && env.results.has(e.text)) return { result: env.results.get(e.text)! };
    if (ts.isElementAccessExpression(e)) {
      const table = env.resolve(e.expression);
      if (table) return { table };
    }
    return { other: true };
  });
  const qualified =
    env.qualify && env.qualify.params.has(path[0]!) ? [env.qualify.unit, ...path] : path;
  return { callee: qualified.map(safeToken).join('.'), args };
}

/** The top-level calls of an expression statement or a return value, each with its own guard. */
function effects(
  node: ts.Expression,
  guard: Bool,
  env: Env,
  out: { call: ts.CallExpression; guard: Bool }[]
): void {
  const e = ts.isParenthesizedExpression(node) ? node.expression : node;
  if (ts.isCallExpression(e)) out.push({ call: e, guard });
  else if (ts.isBinaryExpression(e) && e.operatorToken.kind === ts.SyntaxKind.CommaToken) {
    effects(e.left, guard, env, out);
    effects(e.right, guard, env, out);
  } else if (ts.isVoidExpression(e) || ts.isAwaitExpression(e))
    effects(e.expression, guard, env, out);
  else if (ts.isConditionalExpression(e)) {
    const cond = toBool(e.condition, env);
    effects(e.whenTrue, { k: 'and', es: [guard, cond] }, env, out);
    effects(e.whenFalse, { k: 'and', es: [guard, negate(cond)] }, env, out);
  } else if (
    ts.isBinaryExpression(e) &&
    e.operatorToken.kind === ts.SyntaxKind.AmpersandAmpersandToken
  )
    effects(e.right, { k: 'and', es: [guard, toBool(e.left, env)] }, env, out);
}

/**
 * The parts of a statement that `effects` cannot name as an action but that call something.
 * In an expression statement, any call outside an assignment, such as `ready || host.undo()`.
 * In a return value, a call that an array, an object, a template or `new` carries out, such as
 * `return key ? [host.undo()] : []`. A returned predicate (`return a || test(e)`) and an
 * assignment (`to = step(from)`) compute a value, as a declaration does. Guards, quiet calls and
 * calls inside a nested function are no hidden calls: a callback runs only when the action that
 * receives it runs.
 */
function hiddenCalls(
  node: ts.Expression,
  guard: Bool,
  env: Env,
  value: boolean,
  out: { node: ts.Expression; guard: Bool }[]
): void {
  const e = ts.isParenthesizedExpression(node) ? node.expression : node;
  if (ts.isCallExpression(e)) return;
  if (ts.isBinaryExpression(e) && e.operatorToken.kind === ts.SyntaxKind.CommaToken) {
    hiddenCalls(e.left, guard, env, value, out);
    return hiddenCalls(e.right, guard, env, value, out);
  }
  if (ts.isVoidExpression(e) || ts.isAwaitExpression(e))
    return hiddenCalls(e.expression, guard, env, value, out);
  if (ts.isConditionalExpression(e)) {
    const cond = toBool(e.condition, env);
    hiddenCalls(e.whenTrue, { k: 'and', es: [guard, cond] }, env, value, out);
    return hiddenCalls(e.whenFalse, { k: 'and', es: [guard, negate(cond)] }, env, value, out);
  }
  if (ts.isBinaryExpression(e) && e.operatorToken.kind === ts.SyntaxKind.AmpersandAmpersandToken)
    return hiddenCalls(e.right, { k: 'and', es: [guard, toBool(e.left, env)] }, env, value, out);
  if (
    ts.isBinaryExpression(e) &&
    e.operatorToken.kind >= ts.SyntaxKind.FirstAssignment &&
    e.operatorToken.kind <= ts.SyntaxKind.LastAssignment
  )
    return;
  const carrier =
    ts.isArrayLiteralExpression(e) ||
    ts.isObjectLiteralExpression(e) ||
    ts.isTemplateExpression(e) ||
    ts.isNewExpression(e);
  if (value && !carrier) return;
  let found = false;
  const visit = (n: ts.Node): void => {
    if (found || ts.isFunctionLike(n)) return;
    if (ts.isCallExpression(n) && !isQuietCall(n, env) && !isKeyExpr(n, env)) found = true;
    else ts.forEachChild(n, visit);
  };
  visit(e);
  if (found) out.push({ node: e, guard });
}

/** True for a term that names a key, a key table or a binding helper result. */
function namesKey(term: readonly Literal[]): boolean {
  return term.some((l) => !l.neg && (l.a.t === 'key' || l.a.t === 'table' || l.a.t === 'result'));
}

/**
 * The guard of a call with the key parts of the earlier returns (`KeyRuleFact.guarded`). A
 * guard past the term bound gives none: the rule then stays an unresolved key binding.
 */
function guardClauseTerms(guard: Bool, earlier: readonly Prior[]): Literal[][] | undefined {
  try {
    const factors = earlier.map((p) => keysOnly(negate(p.cond)));
    // The call's own guard names no key, so only an earlier return can bind one. When no
    // earlier return names a key, no term of the product can: skip the product. The result is
    // the same, and a handler with many earlier returns stays inside the term bound.
    if (!factors.some((f) => dnf(f).some(namesKey))) return undefined;
    return dnf({ k: 'and', es: [guard, ...factors] });
  } catch (error) {
    if (error instanceof KeyTermLimitError) return undefined;
    throw error;
  }
}

/** A guard with its `when` parts true: only keys, modifiers, tables and helper results stay. */
function keysOnly(e: Bool): Bool {
  switch (e.k) {
    case 'const':
      return e;
    case 'atom':
      return e.a.t === 'when' ? { k: 'const', v: true } : e;
    case 'not':
      if (e.e.k === 'atom') return e.e.a.t === 'when' ? { k: 'const', v: true } : e;
      return keysOnly(negate(e.e));
    default:
      return { k: e.k, es: e.es.map(keysOnly) };
  }
}

interface Walk {
  readonly env: Env;
  readonly sf: ts.SourceFile;
  readonly rules: KeyRuleFact[];
  readonly rows: TableRowFact[];
  /** The call nodes that a rule accounts for. */
  readonly matched: Set<ts.Node>;
}

/** The module paths of the guard calls in the terms, sorted and unique, as `helpers`. */
function helpersOf(
  terms: readonly (readonly Literal[])[],
  env: Env
): { helpers?: readonly (readonly string[])[] } {
  const found = new Map<string, readonly string[]>();
  for (const term of terms)
    for (const l of term) {
      const path = l.a.t === 'when' ? env.calls.get(l.a.v) : undefined;
      if (path) found.set(path.join('.'), path);
    }
  if (found.size === 0) return {};
  return { helpers: [...found.keys()].sort().map((k) => found.get(k)!) };
}

function earlierOf(cond: Bool, digest: string, env: Env): EarlierGuard {
  const keys = new Set<string>();
  const terms = dnf(cond);
  const helpers = helpersOf(terms, env);
  for (const term of terms) {
    const k = term.find((l) => l.a.t === 'key' && !l.neg);
    // A term that names no key can return before any key: the guard holds for every key.
    if (!k) return { keys: null, digest, ...helpers };
    keys.add((k.a as { v: string }).v);
  }
  return { keys: [...keys].sort(), digest, ...helpers };
}

/** A statement that returned before the current one, with its condition. */
interface Prior {
  readonly guard: EarlierGuard;
  readonly cond: Bool;
}

/** Push one rule for each action call of an expression, and one for any call it hides. */
function record(
  expr: ts.Expression,
  guard: Bool,
  earlier: readonly Prior[],
  w: Walk,
  value: boolean
): void {
  const found: { call: ts.CallExpression; guard: Bool }[] = [];
  effects(expr, guard, w.env, found);
  const hidden: { node: ts.Expression; guard: Bool }[] = [];
  hiddenCalls(expr, guard, w.env, value, hidden);
  const push = (node: ts.Node, g: Bool, action: ActionFact, unresolved: boolean): void => {
    const terms = dnf(g);
    if (terms.length === 0) return;
    const digest = sha256(`${JSON.stringify(terms)}|${tokens(node.getText(w.sf))}`);
    const guarded =
      unresolved || terms.some(namesKey) || earlier.length === 0
        ? undefined
        : guardClauseTerms(g, earlier);
    w.rules.push({
      terms,
      action,
      digest,
      earlier: earlier.map((p) => p.guard),
      ...(guarded && guarded.some(namesKey) ? { guarded } : {}),
      ...helpersOf(terms, w.env),
      ...(unresolved ? { unresolved: true as const } : {}),
    });
  };
  for (const f of found)
    if (!isQuietCall(f.call, w.env)) push(f.call, f.guard, actionOf(f.call, w.env), false);
  for (const h of hidden) push(h.node, h.guard, { callee: 'unresolved', args: [] }, true);
  for (const n of [...found.map((f) => f.call), ...hidden.map((h) => h.node)]) w.matched.add(n);
}

/**
 * The constants of a block that only hold a call's result: the block never reads them, or only
 * returns or discards them (`return result;`, `void result;`). Their call is the action. A
 * constant that a guard or a later call reads, such as `const to = step(from)`, holds a value.
 */
function discardedNames(block: ts.Block): Set<string> {
  const declared = new Set<string>();
  for (const s of block.statements)
    if (ts.isVariableStatement(s))
      for (const d of s.declarationList.declarations)
        if (ts.isIdentifier(d.name) && d.initializer) declared.add(d.name.text);
  const read = new Set<string>();
  const visit = (n: ts.Node): void => {
    if (ts.isIdentifier(n) && declared.has(n.text)) {
      let p = n.parent;
      while (p && ts.isParenthesizedExpression(p)) p = p.parent;
      const discard =
        (ts.isVariableDeclaration(p) && p.name === n) ||
        ts.isReturnStatement(p) ||
        ts.isVoidExpression(p) ||
        ts.isExpressionStatement(p);
      if (!discard) read.add(n.text);
    }
    ts.forEachChild(n, visit);
  };
  visit(block);
  return new Set([...declared].filter((name) => !read.has(name)));
}

function walk(stmt: ts.Statement, guard: Bool, earlier: Prior[], w: Walk): boolean {
  if (ts.isBlock(stmt)) {
    const inner = [...earlier];
    const discarded = discardedNames(stmt);
    for (const s of stmt.statements) {
      // `const result = host.undo(); return result;`: the stored call is the action.
      if (ts.isVariableStatement(s))
        for (const d of s.declarationList.declarations)
          if (ts.isIdentifier(d.name) && discarded.has(d.name.text) && d.initializer)
            record(d.initializer, guard, inner, w, true);
      if (walk(s, guard, inner, w)) return true;
    }
    earlier.splice(0, earlier.length, ...inner);
    return false;
  }
  if (ts.isIfStatement(stmt)) {
    const cond = toBool(stmt.expression, w.env);
    const thenGuard: Bool = { k: 'and', es: [guard, cond] };
    walk(stmt.thenStatement, thenGuard, [...earlier], w);
    if (stmt.elseStatement)
      walk(stmt.elseStatement, { k: 'and', es: [guard, negate(cond)] }, [...earlier], w);
    if (terminates(stmt.thenStatement))
      earlier.push({
        guard: earlierOf(cond, sha256(tokens(stmt.expression.getText(w.sf))), w.env),
        cond,
      });
    return terminates(stmt);
  }
  if (ts.isSwitchStatement(stmt) && isKeyExpr(stmt.expression, w.env)) {
    let pending: Bool[] = [];
    for (const clause of stmt.caseBlock.clauses) {
      const lit = ts.isCaseClause(clause) ? stringOf(unwrap(clause.expression)) : undefined;
      pending.push(lit === undefined ? when('default') : atom({ t: 'key', v: keyName(lit) }));
      if (clause.statements.length === 0) continue;
      const g: Bool = { k: 'and', es: [guard, { k: 'or', es: pending }] };
      const inner = [...earlier];
      for (const s of clause.statements) if (walk(s, g, inner, w)) break;
      pending = [];
    }
    return false;
  }
  if (ts.isExpressionStatement(stmt) || (ts.isReturnStatement(stmt) && stmt.expression)) {
    const expr = stmt.expression!;
    // A return gives a table row: the earlier returns did not fire, so their guards are false.
    if (ts.isReturnStatement(stmt))
      row(expr, { k: 'and', es: [guard, ...earlier.map((p) => negate(p.cond))] }, w);
    record(expr, guard, earlier, w, ts.isReturnStatement(stmt));
    return ts.isReturnStatement(stmt);
  }
  if (ts.isReturnStatement(stmt) || ts.isThrowStatement(stmt)) return true;
  if (ts.isTryStatement(stmt)) {
    walk(stmt.tryBlock, guard, earlier, w);
    return false;
  }
  if (ts.isForOfStatement(stmt) || ts.isForStatement(stmt) || ts.isWhileStatement(stmt)) {
    walk(stmt.statement, { k: 'and', es: [guard, when('loop')] }, [...earlier], w);
    return false;
  }
  return false;
}

/** The rows of a binding table: the literal that a return gives under its guard. */
function row(expr: ts.Expression, guard: Bool, w: Walk): void {
  const e = unwrap(expr);
  if (ts.isConditionalExpression(e)) {
    const cond = toBool(e.condition, w.env);
    row(e.whenTrue, { k: 'and', es: [guard, cond] }, w);
    row(e.whenFalse, { k: 'and', es: [guard, negate(cond)] }, w);
    return;
  }
  const lit = stringOf(e);
  let value: RowValue | undefined;
  if (lit !== undefined) value = { lit: safeToken(lit) };
  else if (e.kind === ts.SyntaxKind.NullKeyword || (ts.isIdentifier(e) && e.text === 'undefined'))
    value = { none: true };
  else if (ts.isCallExpression(e)) {
    const path = w.env.resolve(e.expression);
    if (path) value = { forward: path };
  }
  if (!value) return;
  const terms = dnf(guard);
  if (terms.length > 0) w.rows.push({ terms, value });
}

/** True when a node reads the key, a key code or a modifier of the event. */
function readsKey(node: ts.Node, env: Env): boolean {
  if (ts.isExpression(node)) {
    const field = eventField(node, env);
    const keyish = field === 'key' || (field !== undefined && CODE_FIELDS.has(field));
    if (keyish || (field !== undefined && Object.hasOwn(MODIFIER_PROPS, field))) return true;
    if (ts.isIdentifier(node) && env.keyVars.has(node.text)) return true;
  }
  return ts.forEachChild(node, (c) => readsKey(c, env) || undefined) ?? false;
}

/** The key rules and the binding table rows of one key handler. */
export function keyFacts(
  fn: ts.FunctionLikeDeclaration,
  param: string,
  sf: ts.SourceFile,
  resolve: ResolvePath,
  qualify?: Qualifier
): { rules: KeyRuleFact[]; rows: TableRowFact[] } {
  const env = buildEnv(fn, param, resolve, qualify);
  const w: Walk = { env, sf, rules: [], rows: [], matched: new Set() };
  const body = fn.body!;
  if (ts.isBlock(body)) walk(body, { k: 'const', v: true }, [], w);
  else {
    row(body, { k: 'const', v: true }, w);
    const found: { call: ts.CallExpression; guard: Bool }[] = [];
    effects(body, { k: 'const', v: true }, env, found);
    for (const f of found)
      if (!isQuietCall(f.call, env)) {
        w.matched.add(f.call);
        const terms = dnf(f.guard);
        w.rules.push({
          terms,
          action: actionOf(f.call, env),
          digest: sha256(tokens(f.call.getText(sf))),
          earlier: [],
          ...helpersOf(terms, env),
        });
      }
  }
  // One conservative rule for what no rule accounts for: a call through a parameter or `this`
  // (`if (host.escape()) return;`, `switch (e.code) { ... }`), and a closure that reads the key
  // (`const later = () => { if (e.key === 'p') ... }`). Their tokens are its digest, so new
  // keyboard behavior changes an unresolved binding. Helpers, globals and the event are reads.
  const roots = new Set(fn.parameters.flatMap((p) => boundNames(p.name)));
  for (const ev of env.events) roots.delete(ev);
  roots.add('this');
  const loose: string[] = [];
  // An entry holds the call and every condition above it, so `F4` to `F5` changes the digest.
  const context = (n: ts.Node): string => {
    const parts = [n.getText(sf)];
    for (let p = n.parent; p && p !== body; p = p.parent)
      if (ts.isIfStatement(p) || ts.isSwitchStatement(p) || ts.isWhileStatement(p))
        parts.push(p.expression.getText(sf));
      else if (ts.isCaseClause(p)) parts.push(p.expression.getText(sf));
      else if (ts.isConditionalExpression(p)) parts.push(p.condition.getText(sf));
      else if (ts.isBinaryExpression(p)) parts.push(p.left.getText(sf));
    return tokens(parts.join(' ; '));
  };
  const scan = (n: ts.Node): void => {
    if (w.matched.has(n)) return;
    if (n !== body && isFunctionLike(n)) {
      if (shadows(n, [...env.events]) || keyParam(n) || typedKeyParam(n)) return;
      if (readsKey(n, env)) return void loose.push(context(n));
    }
    if (ts.isCallExpression(n) && !isQuietCall(n, env)) {
      const root = accessPath(n.expression)?.path[0];
      if (root === undefined || roots.has(root)) loose.push(context(n));
    }
    ts.forEachChild(n, scan);
  };
  scan(body);
  if (loose.length > 0)
    w.rules.push({
      terms: [[]],
      action: { callee: 'unresolved', args: [] },
      digest: sha256(loose.join('|')),
      earlier: [],
      unresolved: true,
    });
  // A binding table returns literals; a handler that returns its own call results is no table.
  const literal = w.rows.filter((r) => !('forward' in r.value));
  return { rules: w.rules, rows: literal.length > 0 || w.rules.length === 0 ? w.rows : [] };
}
