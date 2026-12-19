// Event routes from the source of one unit, by syntax only: the pointer gestures, the clipboard
// events, the input method composition events and the close and dispose paths that start an
// action. A route is one binding site:
//
// - a listener: `target.addEventListener('type', handler, options)`, or a call of a listener
//   helper (`on`, `once`, `listen`, `addListener`, `bind`) with an event name literal followed
//   by a handler, such as `on(els.stage, 'pointermove', fn)` or `on('compositionstart', fn)`;
// - a JSX attribute, in React (`onMouseDown`, `onDoubleClick`, `onCompositionStart`) and in Vue
//   (`onMousedown`, `onDblclick`, `onCompositionstart`) spelling, with `Capture`, `Once` and
//   `Passive` suffixes;
// - an adapter prop bag member (`{ onMouseDown: fn }`), spread into an element or passed to a
//   render function. In `core` such members are handler tables that a listener binds, so only
//   the listener is a route there;
// - a teardown: a React effect cleanup, a Vue `onUnmounted`, `onBeforeUnmount`, `onScopeDispose`
//   or `onDeactivated` callback, and a Vue watcher `onCleanup` registration;
// - a close or dispose method: a class or object method named `close`, `destroy` or `dispose`
//   that takes no argument, with the same-class methods that it calls through `this`.
//
// A listener whose event type is no literal is an `unresolved-event-binding` gap for a runtime
// probe, never a route. Event types outside these four sources (keys, focus, scroll, resize and
// load events) are left to the key handlers or are no action routes. Facts are plain data and
// depend on the file text alone (`facts.ts`).

import ts from 'typescript';

import { argumentToken, safeId, safeToken, sha256 } from './redact.ts';
import {
  accessPath,
  boundNames,
  isFunctionLike,
  isTypeOnly,
  nodeDigest,
  propName,
  stringOf,
  unwrap,
} from './syntax.ts';

/** The route sources of event and lifecycle bindings. */
export type EventSource = 'pointer' | 'clipboard' | 'composition' | 'lifecycle';
/** The syntax that binds an event route. */
export type EventForm = 'listener' | 'jsx' | 'prop' | 'teardown' | 'method';

/** One event or lifecycle binding site. */
export interface EventFact {
  readonly source: EventSource;
  readonly form: EventForm;
  /** The unit that holds the binding, such as `bindSurface` or `XlsxEditor.destroy`. */
  readonly unit: string;
  /** The context of the route ID: the unit, or the class of a close or dispose method. */
  readonly context: string;
  /** The DOM event type, the teardown hook, or the method name. */
  readonly event: string;
  /** The listener target, the JSX element, `props`, `cleanup`, `object`, or empty. */
  readonly target: string;
  /** Listener options and JSX suffixes: `capture`, `once`, `passive`, `nonpassive`. Sorted. */
  readonly when: readonly string[];
  /** The action part of the route ID: a handler name, a single call, or `inline`. */
  readonly idAction: string;
  /** The action that the route starts; for an inline handler, the calls that it makes. */
  readonly action: string;
  /** Module-scope paths that the handler calls or passes on, for the linker to resolve. */
  readonly refs: readonly (readonly string[])[];
  /** Same-file units that the handler reaches, such as `XlsxEditor.release`. */
  readonly units: readonly string[];
  /** SHA-256 over the binding site and the local handler bodies that it names. */
  readonly digest: string;
}

/** A listener whose event type is no literal: a runtime probe must cover it. */
export interface EventGapFact {
  readonly unit: string;
  readonly digest: string;
}

/** The module facts that the event reader needs. */
export interface EventEnv {
  readonly sf: ts.SourceFile;
  readonly pkg: string;
  readonly moduleNames: ReadonlySet<string>;
  readonly imports: readonly {
    readonly local: string;
    readonly specifier: string;
    readonly imported: string;
  }[];
  /** The class of a class member unit, with the names of its members. */
  readonly cls?: { readonly name: string; readonly decl: ts.ClassDeclaration };
}

const POINTER_EVENTS: ReadonlySet<string> = new Set([
  'click',
  'dblclick',
  'auxclick',
  'contextmenu',
  'mousedown',
  'mouseup',
  'mousemove',
  'mouseenter',
  'mouseleave',
  'mouseover',
  'mouseout',
  'pointerdown',
  'pointerup',
  'pointermove',
  'pointercancel',
  'pointerenter',
  'pointerleave',
  'pointerover',
  'pointerout',
  'gotpointercapture',
  'lostpointercapture',
  'wheel',
  'touchstart',
  'touchmove',
  'touchend',
  'touchcancel',
  'dragstart',
  'drag',
  'dragend',
  'dragenter',
  'dragover',
  'dragleave',
  'drop',
]);
const CLIPBOARD_EVENTS: ReadonlySet<string> = new Set(['copy', 'cut', 'paste']);
const COMPOSITION_EVENTS: ReadonlySet<string> = new Set([
  'compositionstart',
  'compositionupdate',
  'compositionend',
]);
/** Page events that close the editor with its page. */
const PAGE_CLOSE_EVENTS: ReadonlySet<string> = new Set(['pagehide', 'beforeunload', 'unload']);
/** Method names of a close or dispose path. */
export const LIFECYCLE_METHODS: ReadonlySet<string> = new Set(['close', 'destroy', 'dispose']);
/** Listener helpers that take an event name literal and a handler. */
const LISTEN_HELPERS: ReadonlySet<string> = new Set([
  'on',
  'once',
  'listen',
  'addListener',
  'bind',
]);
const REACT_EFFECTS: ReadonlySet<string> = new Set([
  'useEffect',
  'useLayoutEffect',
  'useInsertionEffect',
]);
const VUE_TEARDOWNS: ReadonlySet<string> = new Set([
  'onUnmounted',
  'onBeforeUnmount',
  'onScopeDispose',
  'onDeactivated',
]);
const QUIET_MEMBERS: ReadonlySet<string> = new Set([
  'preventDefault',
  'stopPropagation',
  'stopImmediatePropagation',
]);
/** Methods that return a stop function: subscriptions and observers. */
const STOP_MEMBERS: ReadonlySet<string> = new Set(['on', 'subscribe', 'watch', 'observe']);
const MAX_INLINE_CALLS = 6;
const MAX_THIS_DEPTH = 4;

/** The route source of a DOM event type, or undefined for an event outside the four sources. */
export function eventSource(type: string): EventSource | undefined {
  if (POINTER_EVENTS.has(type)) return 'pointer';
  if (CLIPBOARD_EVENTS.has(type)) return 'clipboard';
  if (COMPOSITION_EVENTS.has(type)) return 'composition';
  if (PAGE_CLOSE_EVENTS.has(type)) return 'lifecycle';
  return undefined;
}

/**
 * The DOM event of a handler prop name in React or Vue spelling, with its suffix options:
 * `onDoubleClick` and `onDblclick` give `dblclick`, `onMouseDownCapture` gives `mousedown` with
 * `capture`. Undefined for a name that is no event of the four sources.
 */
export function handlerEvent(name: string): { event: string; when: string[] } | undefined {
  const m = /^on([A-Z][A-Za-z]*)$/.exec(name);
  if (!m) return undefined;
  let rest = m[1]!;
  const when: string[] = [];
  for (let i = 0; i < 4; i += 1) {
    const event = normalEvent(rest);
    if (eventSource(event)) return { event, when: when.sort() };
    const s = /(Capture|Once|Passive)$/.exec(rest);
    if (!s || s.index === 0) return undefined;
    when.push(s[1]!.toLowerCase());
    rest = rest.slice(0, s.index);
  }
  return undefined;
}

function normalEvent(camel: string): string {
  const lower = camel.toLowerCase();
  return lower === 'doubleclick' ? 'dblclick' : lower;
}

/** A piece of a route ID: a safe token without spaces, else an opaque digest token. */
export function idPart(text: string): string {
  const t = safeToken(text);
  return safeId(t) ? t : `lit#${sha256(text).slice(0, 12)}`;
}

/** The declaration of a name in the scopes around a node, below module scope. */
type Decl =
  | { readonly kind: 'param' }
  | { readonly kind: 'var'; readonly node: ts.VariableDeclaration }
  | { readonly kind: 'function'; readonly node: ts.FunctionDeclaration }
  | { readonly kind: 'other' };

function declIn(statements: readonly ts.Statement[], name: string): Decl | undefined {
  for (const st of statements) {
    if (ts.isVariableStatement(st))
      for (const d of st.declarationList.declarations)
        if (boundNames(d.name).includes(name))
          return ts.isIdentifier(d.name) ? { kind: 'var', node: d } : { kind: 'other' };
    if (ts.isFunctionDeclaration(st) && st.name?.text === name)
      return { kind: 'function', node: st };
    if (ts.isClassDeclaration(st) && st.name?.text === name) return { kind: 'other' };
  }
  return undefined;
}

/** The local declaration of `name` seen from `at`, or undefined for module scope. */
export function findDecl(name: string, at: ts.Node): Decl | undefined {
  for (let n: ts.Node | undefined = at.parent; n && !ts.isSourceFile(n); n = n.parent) {
    if (isFunctionLike(n) && n.parameters.some((p) => boundNames(p.name).includes(name)))
      return { kind: 'param' };
    if (ts.isBlock(n) || ts.isModuleBlock(n) || ts.isCaseClause(n) || ts.isDefaultClause(n)) {
      const d = declIn(n.statements, name);
      if (d) return d;
    }
    if (ts.isCatchClause(n) && n.variableDeclaration) {
      if (boundNames(n.variableDeclaration.name).includes(name)) return { kind: 'other' };
    }
    if (
      (ts.isForOfStatement(n) || ts.isForInStatement(n) || ts.isForStatement(n)) &&
      n.initializer &&
      ts.isVariableDeclarationList(n.initializer) &&
      n.initializer.declarations.some((d) => boundNames(d.name).includes(name))
    )
      return { kind: 'other' };
  }
  return undefined;
}

/** How an access expression resolves from a node: a module path, a local value or `this`. */
type Ref =
  | { readonly kind: 'module'; readonly path: readonly string[] }
  | { readonly kind: 'local'; readonly decl: Decl; readonly path: readonly string[] }
  | { readonly kind: 'this'; readonly path: readonly string[] };

function resolveRef(expr: ts.Expression, at: ts.Node, env: EventEnv): Ref | undefined {
  const access = accessPath(expr);
  if (!access) return undefined;
  const root = access.path[0]!;
  if (root === 'this') return { kind: 'this', path: access.path };
  const decl = findDecl(root, at);
  if (decl) return { kind: 'local', decl, path: access.path };
  return env.moduleNames.has(root) ? { kind: 'module', path: access.path } : undefined;
}

/** A function initializer of a local declaration, or the declared function. */
function localFunction(decl: Decl): ts.FunctionLikeDeclaration | undefined {
  if (decl.kind === 'function') return decl.node;
  if (decl.kind !== 'var' || !decl.node.initializer) return undefined;
  const init = unwrap(decl.node.initializer);
  return ts.isArrowFunction(init) || ts.isFunctionExpression(init) ? init : undefined;
}

/** The call that initializes a local declaration, such as `const clip = clipboardHandlers(...)`. */
function localOrigin(decl: Decl): ts.CallExpression | undefined {
  if (decl.kind !== 'var' || !decl.node.initializer) return undefined;
  const init = unwrap(decl.node.initializer);
  return ts.isCallExpression(init) ? init : undefined;
}

/** What the linker needs of a handler: resolved paths, same-file units and local digests. */
interface Reach {
  readonly refs: string[][];
  readonly units: Set<string>;
  readonly extra: string[];
  readonly seen: Set<ts.Node>;
}

const newReach = (): Reach => ({ refs: [], units: new Set(), extra: [], seen: new Set() });

function addRef(reach: Reach, path: readonly string[]): void {
  const key = path.join('.');
  if (!reach.refs.some((p) => p.join('.') === key)) reach.refs.push([...path]);
}

/** Record what one called or passed expression reaches: one level of local helpers. */
function reachOf(expr: ts.Expression, at: ts.Node, env: EventEnv, reach: Reach): void {
  const r = resolveRef(expr, at, env);
  if (!r) return;
  if (r.kind === 'module') return addRef(reach, r.path);
  if (r.kind === 'this') {
    const member = r.path[1];
    if (r.path.length === 2 && env.cls && member && classMember(env.cls.decl, member))
      reach.units.add(`${env.cls.name}.${safeToken(member)}`);
    return;
  }
  const fn = localFunction(r.decl);
  if (fn && !reach.seen.has(fn)) {
    reach.seen.add(fn);
    reach.extra.push(nodeDigest(fn, env.sf));
    calls(fn, env, reach);
    return;
  }
  const origin = localOrigin(r.decl);
  if (origin && !reach.seen.has(origin)) {
    reach.seen.add(origin);
    reach.extra.push(nodeDigest(origin, env.sf));
    reachOf(origin.expression, origin, env, reach);
  }
}

/** The calls and the passed callbacks of a function body, nested callbacks included. */
function calls(fn: ts.Node, env: EventEnv, reach: Reach): void {
  const visit = (n: ts.Node): void => {
    if (isTypeOnly(n)) return;
    if (ts.isCallExpression(n)) {
      reachOf(n.expression, n, env, reach);
      for (const a of n.arguments) {
        const e = unwrap(a);
        if (ts.isIdentifier(e) || ts.isPropertyAccessExpression(e)) reachOf(e, n, env, reach);
      }
    }
    ts.forEachChild(n, visit);
  };
  visit(fn);
}

function classMember(decl: ts.ClassDeclaration, name: string): boolean {
  return decl.members.some((m) => propName(m.name) === name);
}

/** The label of a callee: its access path, with the handler's own parameter as `event`. */
function calleeLabel(callee: ts.Expression, params: ReadonlySet<string>): string {
  const path = accessPath(callee)?.path;
  if (!path) return 'call';
  const parts = params.has(path[0]!) ? ['event', ...path.slice(1)] : path;
  return parts.map(safeToken).join('.');
}

function argsLabel(call: ts.CallExpression): string {
  return call.arguments
    .map((a) => {
      const e = unwrap(a);
      const lit = stringOf(e);
      if (lit !== undefined) return argumentToken(lit);
      if (ts.isNumericLiteral(e)) return e.text;
      if (e.kind === ts.SyntaxKind.TrueKeyword) return 'true';
      if (e.kind === ts.SyntaxKind.FalseKeyword) return 'false';
      if (e.kind === ts.SyntaxKind.NullKeyword) return 'null';
      return '_';
    })
    .join(',');
}

/** The one call of a body: `(e) => f(e)`, `{ f(e); }` or `{ return f(e); }`. */
function singleCall(fn: ts.FunctionLikeDeclaration): ts.CallExpression | undefined {
  const body = fn.body;
  if (!body) return undefined;
  if (!ts.isBlock(body)) {
    const e = unwrap(body);
    return ts.isCallExpression(e) ? e : undefined;
  }
  if (body.statements.length !== 1) return undefined;
  const st = body.statements[0]!;
  const e =
    ts.isExpressionStatement(st) || (ts.isReturnStatement(st) && st.expression)
      ? unwrap(st.expression!)
      : undefined;
  return e && ts.isCallExpression(e) ? e : undefined;
}

interface Described {
  readonly idAction: string;
  readonly action: string;
  readonly reach: Reach;
}

/** The action of an inline handler: its single call, else its calls as `inline(...)`. */
function describeFn(fn: ts.FunctionLikeDeclaration, env: EventEnv, reach: Reach): Described {
  const params = new Set(fn.parameters.flatMap((p) => boundNames(p.name)));
  calls(fn, env, reach);
  const one = singleCall(fn);
  if (one) {
    const label = `${calleeLabel(one.expression, params)}(${argsLabel(one)})`;
    return { idAction: idPart(label), action: label, reach };
  }
  const labels = new Set<string>();
  const visit = (n: ts.Node): void => {
    if (isTypeOnly(n)) return;
    if (ts.isCallExpression(n)) {
      const callee = unwrap(n.expression);
      const quiet = ts.isPropertyAccessExpression(callee) && QUIET_MEMBERS.has(callee.name.text);
      if (!quiet) labels.add(calleeLabel(n.expression, params));
    }
    ts.forEachChild(n, visit);
  };
  if (fn.body) visit(fn.body);
  if (labels.size === 0) {
    // An empty body does nothing; a body of assignments only is an inline handler with no call.
    const empty = fn.body && ts.isBlock(fn.body) && fn.body.statements.length === 0;
    return empty
      ? { idAction: 'noop', action: 'noop()', reach }
      : { idAction: 'inline', action: 'inline()', reach };
  }
  const list = [...labels].sort().slice(0, MAX_INLINE_CALLS);
  return { idAction: 'inline', action: `inline(${list.join(',')})`, reach };
}

/**
 * The action of a handler expression. A named handler keeps its name; a member of a local
 * handler table names the call that made the table, as `clipboardHandlers().onCopy`.
 */
function describe(expr: ts.Expression, at: ts.Node, env: EventEnv): Described {
  const reach = newReach();
  const e = unwrap(expr);
  if (ts.isArrowFunction(e) || ts.isFunctionExpression(e)) return describeFn(e, env, reach);
  const access = accessPath(e);
  if (!access) {
    calls(e, env, reach);
    return { idAction: 'expr', action: 'expr', reach };
  }
  let label = access.path.map(safeToken).join('.');
  const r = resolveRef(e, at, env);
  if (r?.kind === 'local') {
    const origin = localOrigin(r.decl);
    const originPath = origin && accessPath(origin.expression)?.path;
    if (origin && originPath && access.path.length > 1)
      label = `${originPath.map(safeToken).join('.')}().${access.path.slice(1).map(safeToken).join('.')}`;
  }
  reachOf(e, at, env, reach);
  return { idAction: idPart(label), action: label, reach };
}

/** The tokens of listener options: `true` is capture; an object names its flags. */
function optionTokens(opts: ts.Expression | undefined): string[] {
  if (!opts) return [];
  const o = unwrap(opts);
  if (o.kind === ts.SyntaxKind.TrueKeyword) return ['capture'];
  if (!ts.isObjectLiteralExpression(o))
    return o.kind === ts.SyntaxKind.FalseKeyword ? [] : ['options'];
  const out: string[] = [];
  for (const p of o.properties) {
    if (!ts.isPropertyAssignment(p)) continue;
    const key = propName(p.name);
    const v = unwrap(p.initializer).kind;
    const on = v === ts.SyntaxKind.TrueKeyword;
    const off = v === ts.SyntaxKind.FalseKeyword;
    if (key === 'capture' && on) out.push('capture');
    else if (key === 'once' && on) out.push('once');
    else if (key === 'passive' && on) out.push('passive');
    else if (key === 'passive' && off) out.push('nonpassive');
    else if (key === 'signal') out.push('signal');
  }
  return out.sort();
}

function targetLabel(expr: ts.Expression): string {
  const path = accessPath(expr)?.path;
  return path ? idPart(path.map(safeToken).join('.')) : 'expr';
}

function handlerLike(expr: ts.Expression | undefined): boolean {
  if (!expr) return false;
  const e = unwrap(expr);
  return (
    ts.isArrowFunction(e) ||
    ts.isFunctionExpression(e) ||
    ts.isIdentifier(e) ||
    ts.isPropertyAccessExpression(e)
  );
}

const memberName = (callee: ts.Expression): string | undefined =>
  ts.isPropertyAccessExpression(callee)
    ? callee.name.text
    : ts.isIdentifier(callee)
      ? callee.text
      : undefined;

/** The first word of a static `className` or `class` attribute of a JSX element. */
function staticClass(attrs: ts.JsxAttributes): string | undefined {
  for (const a of attrs.properties) {
    if (!ts.isJsxAttribute(a) || !ts.isIdentifier(a.name)) continue;
    if (a.name.text !== 'className' && a.name.text !== 'class') continue;
    const lit = a.initializer && ts.isStringLiteral(a.initializer) ? a.initializer.text : undefined;
    const word = lit?.trim().split(/\s+/)[0];
    if (word) return word;
  }
  return undefined;
}

/** True when a local name is imported from one of the given modules. */
function importedFrom(
  env: EventEnv,
  local: string,
  modules: readonly string[]
): string | undefined {
  const imp = env.imports.find((i) => i.local === local && modules.includes(i.specifier));
  return imp?.imported;
}

/** The hook name of a React effect call, `useEffect(...)` or `React.useEffect(...)`. */
function reactEffect(callee: ts.Expression, env: EventEnv): string | undefined {
  if (ts.isIdentifier(callee)) {
    const imported = importedFrom(env, callee.text, ['react']);
    return imported && REACT_EFFECTS.has(imported) ? imported : undefined;
  }
  if (ts.isPropertyAccessExpression(callee) && ts.isIdentifier(callee.expression)) {
    const ns = env.imports.find(
      (i) => i.local === (callee.expression as ts.Identifier).text && i.specifier === 'react'
    );
    if (
      ns &&
      (ns.imported === '*' || ns.imported === 'default') &&
      REACT_EFFECTS.has(callee.name.text)
    )
      return callee.name.text;
  }
  return undefined;
}

/**
 * The returns of an effect body that give a cleanup, nested functions left out. A block body
 * returns its cleanup explicitly. An expression body gives its value back too, but a call such
 * as `() => field.focus()` gives nothing to call: an expression body is a cleanup only when it
 * is a function, or a call of a module function or of a subscription member that returns a stop
 * function, such as `() => listenSaveKey(el, save)` or `() => editor.on('change', f)`.
 */
function cleanups(fn: ts.FunctionLikeDeclaration, env: EventEnv): ts.Expression[] {
  const body = fn.body;
  if (!body) return [];
  if (!ts.isBlock(body)) {
    const e = unwrap(body);
    if (ts.isArrowFunction(e) || ts.isFunctionExpression(e)) return [body];
    if (!ts.isCallExpression(e)) return [];
    const callee = unwrap(e.expression);
    const member = ts.isPropertyAccessExpression(callee) ? callee.name.text : undefined;
    const r = resolveRef(callee, e, env);
    return r?.kind === 'module' || (member !== undefined && STOP_MEMBERS.has(member)) ? [body] : [];
  }
  const out: ts.Expression[] = [];
  const visit = (n: ts.Node): void => {
    if (isFunctionLike(n) || isTypeOnly(n)) return;
    if (ts.isReturnStatement(n) && n.expression && cleanupValue(n.expression))
      out.push(n.expression);
    ts.forEachChild(n, visit);
  };
  body.statements.forEach(visit);
  return out;
}

function cleanupValue(expr: ts.Expression): boolean {
  const e = unwrap(expr);
  if (e.kind === ts.SyntaxKind.NullKeyword || e.kind === ts.SyntaxKind.FalseKeyword) return false;
  if (ts.isIdentifier(e) && e.text === 'undefined') return false;
  if (ts.isVoidExpression(e)) return false;
  return true;
}

/** The action of a cleanup value: a function, or the stop function that a call returns. */
function describeCleanup(expr: ts.Expression, at: ts.Node, env: EventEnv): Described {
  const e = unwrap(expr);
  if (ts.isCallExpression(e)) {
    const reach = newReach();
    calls(e, env, reach);
    const label = `returns:${calleeLabel(e.expression, new Set())}`;
    return { idAction: idPart(label), action: label, reach };
  }
  if (ts.isIdentifier(e)) {
    const r = resolveRef(e, at, env);
    const origin = r?.kind === 'local' ? localOrigin(r.decl) : undefined;
    if (origin) {
      const reach = newReach();
      reachOf(e, at, env, reach);
      const label = `returns:${calleeLabel(origin.expression, new Set())}`;
      return { idAction: idPart(label), action: label, reach };
    }
  }
  return describe(e, at, env);
}

/** Same-class methods that a method reaches through `this`, to a bounded depth. */
function thisClosure(method: ts.MethodDeclaration, cls: ts.ClassDeclaration): string[] {
  const out = new Set<string>();
  let frontier: ts.Node[] = [method];
  for (let depth = 0; depth < MAX_THIS_DEPTH && frontier.length > 0; depth += 1) {
    const next: ts.Node[] = [];
    for (const node of frontier) {
      const visit = (n: ts.Node): void => {
        if (ts.isCallExpression(n)) {
          const path = accessPath(n.expression)?.path;
          const name = path && path.length === 2 && path[0] === 'this' ? path[1]! : undefined;
          const m = name && cls.members.find((x) => propName(x.name) === name);
          if (name && m && !out.has(name) && m !== method) {
            out.add(name);
            next.push(m);
          }
        }
        ts.forEachChild(n, visit);
      };
      visit(node);
    }
    frontier = next;
  }
  return [...out].sort();
}

/**
 * The function nodes that a unit registers through `addEventListener`: an inline handler, or a
 * local function that the call names. A key handler among them is a listener of the unit.
 */
export function registeredHandlers(root: ts.Node): Set<ts.Node> {
  const out = new Set<ts.Node>();
  const visit = (n: ts.Node): void => {
    if (isTypeOnly(n)) return;
    if (
      ts.isCallExpression(n) &&
      memberName(unwrap(n.expression)) === 'addEventListener' &&
      n.arguments[1]
    ) {
      const h = unwrap(n.arguments[1]);
      if (ts.isArrowFunction(h) || ts.isFunctionExpression(h)) out.add(h);
      else if (ts.isIdentifier(h)) {
        const d = findDecl(h.text, n);
        const fn = d && localFunction(d);
        if (fn) out.add(fn);
      }
    }
    ts.forEachChild(n, visit);
  };
  visit(root);
  return out;
}

/** The event and lifecycle binding sites of one unit. */
export function eventFacts(
  unit: string,
  root: ts.Node,
  env: EventEnv
): { events: EventFact[]; gaps: EventGapFact[] } {
  const events: EventFact[] = [];
  const gaps: EventGapFact[] = [];
  const adapter = env.pkg === 'react' || env.pkg === 'vue';
  const push = (
    source: EventSource,
    form: EventForm,
    site: ts.Node,
    event: string,
    target: string,
    when: readonly string[],
    d: Described,
    context = unit
  ): void => {
    events.push({
      source,
      form,
      unit,
      context,
      event,
      target,
      when: [...new Set(when)].sort(),
      idAction: d.idAction,
      action: d.action,
      refs: d.reach.refs,
      units: [...d.reach.units].sort(),
      digest: sha256([nodeDigest(site, env.sf), ...d.reach.extra].join('|')),
    });
  };

  const listener = (call: ts.CallExpression): void => {
    const callee = unwrap(call.expression);
    const name = memberName(callee);
    let type: string | undefined;
    let handler: ts.Expression | undefined;
    let target = '_';
    let opts: ts.Expression | undefined;
    if (name === 'addEventListener' && ts.isPropertyAccessExpression(callee)) {
      if (call.arguments.length < 2) return;
      type = stringOf(unwrap(call.arguments[0]!));
      if (type === undefined) {
        gaps.push({ unit, digest: nodeDigest(call, env.sf) });
        return;
      }
      handler = call.arguments[1];
      target = targetLabel(callee.expression);
      opts = call.arguments[2];
    } else if (name && LISTEN_HELPERS.has(name)) {
      for (const i of [0, 1]) {
        const lit = call.arguments[i] && stringOf(unwrap(call.arguments[i]!));
        if (lit === undefined || !eventSource(lit) || !handlerLike(call.arguments[i + 1])) continue;
        type = lit;
        handler = call.arguments[i + 1];
        target = i === 1 ? targetLabel(call.arguments[0]!) : '_';
        opts = call.arguments[i + 2];
        break;
      }
    }
    const source = type === undefined ? undefined : eventSource(type);
    if (!source || !handler || type === undefined) return;
    push(source, 'listener', call, type, target, optionTokens(opts), describe(handler, call, env));
  };

  const teardown = (call: ts.CallExpression): void => {
    const callee = unwrap(call.expression);
    const fnArg = call.arguments[0] && unwrap(call.arguments[0]);
    const effect = reactEffect(callee, env);
    if (effect && fnArg && (ts.isArrowFunction(fnArg) || ts.isFunctionExpression(fnArg))) {
      for (const value of cleanups(fnArg, env))
        push(
          'lifecycle',
          'teardown',
          call,
          effect,
          'cleanup',
          [],
          describeCleanup(value, value, env)
        );
      return;
    }
    if (!ts.isIdentifier(callee) || !fnArg) return;
    const hook = importedFrom(env, callee.text, ['vue']);
    if (hook && VUE_TEARDOWNS.has(hook)) {
      push('lifecycle', 'teardown', call, hook, 'scope', [], describeCleanup(fnArg, call, env));
      return;
    }
    // A Vue watcher's cleanup registration: `watch(src, (v, old, onCleanup) => onCleanup(stop))`.
    if (callee.text === 'onCleanup' && findDecl('onCleanup', call)?.kind === 'param')
      push(
        'lifecycle',
        'teardown',
        call,
        'onCleanup',
        'watch',
        [],
        describeCleanup(fnArg, call, env)
      );
  };

  const jsx = (attr: ts.JsxAttribute): void => {
    if (!ts.isIdentifier(attr.name)) return;
    const h = handlerEvent(attr.name.text);
    const init = attr.initializer;
    if (!h || !init || !ts.isJsxExpression(init) || !init.expression) return;
    const el = attr.parent.parent;
    const tag = idPart(el.tagName.getText(env.sf));
    const cls = staticClass(attr.parent);
    const source = eventSource(h.event)!;
    push(
      source,
      'jsx',
      attr,
      h.event,
      cls ? `${tag}.${idPart(cls)}` : tag,
      h.when,
      describe(init.expression, attr, env)
    );
  };

  const prop = (p: ts.PropertyAssignment | ts.ShorthandPropertyAssignment): void => {
    const name = propName(p.name);
    const h = name === undefined ? undefined : handlerEvent(name);
    if (!h) return;
    const value = ts.isPropertyAssignment(p) ? p.initializer : p.name;
    if (ts.isObjectLiteralExpression(unwrap(value))) return;
    push(eventSource(h.event)!, 'prop', p, h.event, 'props', h.when, describe(value, p, env));
  };

  const objectMethod = (n: ts.Node): void => {
    if (!n.parent || !ts.isObjectLiteralExpression(n.parent)) return;
    let fn: ts.FunctionLikeDeclaration | undefined;
    let name: string | undefined;
    if (ts.isMethodDeclaration(n)) [fn, name] = [n, propName(n.name)];
    else if (ts.isPropertyAssignment(n)) {
      const init = unwrap(n.initializer);
      if (ts.isArrowFunction(init) || ts.isFunctionExpression(init))
        [fn, name] = [init, propName(n.name)];
    }
    if (!fn || !name || !LIFECYCLE_METHODS.has(name) || fn.parameters.length > 0 || !fn.body)
      return;
    push('lifecycle', 'method', n, name, 'object', [], describeFn(fn, env, newReach()));
  };

  // A close or dispose method of a class: the unit is the method itself.
  if (env.cls && ts.isMethodDeclaration(root) && root.parent === env.cls.decl) {
    const name = propName(root.name);
    const isStatic = (ts.getModifiers(root) ?? []).some(
      (m) => m.kind === ts.SyntaxKind.StaticKeyword
    );
    if (
      name &&
      LIFECYCLE_METHODS.has(name) &&
      root.parameters.length === 0 &&
      root.body &&
      !isStatic
    ) {
      const reach = newReach();
      calls(root, env, reach);
      for (const m of thisClosure(root, env.cls.decl))
        reach.units.add(`${env.cls.name}.${safeToken(m)}`);
      const label = `${env.cls.name}.${safeToken(name)}`;
      push(
        'lifecycle',
        'method',
        root,
        name,
        '',
        [],
        { idAction: idPart(label), action: label, reach },
        env.cls.name
      );
    }
  }

  const visit = (n: ts.Node): void => {
    if (isTypeOnly(n)) return;
    if (ts.isCallExpression(n)) {
      listener(n);
      teardown(n);
    } else if (ts.isJsxAttribute(n)) jsx(n);
    else if (adapter && (ts.isPropertyAssignment(n) || ts.isShorthandPropertyAssignment(n)))
      prop(n);
    if (ts.isMethodDeclaration(n) || ts.isPropertyAssignment(n)) objectMethod(n);
    ts.forEachChild(n, visit);
  };
  visit(root);
  return { events, gaps };
}
