// Which parameter of a function is a key event: read as `<param>.key`, as a key code, through
// an alias or a destructuring, or typed as a key event. `key-facts.ts` reads the guards and the
// actions of the handlers that these functions find.

import ts from 'typescript';

import { boundNames, propName, stringOf, unwrap } from './syntax.ts';

export type Modifier = 'Mod' | 'Ctrl' | 'Meta' | 'Alt' | 'Shift';

export const MODIFIER_PROPS: Readonly<Record<string, Modifier>> = {
  ctrlKey: 'Ctrl',
  metaKey: 'Meta',
  altKey: 'Alt',
  shiftKey: 'Shift',
};

export const KEY_TYPE = /Key(board)?Event|Keys\b|KeyState/;
/** Event fields that name a physical key or a legacy key number, not a key value. */
export const CODE_FIELDS: ReadonlySet<string> = new Set(['code', 'keyCode', 'charCode']);

/**
 * The `keyParam` result for a key event parameter that is an object binding pattern, such as
 * `({ key, ctrlKey }: KeyboardEvent) => ...`. It is no identifier, so no expression matches it.
 */
export const DESTRUCTURED_KEY_EVENT = '{key}';

/** The field of an access `<root>.field` or `<root>['field']` when `root` is an identifier. */
export function accessField(
  node: ts.Node
): { readonly root: string; readonly field: string } | undefined {
  if (ts.isPropertyAccessExpression(node) && ts.isIdentifier(node.expression))
    return { root: node.expression.text, field: node.name.text };
  if (ts.isElementAccessExpression(node) && ts.isIdentifier(node.expression)) {
    const field = stringOf(node.argumentExpression);
    if (field !== undefined) return { root: node.expression.text, field };
  }
  return undefined;
}

/** The local names of an object binding pattern, each with the field that it binds. */
export function patternFields(pattern: ts.ObjectBindingPattern): Map<string, string> {
  const out = new Map<string, string>();
  for (const el of pattern.elements) {
    if (el.dotDotDotToken || !ts.isIdentifier(el.name)) continue;
    const field = el.propertyName ? propName(el.propertyName) : el.name.text;
    if (field !== undefined) out.set(el.name.text, field);
  }
  return out;
}

/** True when the parent of `node` switches on it or compares it with a string literal. */
function testedAgainstLiteral(node: ts.Expression): boolean {
  const parent = node.parent;
  if (!parent) return false;
  if (ts.isSwitchStatement(parent)) return true;
  return (
    ts.isBinaryExpression(parent) &&
    stringOf(unwrap(parent.left === node ? parent.right : parent.left)) !== undefined
  );
}

/** True when the body tests one of the names against a literal, outside nested functions. */
function testsName(body: ts.Node, names: ReadonlySet<string>): boolean {
  let found = false;
  const visit = (node: ts.Node): void => {
    if (found || (node !== body && ts.isFunctionLike(node))) return;
    if (ts.isIdentifier(node) && names.has(node.text) && testedAgainstLiteral(node)) found = true;
    else ts.forEachChild(node, visit);
  };
  visit(body);
  return found;
}

/**
 * The object binding pattern parameter that destructures a key event: it binds `key`, and its
 * type names a key event, it also binds a modifier, or the body tests the bound key.
 */
export function destructuredKeyParam(
  fn: ts.FunctionLikeDeclaration
): ts.ObjectBindingPattern | undefined {
  if (!fn.body) return undefined;
  for (const p of fn.parameters) {
    if (!ts.isObjectBindingPattern(p.name)) continue;
    const fields = patternFields(p.name);
    const keys = new Set([...fields].filter(([, f]) => f === 'key').map(([local]) => local));
    const codes = [...fields.values()].some((f) => CODE_FIELDS.has(f));
    if (keys.size === 0 && !codes) continue;
    if (
      [...fields.values()].some((f) => Object.hasOwn(MODIFIER_PROPS, f)) ||
      (p.type && KEY_TYPE.test(p.type.getText())) ||
      testsName(fn.body, keys)
    )
      return p.name;
  }
  return undefined;
}

/** True when a nested function declares one of the names as its own parameter. */
export function shadows(fn: ts.SignatureDeclaration, names: readonly string[]): boolean {
  return fn.parameters.some((p) => boundNames(p.name).some((n) => names.includes(n)));
}

/**
 * The parameter that a function reads as a key event, or undefined: a parameter read as
 * `<param>.key`, `<param>['key']` or `const { key } = <param>` whose type names a key event, or
 * that the body also compares with a literal, switches on, or reads a modifier of. A parameter
 * that destructures a key event gives `DESTRUCTURED_KEY_EVENT`. A record with an unrelated `key`
 * field is no key event.
 */
export function keyParam(fn: ts.FunctionLikeDeclaration): string | undefined {
  if (!fn.body) return undefined;
  const params = fn.parameters.filter((p) => ts.isIdentifier(p.name));
  const names = params.map((p) => (p.name as ts.Identifier).text);
  // `const ev = e`: an alias reads for its parameter.
  const alias = new Map(names.map((n) => [n, n]));
  const read = new Set<string>();
  const evidence = new Set<string>();
  const keyLocals = new Map<string, Set<string>>();
  const codes = new Set<string>();
  const visit = (node: ts.Node): void => {
    // A closure reads the event too (`link.ts` reports it as unresolved), unless it shadows it.
    if (node !== fn.body && ts.isFunctionLike(node) && shadows(node, names)) return;
    if (ts.isVariableDeclaration(node) && ts.isIdentifier(node.name) && node.initializer) {
      const init = unwrap(node.initializer);
      if (ts.isIdentifier(init) && alias.has(init.text))
        alias.set(node.name.text, alias.get(init.text)!);
    }
    const access = accessField(node);
    if (access && alias.has(access.root)) {
      const p = alias.get(access.root)!;
      if (access.field === 'key') {
        read.add(p);
        if (testedAgainstLiteral(node as ts.Expression)) evidence.add(p);
      }
      if (CODE_FIELDS.has(access.field)) codes.add(p);
      if (Object.hasOwn(MODIFIER_PROPS, access.field)) evidence.add(p);
    }
    if (
      ts.isVariableDeclaration(node) &&
      ts.isObjectBindingPattern(node.name) &&
      node.initializer &&
      ts.isIdentifier(unwrap(node.initializer))
    ) {
      const p = alias.get((unwrap(node.initializer) as ts.Identifier).text);
      if (p !== undefined)
        for (const [local, field] of patternFields(node.name)) {
          if (CODE_FIELDS.has(field)) codes.add(p);
          if (field === 'key') {
            read.add(p);
            const set = keyLocals.get(p) ?? new Set<string>();
            keyLocals.set(p, set.add(local));
          }
          if (Object.hasOwn(MODIFIER_PROPS, field)) evidence.add(p);
        }
    }
    ts.forEachChild(node, visit);
  };
  visit(fn.body);
  for (const [p, locals] of keyLocals) if (testsName(fn.body, locals)) evidence.add(p);
  for (const p of params) {
    const name = (p.name as ts.Identifier).text;
    const typed = p.type !== undefined && KEY_TYPE.test(p.type.getText());
    if (read.has(name) && (evidence.has(name) || typed)) return name;
    // A handler that reads only a physical key code: its guards name no key, so its rules
    // become unresolved key bindings. Other records have a `code` too, so it needs a key type
    // or a modifier read.
    if (codes.has(name) && (typed || evidence.has(name))) return name;
  }
  return destructuredKeyParam(fn) ? DESTRUCTURED_KEY_EVENT : undefined;
}

/**
 * A parameter typed as a key event that `keyParam` does not find, because the body reads no key:
 * a handler whose calls `key-facts.ts` can only report as one unresolved key binding.
 */
export function typedKeyParam(fn: ts.FunctionLikeDeclaration): string | undefined {
  if (!fn.body || destructuredKeyParam(fn)) return undefined;
  const typed = fn.parameters.find(
    (p) => ts.isIdentifier(p.name) && p.type && KEY_TYPE.test(p.type.getText())
  );
  return typed && (typed.name as ts.Identifier).text;
}
