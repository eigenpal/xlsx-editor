// Syntax helpers over the `typescript` 6 parser. The inventory uses the parser only: no program,
// no type checker and no module loading, so it reads a base revision as text and stays fast.

import ts from 'typescript';

import { sha256 } from './redact.ts';

/** Parse one file. The script kind follows the extension, so `.tsx` keeps its JSX. */
export function parse(path: string, text: string): ts.SourceFile {
  const kind = path.endsWith('.tsx') ? ts.ScriptKind.TSX : ts.ScriptKind.TS;
  const file = ts.createSourceFile(path, text, ts.ScriptTarget.Latest, true, kind);
  // The parser recovers from syntax errors. Its partial tree cannot prove
  // the absence of a caller. Refuse it even when the file is mid-edit.
  const diagnostics = (file as ts.SourceFile & { parseDiagnostics?: unknown }).parseDiagnostics;
  if (!Array.isArray(diagnostics) || diagnostics.length) throw new SyntaxError('invalid source');
  return file;
}

/**
 * The digest of a node's text with comments and layout removed: the tokens, one space apart.
 * A comment or a format change keeps the digest; a changed token changes it.
 */
export function nodeDigest(node: ts.Node, sf: ts.SourceFile): string {
  return sha256(tokens(node.getText(sf)));
}

/** The tokens of a text, without trivia, one space apart. */
export function tokens(text: string): string {
  const scanner = ts.createScanner(ts.ScriptTarget.Latest, true, ts.LanguageVariant.JSX, text);
  const out: string[] = [];
  for (let kind = scanner.scan(); kind !== ts.SyntaxKind.EndOfFileToken; kind = scanner.scan()) {
    out.push(scanner.getTokenText());
    if (out.length > 200_000) throw new RangeError('token limit');
  }
  return out.join(' ');
}

/** The text of a string literal or a no-substitution template, else undefined. */
export function stringOf(node: ts.Node | undefined): string | undefined {
  if (!node) return undefined;
  if (ts.isStringLiteral(node) || ts.isNoSubstitutionTemplateLiteral(node)) return node.text;
  return undefined;
}

/** The name text of a property name, when it is static. */
export function propName(name: ts.PropertyName | ts.MemberName | undefined): string | undefined {
  if (!name) return undefined;
  if (ts.isIdentifier(name) || ts.isPrivateIdentifier(name)) return name.text;
  if (ts.isStringLiteral(name) || ts.isNumericLiteral(name)) return name.text;
  if (ts.isNoSubstitutionTemplateLiteral(name)) return name.text;
  return undefined;
}

/** Strip parentheses, `!` non-null assertions, `as` and `satisfies` casts. */
export function unwrap(node: ts.Expression): ts.Expression {
  let e = node;
  for (;;) {
    if (ts.isParenthesizedExpression(e) || ts.isNonNullExpression(e)) e = e.expression;
    else if (ts.isAsExpression(e) || ts.isSatisfiesExpression(e) || ts.isTypeAssertionExpression(e))
      e = e.expression;
    else return e;
  }
}

/**
 * A static access path, such as `['store', 'sheetIndex']` for `store.sheetIndex` or
 * `store['sheetIndex']`. `bracket` is true when a literal bracket access is on the path.
 * Undefined for any other expression.
 */
export function accessPath(
  node: ts.Expression
): { readonly path: string[]; readonly bracket: boolean } | undefined {
  const e = unwrap(node);
  if (ts.isIdentifier(e)) return { path: [e.text], bracket: false };
  if (e.kind === ts.SyntaxKind.ThisKeyword) return { path: ['this'], bracket: false };
  if (ts.isPropertyAccessExpression(e)) {
    const inner = accessPath(e.expression);
    return inner && { path: [...inner.path, e.name.text], bracket: inner.bracket };
  }
  if (ts.isElementAccessExpression(e)) {
    const key = stringOf(e.argumentExpression);
    const inner = key === undefined ? undefined : accessPath(e.expression);
    return inner && { path: [...inner.path, key!], bracket: true };
  }
  return undefined;
}

/** True for a function-like node with a body: a declaration, an expression, an arrow or a method. */
export function isFunctionLike(node: ts.Node): node is ts.FunctionLikeDeclaration {
  return (
    ts.isFunctionDeclaration(node) ||
    ts.isFunctionExpression(node) ||
    ts.isArrowFunction(node) ||
    ts.isMethodDeclaration(node) ||
    ts.isGetAccessorDeclaration(node) ||
    ts.isSetAccessorDeclaration(node) ||
    ts.isConstructorDeclaration(node)
  );
}

/** The names that a binding name declares: an identifier, or each name of a pattern. */
export function boundNames(name: ts.BindingName): string[] {
  if (ts.isIdentifier(name)) return [name.text];
  const out: string[] = [];
  for (const el of name.elements) if (!ts.isOmittedExpression(el)) out.push(...boundNames(el.name));
  return out;
}

/** True for a node that holds a type only. The inventory never descends into types. */
export function isTypeOnly(node: ts.Node): boolean {
  return (
    ts.isTypeNode(node) ||
    ts.isInterfaceDeclaration(node) ||
    ts.isTypeAliasDeclaration(node) ||
    ts.isTypeParameterDeclaration(node) ||
    ts.isHeritageClause(node)
  );
}

/** True when a statement list ends in a way that never falls through. */
export function terminates(node: ts.Statement): boolean {
  if (ts.isReturnStatement(node) || ts.isThrowStatement(node)) return true;
  if (ts.isBreakStatement(node) || ts.isContinueStatement(node)) return true;
  if (ts.isBlock(node)) {
    const last = node.statements[node.statements.length - 1];
    return last !== undefined && terminates(last);
  }
  if (ts.isIfStatement(node))
    return (
      node.elseStatement !== undefined &&
      terminates(node.thenStatement) &&
      terminates(node.elseStatement)
    );
  return false;
}
