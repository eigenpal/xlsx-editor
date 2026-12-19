// Bind each listener ordinal of the inventory to the event that it registers. The inventory
// numbers the `.on` and `.addEventListener` calls of a unit in source order, but it does not
// record the event. This reads the event name of each call, in the same order, from the source
// text, so a reordered or replaced listener fails instead of keeping a check that now exercises
// another event. It reads text only and runs nothing.

import ts from 'typescript';
import type { Site } from './sites.ts';

/** The first-argument string literals of the member calls of one top-level unit, in order. */
export function eventsOf(
  text: string,
  unit: string,
  member: 'on' | 'addEventListener'
): string[] | null {
  const file = ts.createSourceFile('unit.ts', text, ts.ScriptTarget.Latest, true);
  let body: ts.Node | null = null;
  for (const statement of file.statements) {
    if (ts.isFunctionDeclaration(statement) && statement.name?.text === unit) body = statement;
    if (ts.isVariableStatement(statement))
      for (const d of statement.declarationList.declarations)
        if (ts.isIdentifier(d.name) && d.name.text === unit) body = d;
  }
  if (body === null) return null;
  const out: string[] = [];
  const visit = (node: ts.Node): void => {
    if (
      ts.isCallExpression(node) &&
      ts.isPropertyAccessExpression(node.expression) &&
      node.expression.name.text === member
    ) {
      const first = node.arguments[0];
      out.push(first !== undefined && ts.isStringLiteralLike(first) ? first.text : '?');
    }
    ts.forEachChild(node, visit);
  };
  visit(body);
  return out;
}

/** Problems, as fixed codes with the site ID, for listener sites whose event moved. */
export function ordinalProblems(
  sites: readonly Site[],
  read: (path: string) => string | undefined
): string[] {
  const problems: string[] = [];
  const cache = new Map<string, string[] | null>();
  for (const site of sites) {
    const l = site.listener;
    if (!l) continue;
    const key = `${l.file}\0${l.unit}\0${l.member}`;
    if (!cache.has(key)) {
      const text = read(l.file);
      cache.set(key, text === undefined ? null : eventsOf(text, l.unit, l.member));
    }
    const events = cache.get(key);
    if (!events) problems.push(`isolation.unit-missing ${site.id}`);
    else if (events[l.ordinal - 1] !== l.event) problems.push(`isolation.event-moved ${site.id}`);
  }
  return problems;
}
