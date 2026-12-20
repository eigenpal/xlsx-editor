// Match a review to a literal test declaration and to this run of the test.
// A commented title, a conditional suite or another test with a similar name
// must never supply a pass. Only the CLI runs tests, outside the server.
import { spawnSync } from 'node:child_process';
import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import ts from 'typescript';
import { readXmlBounded } from '../../packages/ooxml-core/src/xml-reader';
import type { EvidenceRecord } from '../../packages/server/src/function-register/types';
import { REPO } from './parse';

export function titles(file: string, text: string): ReadonlyMap<string, number> {
  const source = ts.createSourceFile(file, text, ts.ScriptTarget.Latest);
  const counts = new Map<string, number>();
  function visit(block: ts.SourceFile | ts.Block) {
    for (const stmt of block.statements) {
      if (!ts.isExpressionStatement(stmt) || !ts.isCallExpression(stmt.expression)) continue;
      const call = stmt.expression;
      const [name, fn] = call.arguments;
      if (!ts.isIdentifier(call.expression) || !name || !ts.isStringLiteralLike(name) || !fn)
        continue;
      if (call.expression.text === 'test') counts.set(name.text, (counts.get(name.text) ?? 0) + 1);
      if (
        call.expression.text === 'describe' &&
        (ts.isFunctionExpression(fn) || ts.isArrowFunction(fn)) &&
        ts.isBlock(fn.body)
      )
        visit(fn.body);
    }
  }
  visit(source);
  return counts;
}
const identity = (file: string, title: string) => JSON.stringify([file, title]);

export function resultProblems(records: readonly EvidenceRecord[], xml: string): string[] {
  const parsed = readXmlBounded(xml, { maxBytes: 16 * 1024 * 1024, maxElements: 100000 });
  if (!parsed.ok) return ['cannot read the test results'];
  const pending = [...parsed.nodes];
  const passed = new Map<string, boolean>();
  while (pending.length) {
    const node = pending.pop()!;
    if (node.type !== 'element') continue;
    if (node.name === 'testsuites' || node.name === 'testsuite') {
      for (const child of node.children) pending.push(child);
    } else if (node.name === 'testcase') {
      const { file, name, assertions } = node.attributes;
      if (!file || !name) continue;
      const key = identity(file, name);
      passed.set(
        key,
        !passed.has(key) &&
          Number(assertions) > 0 &&
          node.children.every((c) => c.type === 'text' && !c.value.trim())
      );
    }
  }
  const problems: string[] = [];
  for (const { test, result, name } of records)
    if (result === 'pass' && !passed.get(identity(test.file, test.title)))
      problems.push(`${name}: no unique passing result for "${test.title}" in ${test.file}`);
  return problems;
}

export function observe(records: readonly EvidenceRecord[]): string[] {
  const files = [...new Set(records.filter((r) => r.result === 'pass').map((r) => r.test.file))];
  if (!files.length) return [];
  const dir = mkdtempSync(join(tmpdir(), 'function-cases-'));
  const output = join(dir, 'results.xml');
  try {
    const child = spawnSync(
      process.execPath,
      ['test', '--reporter', 'junit', '--reporter-outfile', output, ...files.map((f) => './' + f)],
      {
        cwd: REPO,
        encoding: 'utf8',
        timeout: 120_000,
        maxBuffer: 8 * 1024 * 1024,
      }
    );
    if (child.status !== 0)
      return [`test run failed: ${child.error?.message ?? child.stderr.slice(-1200)}`];
    return resultProblems(records, readFileSync(output, 'utf8'));
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}
