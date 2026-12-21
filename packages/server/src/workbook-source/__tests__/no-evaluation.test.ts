/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// No evaluation on open (spec "Open with or without a connection"; design section 2, item 1):
// the evidence is the module graph itself. Every module that an open, a capture, a read, or the
// calculation source loads is listed by following the value imports of the source files, and
// none of them is the parser, the evaluator, the graph, or a function family.
import { describe, expect, test } from 'bun:test';
import { existsSync, readFileSync } from 'node:fs';
import { dirname, join, relative, resolve } from 'node:path';
import { scanImports } from '../../../../core/src/__tests__/import-scan.ts';

const SRC = join(import.meta.dir, '../..');

/** The server modules that `entry` loads, by path from `src`, following value imports. */
function closure(entry: string): Set<string> {
  const seen = new Set<string>();
  const visit = (file: string) => {
    const name = relative(SRC, file);
    if (seen.has(name)) return;
    seen.add(name);
    for (const found of scanImports(file, readFileSync(file, 'utf8'))) {
      if (found.typeOnly || !found.specifier?.startsWith('.')) continue;
      const target = resolve(dirname(file), found.specifier);
      const path = target.endsWith('.ts') ? target : `${target}.ts`;
      visit(existsSync(path) ? path : join(target, 'index.ts'));
    }
  };
  visit(join(SRC, entry));
  return seen;
}

/** A module that can evaluate, or parse, a formula. */
const evaluates = (name: string) =>
  /^formula\/parser\.ts$|^formula-engine\/(evaluate|run|graph|graph-areas|range-reads|names)\.ts$|^formula-engine\/functions\//.test(
    name
  );

describe('the modules of open, read, and the calculation source', () => {
  for (const entry of [
    'supervisor/payload-workbook.ts',
    'workbook-access/supervised-reads.ts',
    'workbook-source/snapshot.ts',
    'workbook-source/read-pages.ts',
    'workbook-source/sheet-reader.ts',
    'workbook-source/proven-source.ts',
  ])
    test(`${entry} loads no evaluator`, () => {
      const loaded = [...closure(entry)];
      expect(loaded.filter(evaluates)).toEqual([]);
      expect(loaded).toContain(entry);
    });

  test('the check finds an evaluator where one is loaded (control)', () => {
    const loaded = [...closure('formula-engine/run.ts')];
    expect(loaded.filter(evaluates)).toEqual(
      expect.arrayContaining(['formula-engine/evaluate.ts', 'formula-engine/graph.ts'])
    );
  });
});
