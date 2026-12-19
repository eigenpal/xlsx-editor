/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Static boundaries of the authority module: the license header, no transport or external
// connector, no wall clock, no module-level mutable state, and no import from outside the
// module, so the server writer and the job runner can reuse it as it is. Each rule has a negative
// control on a synthetic source text.

import { describe, expect, test } from 'bun:test';
import { readFileSync, readdirSync } from 'node:fs';
import { join } from 'node:path';

const DIR = join(import.meta.dir, '..');

const HEADER = `/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
`;

const RULES: readonly { readonly name: string; readonly pattern: RegExp }[] = [
  {
    name: 'network call',
    pattern: /\bfetch\s*\(|XMLHttpRequest|WebSocket|EventSource|navigator\./,
  },
  {
    name: 'network module',
    pattern:
      /from\s+['"](node:)?(net|http|https|http2|dgram|dns|tls|child_process|worker_threads)['"]/,
  },
  { name: 'dynamic import', pattern: /\bimport\s*\(|\brequire\s*\(/ },
  { name: 'wall clock', pattern: /\bDate\.now\s*\(|new\s+Date\s*\(|performance\.now\s*\(/ },
  { name: 'module-level mutable binding', pattern: /^(export\s+)?(let|var)\s/m },
  {
    name: 'module-level collection',
    pattern: /^(export\s+)?const\s+\w+\s*(:[^=]+)?=\s*new\s+(Map|Set|WeakMap|Array)\b/m,
  },
  { name: 'global state', pattern: /\bglobalThis\.(?!crypto\.randomUUID\b)/ },
  { name: 'import outside the module', pattern: /from\s+['"](?!\.\/)[^'"]+['"]/ },
];

/** Gives the names of the rules that a source text breaks. */
function violations(source: string): string[] {
  const found = RULES.filter((rule) => rule.pattern.test(source)).map((rule) => rule.name);
  if (!source.startsWith(HEADER)) found.push('license header');
  return found;
}

const files = readdirSync(DIR).filter((name) => name.endsWith('.ts'));

describe('authority module boundaries', () => {
  test('the module has its source files', () => {
    expect(files.sort()).toEqual([
      'authority.ts',
      'confirm.ts',
      'core.ts',
      'declarations.ts',
      'disposal.ts',
      'gate.ts',
      'identity.ts',
      'job-gate.ts',
      'jobs.ts',
      'limits.ts',
      'records.ts',
      'scope.ts',
      'snapshots.ts',
      'types.ts',
    ]);
  });

  test.each(files)('%s keeps every boundary', (name) => {
    expect(violations(readFileSync(join(DIR, name), 'utf8'))).toEqual([]);
  });

  test('every test file carries the license header', () => {
    const testDir = join(DIR, '__tests__');
    for (const name of readdirSync(testDir).filter((n) => n.endsWith('.ts'))) {
      expect(readFileSync(join(testDir, name), 'utf8').startsWith(HEADER)).toBe(true);
    }
  });

  test('negative control: each rule rejects a synthetic breach', () => {
    const breaches: Record<string, string> = {
      'network call': "await fetch('synthetic')",
      'network module': "import { request } from 'node:https';",
      'dynamic import': "const m = await import('./x.ts');",
      'wall clock': 'const t = Date.now();',
      'module-level mutable binding': 'let sessions = 0;',
      'module-level collection': 'const sessions = new Map<string, number>();',
      'global state': 'globalThis.session = 1;',
      'import outside the module': "import { x } from '@xlsx-editor.dev/core';",
    };
    for (const [rule, code] of Object.entries(breaches)) {
      expect(violations(`${HEADER}${code}\n`)).toContain(rule);
    }
    expect(violations('export const x = 1;\n')).toEqual(['license header']);
  });
});
