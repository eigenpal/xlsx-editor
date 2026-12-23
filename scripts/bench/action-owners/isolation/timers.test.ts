// Run the payload checks with unrelated timers and timers that an action leaves open.

import { describe, expect, test } from 'bun:test';
import { join } from 'node:path';
import { runHarness } from './index.ts';
import { CHECKS } from './sites.ts';
import { HARNESS_DIRS, readScope, type ScopeSource } from './source.ts';

const ROOT = join(import.meta.dir, '../../../..');

describe('the timer probe of the payload checks', () => {
  const PAYLOAD = 'packages/server/src/isolation/test-payload.ts';
  const replaced = (scope: ScopeSource, path: string, text: string): ScopeSource => ({
    files: { ...scope.files, [path]: text },
    digest: scope.digest,
  });
  const edited = (text: string, from: string, to: string): string => {
    expect(text).toContain(from);
    return text.replaceAll(from, to);
  };
  // Only the payload checks, while timers of no subject expire about every millisecond and start
  // every millisecond. A count of all timers of the process changes in both directions here.
  const ENTRY = `
    import { Sink } from './common.ts';
    import { payloadListeners } from './isolation.ts';
    for (let i = 1; i <= 3000; i++) setTimeout(() => {}, i);
    setInterval(() => setTimeout(() => {}, 10_000), 1);
    const sink = new Sink();
    await payloadListeners(sink);
    for (const row of sink.rows) console.log(JSON.stringify(row));
    process.stdout.write(JSON.stringify({ end: sink.rows.length }) + '\\n', () => process.exit(0));
  `;
  const payloadRows = async (edit: (text: string) => string = (text) => text) => {
    const source = readScope(ROOT);
    const run = await runHarness(
      [],
      replaced(source, PAYLOAD, edit(source.files[PAYLOAD]!)),
      replaced(readScope(ROOT, HARNESS_DIRS), `${HARNESS_DIRS[0]}/main.ts`, ENTRY)
    );
    expect(run.errors).toEqual([]);
    return new Map(run.rows.map((r) => [r.check, r.actual]));
  };
  const failed = (rows: Map<string, string>) =>
    CHECKS.filter((c) => c.check.startsWith('isolation.payload.'))
      .filter((c) => rows.get(c.check) !== c.expected)
      .map((c) => `${c.check} ${rows.get(c.check)}`);

  test('timers of other work do not change a result', async () => {
    expect(failed(await payloadRows())).toEqual([]);
  }, 60_000);

  test('a missed clear fails both waits', async () => {
    const rows = await payloadRows((text) => edited(text, 'clearTimeout(t);', ''));
    expect(failed(rows)).toEqual([
      'isolation.payload.await-cancel.disposed timers1.again0',
      'isolation.payload.wait-for-abort.disposed timers1.again0',
    ]);
  }, 60_000);

  test('a timer that a later step or the abort starts fails, also after it ran', async () => {
    const wait = 'await new Promise<void>((resolve) => {\n      if (control.signal.aborted)';
    const later = await payloadRows((text) =>
      edited(text, wait, `await null;\n    setTimeout(() => {}, 60_000);\n    ${wait}`)
    );
    const abort = "control.signal.addEventListener('abort', () => resolve());";
    const ran = await payloadRows((text) =>
      edited(text, abort, abort.replace('resolve()', '(setTimeout(() => {}, 1), resolve())'))
    );
    for (const rows of [later, ran])
      expect(rows.get('isolation.payload.resident.disposed')).toBe('timers1.again0');
  }, 60_000);
});
