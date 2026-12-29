import { expect, test } from 'bun:test';
import { execFileSync } from 'node:child_process';
import { copyFile, mkdir, mkdtemp, rm, stat } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { bundleHandler, includeSample } from './bundle.ts';
import { readZip } from '../../packages/ooxml-core/src/zip.ts';

// Start a fresh process for each request. A cached module must not conceal a missing bundle.
function request(cwd: string, environment: string | undefined, expected: number) {
  const env = { ...process.env };
  if (environment === undefined) delete env.VERCEL_ENV;
  else env.VERCEL_ENV = environment;
  return execFileSync(
    'node',
    [
      '--input-type=module',
      '-e',
      `
    import route from './api/calculation.mjs';
    const response = await route.fetch(new Request('https://example.test/api/calculation?quantity=4'));
    if (response.status !== ${expected}) throw new Error('Unexpected status ' + response.status);
    process.stdout.write(new Uint8Array(await response.arrayBuffer()));
  `,
    ],
    { cwd, env }
  );
}

test('the local command and preview deployment alone include the sample', () => {
  expect(includeSample(false, undefined)).toBe(true);
  expect(includeSample(true, 'preview')).toBe(true);
  for (const environment of [undefined, '', 'development', 'production', 'other'])
    expect(includeSample(true, environment)).toBe(false);
});

test('only the preview route with its server bundle returns a workbook', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'calculation-'));
  try {
    const dist = join(dir, 'scripts/server-sample/dist');
    await mkdir(join(dir, 'api'));
    await copyFile(
      new URL('../../api/calculation.mjs', import.meta.url),
      join(dir, 'api/calculation.mjs')
    );
    // Even a missing bundle must not cause the route to load the calculation engine.
    for (const name of [undefined, 'development', 'production'])
      expect(request(dir, name, 404)).toHaveLength(0);
    await bundleHandler(dist, true);
    expect(request(dir, 'production', 404)).toHaveLength(0);
    const zip = readZip(request(dir, 'preview', 200));
    if (!zip.ok) throw new Error('Expected a workbook.');
    const sheet = new TextDecoder().decode(zip.entries.get('/xl/worksheets/sheet1.xml'));
    expect(sheet).toContain('<c r="D4"><f>SUM(D2:D3)</f><v>41</v></c>');
    await bundleHandler(dist, false);
    expect((await stat(join(dist, 'handler.mjs'))).size).toBeLessThan(128);
    expect(request(dir, 'preview', 404)).toHaveLength(0);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
}, 30000);
