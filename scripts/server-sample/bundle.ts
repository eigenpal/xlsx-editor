import { readFile } from 'node:fs/promises';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';

const path = (name: string) => fileURLToPath(new URL(name, import.meta.url));

export function includeSample(deployment: boolean, environment: string | undefined): boolean {
  return !deployment || environment === 'preview';
}

// Keep the calculation engine outside the static files. Replace any earlier bundle in other
// deployments so that the route resolves but cannot calculate, even with a changed environment.
export async function bundleHandler(outdir: string, enabled: boolean): Promise<void> {
  if (!enabled) {
    await Bun.write(
      join(outdir, 'handler.mjs'),
      'export const sample = () => new Response(null, { status: 404 });\n'
    );
    return;
  }
  const header = await readFile(path('../../packages/server/license-header.txt'), 'utf8');
  const result = await Bun.build({
    entrypoints: [path('handler.ts')],
    target: 'node',
    format: 'esm',
    outdir,
    naming: '[name].mjs',
    banner: '/*!\n' + header + '*/',
  });
  if (!result.success) throw new AggregateError(result.logs, 'Cannot build the sample server.');
}
