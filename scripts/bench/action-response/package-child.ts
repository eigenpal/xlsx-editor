// One build of the core package into a temporary folder, in its own process, with the package's
// own build options (`packages/core/tsup.config.ts`), so the build comparison reads the shipped
// code of the current sources and never writes `packages/core/dist`. Argument: the output folder.
// The declarations and the HarfBuzz binary copy are left out: the check reads only scripts.
// With `instrumented` as the second argument, the build keeps the work counters: the control
// that proves the search finds them.

import { join } from 'node:path';
import { build, type Options } from 'tsup';

const [outDir, mode] = process.argv.slice(2);
if (!outDir) throw new Error('package-child: output folder');
const core = join(import.meta.dir, '../../../packages/core');
const config = (await import(join(core, 'tsup.config.ts'))).default as Options;
// The entries are relative to the package folder.
const entry = Object.fromEntries(
  Object.entries(config.entry as Record<string, string>).map(([name, path]) => [
    name,
    join(core, path),
  ])
);
const esbuildOptions: Options['esbuildOptions'] = (options, context) => {
  config.esbuildOptions?.(options, context);
  if (mode === 'instrumented')
    options.define = { ...options.define, __XLSX_SHIPPING__: 'undefined' };
};
await build({
  ...config,
  entry,
  outDir,
  esbuildOptions,
  onSuccess: undefined,
  clean: true,
  silent: true,
  metafile: false,
});
