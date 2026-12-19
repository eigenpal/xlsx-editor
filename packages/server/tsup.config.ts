// The build of `packages/editor-api/tsup.config.ts`, with the same license banner, minification,
// declarations, and external scope. The server entry is for Node.js only: the export map of
// `package.json` refuses the `browser` condition and every runtime without the `node` condition.
import { readFileSync } from 'node:fs';
import { defineConfig } from 'tsup';
import { withDeclarations } from '../../scripts/build-declarations.mjs';

// The license header opens every JS and .d.ts file in dist as a legal comment (`/*!`), which
// minifiers keep.
const banner = `/*!\n${readFileSync(new URL('./license-header.txt', import.meta.url), 'utf8').trim()}\n*/`;

// Minified and without source maps, so the built files do not carry the source. `core` stays
// external and a peer, as in the adapters and in `editor-api`: the engine must resolve to ONE copy.
export default defineConfig(
  withDeclarations(import.meta.url, {
    entry: { index: 'src/index.ts' },
    format: ['esm'],
    platform: 'node',
    clean: true,
    metafile: true,
    sourcemap: false,
    minify: true,
    banner: { js: banner },
    declarations: { banner },
    external: [/^@xlsx-editor\.dev\//],
  })
);
