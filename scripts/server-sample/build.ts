import { fileURLToPath } from 'node:url';
import { build } from 'vite';
import { bundleHandler, includeSample } from './bundle.ts';

const path = (name: string) => fileURLToPath(new URL(name, import.meta.url));

// The static demo build starts with a clean output directory. Only the local command and a
// preview deployment add the page and the handler that it needs.
const enabled = includeSample(process.argv.includes('--deployment'), process.env.VERCEL_ENV);
await bundleHandler(path('dist'), enabled);
if (enabled) await build({ configFile: path('page/vite.config.ts') });
