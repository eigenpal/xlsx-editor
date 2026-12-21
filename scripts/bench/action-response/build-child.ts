// One demo build in its own process, so the build tool's memory returns to the system when it
// ends (`builds.ts`, `buildDemo`). Arguments: the adapter, the profile and the output folder.

import { ADAPTERS, PROFILES, type AdapterName, type BuildProfile } from './names.ts';
import { buildInProcess } from './builds.ts';

const [adapter, profile, outDir] = process.argv.slice(2);
if (
  !ADAPTERS.includes(adapter as AdapterName) ||
  !PROFILES.includes(profile as BuildProfile) ||
  !outDir
)
  throw new Error('build-child: adapter, profile and output folder');
await buildInProcess(adapter as AdapterName, profile as BuildProfile, outDir);
