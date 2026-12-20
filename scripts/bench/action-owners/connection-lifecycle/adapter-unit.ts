// One isolated DOM unit run. Accept only the fixed sites and bounded tokens expected of this
// child. Never pass an exception, a stack or a child's stderr to the evidence parser.
import { spawnSync } from 'node:child_process';
import { join } from 'node:path';
import { SITES, type Trials, type Site } from './common.ts';

const record = (o: unknown): o is Record<string, unknown> =>
  !!o && typeof o === 'object' && !Array.isArray(o);
const token = (s: unknown): s is string =>
  typeof s === 'string' && /^[a-z][a-zA-Z0-9.-]{0,99}$/.test(s);
const own = (o: Record<string, unknown>) =>
  token(o.site) &&
  Object.hasOwn(SITES, o.site) &&
  SITES[o.site as Site].adapters.some((a) => a === o.adapter) &&
  (o.adapter === 'react' || o.adapter === 'vue');
const code = (s: unknown) => typeof s === 'string' && /^v-[a-f0-9]{40}$/.test(s);

export function adapterUnit(): Trials {
  const child = spawnSync(process.execPath, [join(import.meta.dir, 'adapter.ts')], {
    cwd: join(import.meta.dir, '../../../..'),
    timeout: 25000,
    killSignal: 'SIGKILL',
    encoding: 'utf8',
    maxBuffer: 65536,
    stdio: ['ignore', 'pipe', 'ignore'],
  });
  if (child.status !== 0 || child.error) throw new Error('adapter-worker');
  const data: unknown = JSON.parse(child.stdout.trim());
  if (!record(data) || !Array.isArray(data.observations) || !Array.isArray(data.controls))
    throw new Error('adapter-output');
  const { observations, controls } = data;
  for (const o of observations) {
    if (
      !record(o) ||
      !own(o) ||
      !token(o.check) ||
      (o.state !== 'active' && o.state !== 'disposed') ||
      !code(o.expected) ||
      !code(o.actual) ||
      !Array.isArray(o.differences) ||
      !o.differences.every(token)
    )
      throw new Error('adapter-observation');
  }
  for (const c of controls) {
    if (!record(c) || !own(c) || !token(c.fault) || typeof c.detected !== 'boolean')
      throw new Error('adapter-control');
  }
  return { observations, controls };
}
