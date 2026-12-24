// The formula command probe, run in its own process because it registers a global DOM and loads
// patched sources: `bun probe.ts core|react|vue source|faults`. For each check of the runtime
// (`cases.ts`) it mounts the real engine or the real adapter over the generated workbook, runs the
// body of the check, and reads the outcome. It opens no port.
//
// `source` runs the sources as they are. `faults` loads the same sources with the switches of
// `faults.ts`: it runs each check with every switch off, and again with each fault of the check.
//
// It prints one JSON line of observations. It prints no workbook text other than the fixed values
// of the generated workbook, and no path. Any failure prints the code `probe-failed` only.

import { GlobalRegistrator } from '@happy-dom/global-registrator';
import type { Runtime } from '../submenu/subjects.ts';
import { ordered } from '../toolbar-focus/cases.ts';
import { checksOf, type FormulaCheck } from './cases.ts';
import { faultPlugin, setFault, type Fault } from './faults.ts';
import { RUNTIMES } from './subjects.ts';

if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

const DEBUG = process.env.FORMULA_COMMANDS_PROBE_DEBUG;

async function runBody(check: FormulaCheck, fault: Fault | null): Promise<unknown> {
  // The engine and the adapters load after the DOM and the faults are there.
  if (check.runtime === 'core') {
    const { runCoreBody } = await import('./core-bodies.ts');
    return runCoreBody(check.body, check.arg ?? '');
  }
  const { mount } = await import('./mount.ts');
  const { runHostBody, settle } = await import('./host-bodies.ts');
  const m = await mount(check.runtime);
  try {
    const ready = () =>
      m.editor()?.snapshot().status === 'ready' &&
      document.querySelector('.xlsx-row-heads [data-row="3"]') !== null &&
      document.querySelector('[role="tab"]') !== null;
    for (let i = 0; i < 2000 && !ready(); i += 1) await Bun.sleep(5);
    if (!ready()) return undefined;
    await settle();
    return await runHostBody(m.editor()!, check, fault);
  } finally {
    m.unmount();
    await settle();
    document.body.replaceChildren();
  }
}

/** Run one check in a fresh editor. A check that throws observes nothing. */
async function runCheck(check: FormulaCheck, fault: Fault | null): Promise<unknown> {
  setFault(fault);
  try {
    const seen = ordered(await runBody(check, fault));
    if (DEBUG) console.error(check.check, fault, JSON.stringify(seen));
    return seen;
  } catch (error) {
    if (DEBUG) console.error(check.check, fault, error);
    return undefined;
  } finally {
    setFault(null);
  }
}

async function main(host: string | undefined, run: string | undefined) {
  const runtime = RUNTIMES.find((r): r is Runtime => r === host);
  if (!runtime || (run !== 'source' && run !== 'faults')) throw new Error('unknown run');
  const patched = run === 'faults' ? faultPlugin(runtime) : null;
  if (patched) Bun.plugin(patched.plugin);
  const observed: Record<string, unknown> = {};
  const faults: Record<string, Record<string, unknown>> = {};
  for (const check of checksOf(runtime)) {
    observed[check.check] = await runCheck(check, null);
    if (!patched) continue;
    const own: Record<string, unknown> = {};
    for (const fault of check.faults) own[fault] = await runCheck(check, fault);
    faults[check.check] = own;
  }
  if (patched && !patched.loaded()) throw new Error('the faults did not load');
  return { schema: 1, host: runtime, run, observed, faults };
}

if (import.meta.main) {
  let line: string;
  try {
    line = JSON.stringify(await main(process.argv[2], process.argv[3]));
  } catch (error) {
    if (DEBUG) console.error(error);
    line = JSON.stringify({ schema: 1, error: 'probe-failed' });
  }
  // The process ends here: an adapter may still hold scheduled work for the global DOM.
  await new Promise((done) => process.stdout.write(line + '\n', () => done(null)));
  process.exit(0);
}
