// The formula draft probe, run in its own process because it registers a global DOM:
// `bun probe.ts react|vue`. For each check of the host (`cases.ts`) it mounts the real adapter
// over the generated workbook, sends the events of the check to the formula bar, the grid or the
// function list (`bodies.ts`), and reads the outcome. Then each fault of the check runs it again.
//
// `bun probe.ts react|vue cut` runs only the cuts of the key guards. It loads the two handlers with
// their cuts in memory (`cuts.ts`), each off until its check turns it on. A check that does not give
// its answer with every cut off gets no fault, so the owner reports the cut as undetected.
//
// It prints one JSON line of observations: short draft texts of the generated workbook, offsets,
// counts and states. It prints no path. Any failure prints the code `probe-failed` only.

import { GlobalRegistrator } from '@happy-dom/global-registrator';
import type { Mounted } from './mount.ts';

if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

const { cutPlugin, setCut } = await import('./cuts.ts');
const cuts = process.argv[3] === 'cut' ? cutPlugin() : null;
if (cuts) Bun.plugin(cuts.plugin);

// The engine and the adapters load after the DOM is there.
const { hostChecks } = await import('./cases.ts');
const { BODIES, createRig, named, settle } = await import('./bodies.ts');
const { OFFER_BODIES } = await import('./offer-bodies.ts');
const { installPage } = await import('./page.ts');
const { mount } = await import('./mount.ts');
type Check = ReturnType<typeof hostChecks>[number];
type Fault = Check['faults'][number];

const { RANGE_BODIES } = await import('./range-bodies.ts');
const ALL_BODIES: typeof BODIES = { ...BODIES, ...OFFER_BODIES, ...RANGE_BODIES };

/** The mode that the check mounts: the function list and the offer each need an edit first. */
const modeOf = (check: Check, fault: Fault | null) =>
  check.state === 'read-only' && fault !== 'swap' && !/^(?:row|offer|column)\./.test(check.body)
    ? 'view'
    : 'edit';

/** Run one check in a fresh editor. A failed setup observes nothing. */
async function runCheck(check: Check, fault: Fault | null): Promise<unknown> {
  const page = installPage(fault, check.watched);
  let mounted: Mounted | null = null;
  try {
    const m = await mount(check.runtime as 'react' | 'vue', modeOf(check, fault));
    mounted = m;
    const ready = () =>
      m.editor()?.snapshot().status === 'ready' &&
      m.container.querySelector('textarea.xlsx-cell-content') !== null &&
      m.container.querySelector('.xlsx-row-heads [data-row="6"]') !== null;
    for (let i = 0; i < 4000 && !ready(); i += 1) await Bun.sleep(5);
    if (!ready()) return undefined;
    await settle();
    return named(check, await ALL_BODIES[check.body]!(createRig(m, page, check, fault)));
  } catch (error) {
    if (process.env.FORMULA_DRAFT_PROBE_DEBUG) console.error(check.check, fault, error);
    return undefined;
  } finally {
    mounted?.unmount();
    await settle();
    page.restore();
    document.body.replaceChildren();
  }
}

/** Run each check with a cut, first with the cut off and then with it. */
async function runCuts(host: 'react' | 'vue') {
  const faults: Record<string, Record<string, unknown>> = {};
  for (const check of hostChecks(host)) {
    if (!check.cut) continue;
    if (!Bun.deepEquals(await runCheck(check, null), check.expected)) continue;
    setCut(check.cut);
    try {
      faults[check.check] = { cut: await runCheck(check, 'cut') };
    } finally {
      setCut(null);
    }
  }
  if (!cuts?.loaded()) throw new Error('a cut did not load');
  return { schema: 1, host, observed: {}, faults };
}

async function main(host: string | undefined, part: string | undefined) {
  if (host !== 'react' && host !== 'vue') throw new Error('unknown host');
  if (part === 'cut') return runCuts(host);
  if (part !== undefined) throw new Error('unknown part');
  const observed: Record<string, unknown> = {};
  const faults: Record<string, Record<string, unknown>> = {};
  for (const check of hostChecks(host)) {
    observed[check.check] = await runCheck(check, null);
    const own: Record<string, unknown> = {};
    for (const fault of check.faults)
      if (fault !== 'cut') own[fault] = await runCheck(check, fault);
    faults[check.check] = own;
  }
  return { schema: 1, host, observed, faults };
}

if (import.meta.main) {
  let line: string;
  try {
    line = JSON.stringify(await main(process.argv[2], process.argv[3]));
  } catch (error) {
    if (process.env.FORMULA_DRAFT_PROBE_DEBUG) console.error(error);
    line = JSON.stringify({ schema: 1, error: 'probe-failed' });
  }
  // The process ends here: an adapter may still hold scheduled work for the global DOM.
  await new Promise((done) => process.stdout.write(line + '\n', () => done(null)));
  process.exit(0);
}
