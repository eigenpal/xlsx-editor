import { createActionCollector } from '../action/collector.ts';
import { runCommandCase, COMMAND_FIXTURES } from '../action-commands/index.ts';
import { observe, stateOf } from './observe.ts';
import { checkReport } from '../action/reconcile.ts';
import type { ActionReport, Instrumentation } from '../action/schema.ts';
import { runActionCase } from '../action-cases/cases.ts';
import type { ActionWork, StepObserver } from '../action-cases/harness.ts';
import { actionId, commandId, type Case } from './catalog.ts';
import { exerciseReaders } from './listeners.ts';
import { runInput } from './scenarios.ts';

export interface Selection {
  fixture: string;
  samples: number;
  warmup: number;
  seed: number;
  instrumentation: Instrumentation;
  revision: string;
  cases: readonly Case[];
}

// A case ends only after the caller has checked its output. The work record holds the
// production counter delta. It never uses the pin when a recorder fails.
// The fixture digest binds the bytes and the scenarios (`scenarios.ts`). The cases dispatch the
// same frozen scenarios, so a changed input always changes the digest.
export async function collect(options: Selection): Promise<ActionReport> {
  const { fixture, seed, samples, warmup, revision, instrumentation, cases } = options;
  const { bytes, spec, digest, scenarios } = runInput(fixture, seed);
  const digested = <T>(scenario: T | undefined): T => {
    if (!scenario) throw new Error('A selected case has no digested scenario.');
    return scenario;
  };
  const selected = new Map(cases.map((row) => [row.id, row]));
  const successes = new Map<string, number>();
  const collector = createActionCollector({
    run: {
      revision,
      fixture: { id: fixture, digest },
      seed,
      samples,
      warmup,
      viewport: { width: 1400, height: 800 },
      instrumentation,
      profile: 'happy-dom',
      capabilities: [],
    },
  });
  const callers = new Map(cases.map((row) => [row.id, new Set<string>()]));
  let current: ReturnType<typeof observe> | undefined;
  const trace: StepObserver = (step) => current?.step(step);
  let warm = false;
  function start(id: string) {
    const row = selected.get(id);
    if (warm || !row) return;
    if (current) throw new Error('Overlapping actions.');
    current = observe(collector, row, instrumentation === 'events', callers.get(id)!);
  }
  function finish(
    id: string,
    work: ActionWork,
    ok = true,
    host?: { reads: number; notifications: number }
  ) {
    if (warm || !selected.has(id)) return;
    if (!current || current.id !== id) throw new Error('Unpaired action.');
    current.finish(ok, work, host);
    if (ok) successes.set(id, (successes.get(id) ?? 0) + 1);
    current = undefined;
  }

  try {
    try {
      for (let i = 0; i < samples + warmup; i++) {
        warm = i < warmup;
        const commands = COMMAND_FIXTURES.get(fixture);
        if (commands)
          await runCommandCase(
            commands,
            {
              trace,
              observer: (name, phase, work) => {
                const id = commandId(name);
                if (phase === 'start') start(id);
                else if (work) finish(id, work);
                else throw new Error('Missing command counters.');
              },
            },
            digested(scenarios.commands)
          );
        else if (cases.some((row) => !row.listener))
          await runActionCase(
            spec,
            (name, step, work) => {
              const id = actionId(name);
              if (step === 'start') start(id);
              else if (work) finish(id, work);
              else throw new Error('Missing action counters.');
            },
            trace,
            digested(scenarios.actions)
          );
        if (cases.some((row) => row.listener))
          await exerciseReaders(
            bytes,
            seed,
            start,
            (id, result) => {
              finish(id, result.work, result.ok, result);
            },
            trace,
            digested(scenarios.readers)
          );
      }
    } catch {
      const open = current as ReturnType<typeof observe> | undefined;
      open?.finish(false);
      collector.gap('failed-setup');
    }
    for (const row of cases) {
      const verified = successes.get(row.id) === samples;
      collector.addCase({
        case: row.id,
        route: row.caller,
        callers: [...callers.get(row.id)!],
        checks: [row.id + '.result'],
        adapter: 'core',
        state: stateOf(row),
        variant: fixture,
        expected: row.outcome,
        actual: verified ? row.outcome : null,
        complete: verified,
      });
    }
    const report = collector.report();
    const check = checkReport(report);
    if (!check.ok)
      throw new Error('Action report failed validation: ' + check.errors.slice(0, 2).join(', '));
    return report;
  } finally {
    collector.dispose();
  }
}
