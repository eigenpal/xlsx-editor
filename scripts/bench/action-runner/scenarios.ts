// The input identity of one run (diagnostics.md, record "Run": fixture ID and digest). The digest
// covers the generated workbook bytes and the resolved scenarios of the fixture: every input that
// the cases dispatch, setup included. The runner gives the same frozen scenarios to the cases, so
// the digest and the execution cannot disagree. A changed value, target or setup step changes the
// digest, and a comparison then reports a changed input, never a faster case.
//
// The digest depends on the fixture and the seed only, never on the selected cases, so a base
// with other cases still compares the cases that it shares.
import { createHash } from 'node:crypto';
import { commandScenario } from '../action-commands/cases.ts';
import { COMMAND_FIXTURES } from '../action-commands/index.ts';
import { actionScenario } from '../action-cases/cases.ts';
import { scenarioDigest, type Scenario } from '../action-cases/scenario.ts';
import { catalog, input } from './catalog.ts';
import { readerScenario } from './listeners.ts';

export interface FixtureScenarios {
  readonly commands?: Scenario;
  readonly actions?: Scenario;
  readonly readers?: Scenario;
}

/** The scenarios that the runner can execute on `fixture` with `seed`. */
export function fixtureScenarios(fixture: string, seed: number): FixtureScenarios {
  const commands = COMMAND_FIXTURES.get(fixture);
  if (commands) return { commands: commandScenario(commands) };
  const { spec } = input(fixture);
  const rows = catalog(fixture);
  return {
    actions: rows.some((row) => !row.listener) ? actionScenario(spec) : undefined,
    readers: rows.some((row) => row.listener) ? readerScenario(seed) : undefined,
  };
}

/** The run digest: the SHA-256 of the fixture ID, the byte digest and the scenario digest. */
export function runInputDigest(fixture: string, bytesDigest: string, scenarios: FixtureScenarios) {
  const list = [scenarios.commands, scenarios.actions, scenarios.readers].filter(
    (s): s is Scenario => s !== undefined
  );
  const body = JSON.stringify(['action-input', 1, fixture, bytesDigest, scenarioDigest(list)]);
  return createHash('sha256').update(body).digest('hex');
}

/** The bytes, spec, scenarios and run digest of `fixture` with `seed`. */
export function runInput(fixture: string, seed: number) {
  const { bytes, spec, digest: bytesDigest } = input(fixture);
  const scenarios = fixtureScenarios(fixture, seed);
  return { bytes, spec, scenarios, digest: runInputDigest(fixture, bytesDigest, scenarios) };
}
