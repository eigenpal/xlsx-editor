// The entry of the command work cases (change `workbook-action-performance`, task 4.1), for the
// test file and for a command line. A fixture ID selects a generated workbook and its pins. Each
// pin is exact: `workDiff` reports a counter that is missing, above its pin (excess work) or
// below its pin (work that went away, so the pin must go down after a review). A reduction in
// one counter never cancels an increase in another.

import {
  actionCounterNames,
  type ActionCounter,
  type ActionWork,
} from '../action-cases/harness.ts';
import {
  COMMAND_NAMES,
  COMMAND_ROUTES,
  runCommandCase,
  type CommandCaseOptions,
  type CommandName,
  type CommandWork,
} from './cases.ts';
import { COMMAND_PINS, type CommandPins } from './pins.ts';
import { commandWorkbook, type CommandWorkbookSpec } from './workbooks.ts';

export {
  COMMAND_NAMES,
  COMMAND_ROUTES,
  runCommandCase,
  commandWorkbook,
  type CommandCaseOptions,
  type CommandName,
  type CommandPins,
  type CommandWork,
  type CommandWorkbookSpec,
};

/** The generated workbook of each fixture ID. Each one varies one dimension of the first. */
export const COMMAND_FIXTURES: ReadonlyMap<string, CommandWorkbookSpec> = new Map([
  ['commands.grid.500', { rows: 500 }],
  ['commands.formulas.500', { rows: 500, formulas: true, calcChain: true }],
  ['commands.formulas.2000', { rows: 2000, formulas: true, calcChain: true }],
  ['commands.wrap.500', { rows: 500, formulas: true, calcChain: true, wrapEvery: 50 }],
]);

/**
 * The counters that no command case runs, with the reason. Each other counter must be nonzero in
 * at least one command of the fixtures, so a pinned 0 has an exercised observation point. The
 * layout case of `scripts/bench/action-cases/` exercises the first two.
 */
export const UNEXERCISED_COUNTERS: ReadonlyMap<ActionCounter, string> = new Map([
  ['layoutMergesRead', 'the command workbooks hold no merged range'],
  ['layoutDrawingsRead', 'the command workbooks hold no drawing'],
  // An index that `sheetIndex` made reads its facts, hidden rows and row keys from its row
  // tree. Only another index object reads cells or rows for them: the negative controls, and
  // the tests `sheet-index-delta.test.ts` (`store/workbook/__tests__/`) and
  // `sheet-facts-delta.test.ts` (`editor/__tests__/`), exercise these.
  ['sheetFactsVisits', 'only an index object that sheetIndex did not make reads cells'],
  ['hiddenLinesRows', 'only an index object that sheetIndex did not make reads rows'],
  ['hiddenLinesCols', 'no command reads the hidden lines of a sheet with x:cols'],
  ['sortedKeysBuilds', 'only an index object that sheetIndex did not make sorts keys'],
  ['sortedKeysEntries', 'only an index object that sheetIndex did not make sorts keys'],
  ['sheetIndexFallbacks', 'every recorded command derives its index'],
  ['sheetIndexOrderCopies', 'no command reads SheetIndex.order'],
  ['sheetIndexOrderEntries', 'no command reads SheetIndex.order'],
  // A block list copies blocks only when an edit changes a row that holds a formula master or a
  // cell that refuses a clear. `row-item-list.test.ts` (`store/__tests__/`) exercises them.
  ['rowItemListCopies', 'no recorded command edits a row that holds a listed cell'],
  ['rowItemReferencesCopied', 'no recorded command edits a row that holds a listed cell'],
  ['rowItemsCopied', 'no recorded command edits a row that holds a listed cell'],
  // A row delta that the touched part check cannot prove needs an edit that writes a row out
  // of place. No command writes one; `incremental-row-checks.test.ts` (`store/__tests__/`)
  // exercises it with a delta built by hand.
  ['touchedDeltaUnproven', 'every recorded command writes rows in place'],
  // A derived row axis copies a block only when an edit changes the size of a row: a wrapped
  // text that gains or loses a line, or a larger font. Every recorded command keeps the size of
  // the rows that it edits. `row-axis-delta.test.ts` (`layout/__tests__/`) exercises them.
  ['rowAxisBlocksCopied', 'no recorded command changes the size of an edited row'],
  ['rowAxisSegmentsCopied', 'no recorded command changes the size of an edited row'],
  ['rowAxisReferencesCopied', 'no recorded command changes the size of an edited row'],
  // The history drops entries only past 200 entries or its byte limit. A recorded sequence is
  // short and small; `history-retention.test.ts` (`store/__tests__/`) exercises the drops.
  ['historyEvictions', 'no recorded sequence passes a history limit'],
]);

/** The spec and pins of a fixture ID. Throws for an unknown ID. */
export function commandFixture(id: string): { spec: CommandWorkbookSpec; pins: CommandPins } {
  const spec = COMMAND_FIXTURES.get(id);
  const pins = COMMAND_PINS[id];
  if (!spec || !pins) throw new Error('Unknown command fixture.');
  return { spec, pins };
}

/** One command case of a fixture: a stable ID, its route, the proven outcome and its pin. */
export interface CommandCase {
  readonly id: string;
  readonly command: CommandName;
  readonly caller: string;
  readonly outcome: string;
  readonly pin: Partial<ActionWork>;
}

/** The command cases of a fixture, in the order of the sequence. */
export function commandCases(id: string): CommandCase[] {
  const { pins } = commandFixture(id);
  return COMMAND_NAMES.map((command) => {
    const [caller, outcome] = COMMAND_ROUTES[command];
    return { id: `${id}.${command}`, command, caller, outcome, pin: pins[command] ?? {} };
  });
}

/**
 * Each difference between the work of one command and its exact pin, as text. A counter that a
 * pin leaves out must be 0. Empty when the work matches. `missing` is a counter that the report
 * lacks or that is not a count, `excess` is work above the pin, and `below` is work under it.
 */
export function workDiff(
  pin: Partial<ActionWork>,
  actual: Partial<Record<string, number>>
): string[] {
  const out: string[] = [];
  for (const name of actionCounterNames()) {
    const want = pin[name] ?? 0;
    const got = actual[name];
    if (typeof got !== 'number' || !Number.isInteger(got) || got < 0)
      out.push(`${name}: missing or not a count`);
    else if (got > want) out.push(`${name}: excess ${got} > ${want}`);
    else if (got < want) out.push(`${name}: below ${got} < ${want}`);
  }
  for (const name of Object.keys(actual))
    if (!(actionCounterNames() as readonly string[]).includes(name))
      out.push(`${name}: not a known counter`);
  return out;
}

/** Each difference between the work of a run and the pins of its fixture, by command. */
export function commandDiff(work: CommandWork, pins: CommandPins): string[] {
  const out: string[] = [];
  for (const command of COMMAND_NAMES) {
    const got = work[command];
    if (!got) out.push(`${command}: not run`);
    else for (const line of workDiff(pins[command] ?? {}, got)) out.push(`${command}.${line}`);
  }
  return out;
}

/**
 * Runs the sequence of a fixture, with its result checks, and compares the work with the pins.
 * A failed result check throws. `failures` is empty when every command did its pinned work.
 */
export async function checkCommandFixture(
  id: string,
  options?: CommandCaseOptions
): Promise<{ work: CommandWork; failures: string[] }> {
  const { spec, pins } = commandFixture(id);
  const work = await runCommandCase(spec, options);
  return { work, failures: commandDiff(work, pins) };
}

/** The counters that are nonzero in at least one command of `runs`. */
export function exercisedCounters(runs: readonly CommandWork[]): Set<ActionCounter> {
  const out = new Set<ActionCounter>();
  for (const work of runs)
    for (const action of Object.values(work))
      for (const name of actionCounterNames()) if (action && action[name] > 0) out.add(name);
  return out;
}
