// The arguments of the response checks. Pure: a test can check every refusal with no browser.
// An unknown flag, a value out of range, an empty selection or an unsupported combination stops
// the run before any work (diagnostics.md, "Diagnostic commands").

import { accessSync, constants, realpathSync, statSync } from 'node:fs';
import { sep } from 'node:path';
import { names, positive, readFlags, UsageError } from '../args.ts';
import { CASE_IDS } from './cases.ts';
import { LARGE_LIMITS } from './fixture.ts';
import { ADAPTERS, PROFILES, type AdapterName, type BuildProfile } from './names.ts';
import { MAX_RUNS, MAX_SAMPLES, plannedRunCount } from './plan.ts';

export const USAGE = `Usage: bun scripts/bench/action-response/run.ts <command> [options]

Commands:
  response   Controlled response cases: first correct frame, next input and overlap
             (task 5.5). Each case passes only on a correct painted frame.
  builds     Production and instrumented builds: script bytes, lazy chunks, work
             counter names, startup, memory, large workbook cleanup and failed
             set-up cleanup (task 5.7).

Options of both commands:
  --adapters <list>    react, vue (default: both)
  --port <n>           first of 4 local ports (default: 5290); never 5180 to 5182
  --json               print one versioned report on stdout, notes on stderr

Options of response:
  --profiles <list>    production, instrumented (default: both)
  --cases <list>       ${CASE_IDS.join(', ')} (default: all)
  --samples <n>        runs of each case in each adapter and profile, 1 to ${MAX_SAMPLES}
                       (default: 1). A run plan over ${MAX_RUNS} runs is refused before
                       any work: 100 samples fit one case, adapter and profile.
  --self-test          inject each fault and require its own failure code; needs
                       input.suffix, the production profile, and edit.overlap
                       with the instrumented profile
  --enforce-timing     enforced mode: a first correct frame at or over 200 ms fails
                       the run. Without it, timing is advisory: a breach is a
                       warning, and correctness, faults and cleanup still fail.
  --evidence <dir>     write the first correct frame of each input as PNG to an
                       existing, writable folder under local/

Each percentile needs equivalent samples: one input of one case in one adapter and
profile. p95 needs 20 of them and p99 100.

Options of builds:
  --large-rows <n>     rows of the large workbook, 1 to ${LARGE_LIMITS.rows} (default: 20000)
  --cycles <n>         large workbook open and release cycles, 1 to 10 (default: 3)

Exit status: 0 when every required check passes, 1 on a gap, an incorrect frame,
a missed fault, a cleanup failure or an invalid report, 2 on a usage error.`;

export interface ResponseArgs {
  readonly command: 'response';
  readonly adapters: readonly AdapterName[];
  readonly profiles: readonly BuildProfile[];
  readonly cases: readonly string[];
  readonly samples: number;
  readonly selfTest: boolean;
  readonly enforceTiming: boolean;
  readonly port: number;
  readonly json: boolean;
  readonly evidence: string | null;
}

export interface BuildsArgs {
  readonly command: 'builds';
  readonly adapters: readonly AdapterName[];
  readonly port: number;
  readonly json: boolean;
  readonly largeRows: number;
  readonly cycles: number;
}

export type Args = ResponseArgs | BuildsArgs;

const RESERVED = [5180, 5181, 5182];

function bounded(
  flags: Map<string, string | true>,
  flag: string,
  fallback: number,
  max: number
): number {
  const n = positive(flags, flag, fallback);
  if (n > max) throw new UsageError(`${flag} takes at most ${max}`);
  return n;
}

function port(flags: Map<string, string | true>): number {
  const p = bounded(flags, '--port', 5290, 65_531);
  if (p < 1024) throw new UsageError('--port takes 1024 or more');
  // The four ports of a run: one for each adapter and profile.
  if (RESERVED.some((r) => r >= p && r < p + 4))
    throw new UsageError('--port: the ports 5180 to 5182 stay for the demo servers');
  return p;
}

function evidence(flags: Map<string, string | true>, root: string): string | null {
  const value = flags.get('--evidence');
  if (typeof value !== 'string') return null;
  // Only a folder under the ignored local/ folder: frames stay out of public work.
  const normalized = value.replace(/\/+$/, '');
  const refuse = () =>
    new UsageError(
      '--evidence takes an existing, writable folder under local/, as a path from the repository root'
    );
  if (!/^local\/[A-Za-z0-9._/-]+$/.test(normalized) || normalized.split('/').includes('..'))
    throw refuse();
  // The real path, links resolved, must stay under the real local/ folder.
  let real: string;
  let local: string;
  try {
    real = realpathSync(`${root}/${normalized}`);
    local = realpathSync(`${root}/local`);
    if (!statSync(real).isDirectory()) throw refuse();
    accessSync(real, constants.W_OK);
  } catch {
    throw refuse();
  }
  if (!real.startsWith(local + sep)) throw refuse();
  return real;
}

const unique = <T>(list: readonly T[]): T[] => [...new Set(list)];

/** The arguments of `argv`, or undefined after `--help`. Throws `UsageError` on a refusal. */
export function parseArgs(argv: readonly string[], root: string): Args | undefined {
  const [command, ...rest] = argv;
  if (command === '--help' || command === '-h' || command === undefined) {
    if (command === undefined) throw new UsageError(`a command is required\n\n${USAGE}`);
    console.log(USAGE);
    return undefined;
  }
  if (command === 'response') {
    const flags = readFlags(
      rest,
      {
        values: ['--adapters', '--profiles', '--cases', '--samples', '--port', '--evidence'],
        switches: ['--self-test', '--enforce-timing', '--json'],
      },
      USAGE
    );
    if (!flags) return undefined;
    const cases = unique(names(flags, '--cases', CASE_IDS));
    const selfTest = flags.has('--self-test');
    const profiles = unique(names(flags, '--profiles', PROFILES));
    if (selfTest && !cases.includes('input.suffix'))
      throw new UsageError(
        '--self-test needs the case input.suffix, which carries the display faults'
      );
    if (selfTest && !profiles.includes('production'))
      throw new UsageError(
        '--self-test needs the production profile: the external observer must detect each fault there'
      );
    if (selfTest && profiles.includes('instrumented') && !cases.includes('edit.overlap'))
      throw new UsageError(
        '--self-test with the instrumented profile needs the case edit.overlap, the control of the attribution fault'
      );
    const adapters = unique(names(flags, '--adapters', ADAPTERS));
    const samples = bounded(flags, '--samples', 1, MAX_SAMPLES);
    const runs = plannedRunCount({ adapters, profiles, cases, samples, selfTest });
    if (runs > MAX_RUNS)
      throw new UsageError(
        `the selection plans ${runs} runs, over the limit of ${MAX_RUNS}: select fewer cases, adapters or profiles`
      );
    return {
      command,
      adapters,
      profiles,
      cases,
      samples,
      selfTest,
      enforceTiming: flags.has('--enforce-timing'),
      port: port(flags),
      json: flags.has('--json'),
      evidence: evidence(flags, root),
    };
  }
  if (command === 'builds') {
    const flags = readFlags(
      rest,
      {
        values: ['--adapters', '--port', '--large-rows', '--cycles'],
        switches: ['--json'],
      },
      USAGE
    );
    if (!flags) return undefined;
    return {
      command,
      adapters: unique(names(flags, '--adapters', ADAPTERS)),
      port: port(flags),
      json: flags.has('--json'),
      largeRows: bounded(flags, '--large-rows', 20_000, LARGE_LIMITS.rows),
      cycles: bounded(flags, '--cycles', 3, 10),
    };
  }
  throw new UsageError(`unknown command: the first argument is response or builds\n\n${USAGE}`);
}
