// The entry point of the browser response checks (change `workbook-action-performance`, tasks
// 5.5 and 5.7). `--help` lists the commands and flags. Notes go to stderr, and with `--json` one
// versioned report goes to stdout. The report is validated before it is printed.
//
//   bun scripts/bench/action-response/run.ts response --self-test --json
//   bun scripts/bench/action-response/run.ts builds --json
//
// Each command builds the demos into a new temporary folder, serves them on local ports that
// the user's demo servers do not use, runs an isolated headless Chromium under the hang watchdog,
// and releases every server, browser and folder at the end, also after a failure.
//
// No ECMA-376 subclause applies: this file runs checks.

import { join } from 'node:path';
import { stopOnUsageError } from '../args.ts';
import { parseArgs } from './cli.ts';
import { checkedBuildsReport, runBuilds } from './compare-builds.ts';
import { RunStopped } from './resources.ts';
import { checkedReport, runResponse } from './response.ts';

const ROOT = join(import.meta.dir, '../../..');

async function main(): Promise<number> {
  let args;
  try {
    args = parseArgs(process.argv.slice(2), ROOT);
  } catch (error) {
    stopOnUsageError(error);
  }
  if (!args) return 0;
  const log = (line: string) => console.error(line);
  try {
    return await command(args, log);
  } catch (error) {
    // Only the bounded reason and the count of release failures: a tool message or a stack can
    // hold local paths.
    if (error instanceof RunStopped) {
      log(`stopped: ${error.reason}; ${error.failures.length} release failures`);
      for (const f of error.failures) log(`cleanup: ${f.owner} ${f.reason}`);
    } else log('stopped: unexpected-error');
    return 1;
  }
}

async function command(
  args: NonNullable<ReturnType<typeof parseArgs>>,
  log: (line: string) => void
): Promise<number> {
  if (args.command === 'response') {
    const { report, problem } = checkedReport(await runResponse(args, ROOT, log));
    if (problem) {
      log(`the report is invalid: ${problem}`);
      return 1;
    }
    if (args.json) console.log(JSON.stringify(report, null, 2));
    else printResponse(report, log);
    return report.outcome === 'pass' ? 0 : 1;
  }
  const { report, problem } = checkedBuildsReport(await runBuilds(args, ROOT, log));
  if (problem) {
    log(`the report is invalid: ${problem}`);
    return 1;
  }
  if (args.json) console.log(JSON.stringify(report, null, 2));
  else log(JSON.stringify(report, null, 2));
  return report.outcome === 'pass' ? 0 : 1;
}

function printResponse(
  report: Awaited<ReturnType<typeof runResponse>>,
  log: (line: string) => void
): void {
  for (const r of report.runs) {
    const inputs = r.inputs
      .map((i) => `${i.code}${i.latencyMs === null ? '' : ` ${i.latencyMs.toFixed(1)} ms`}`)
      .join(', ');
    const what = r.fault
      ? `fault ${r.fault}`
      : r.injectedDelayMs
        ? `delay ${r.injectedDelayMs} ms`
        : 'measured';
    log(
      `${r.outcome.padEnd(4)} ${r.adapter} ${r.profile} ${r.case} (${what}): ${inputs}${r.gaps.length ? ` gaps ${r.gaps.join(' ')}` : ''}`
    );
  }
  for (const s of report.selfTest)
    log(`self-test ${s.adapter} ${s.fault}: ${s.detected ? 'detected' : `missed (${s.actual})`}`);
  for (const e of report.equivalence)
    if (!e.equal) log(`builds differ: ${e.adapter} ${e.case} view ${e.view}`);
  for (const t of report.timing.groups)
    log(
      `timing ${t.profile} ${t.adapter} ${t.case} input ${t.input} (${report.enforceTiming ? 'enforced' : 'advisory'}): ${t.samples} samples, median ${t.medianMs ?? '-'} ms, max ${t.maxMs ?? '-'} ms, p95 ${t.p95Ms ?? 'needs 20 samples'}, p99 ${t.p99Ms ?? 'needs 100 samples'}, breaches ${t.breaches.length}`
    );
  for (const w of report.timing.worstPairs)
    log(
      `slowest next input ${w.profile} ${w.adapter} ${w.case}: sample ${w.sample} input ${w.input}, ${w.firstMs} ms then ${w.nextMs} ms`
    );
  log(
    `cleanup: ${report.cleanup.failures} failures, ports free ${report.cleanup.portsFree}, folders left ${report.cleanup.foldersLeft}`
  );
  log(`outcome: ${report.outcome}`);
}

process.exitCode = await main();
