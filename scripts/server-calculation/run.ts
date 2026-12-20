#!/usr/bin/env bun
// Small, trusted workbook and formula cases by default. Acceptance checks an existing pair of
// controlled run files. This command never starts a live workbook worker or a calculation service.
import { spawnSync } from 'node:child_process';
import { readRegularFile } from '../server-isolation/bounded-read';
import { checkout } from '../server-isolation/checkout';
import { MAX_STUDY_EVIDENCE_BYTES } from '../server-isolation/study-envelope';
import { readBoundedJson } from '../server-limits/json';
import { MAX_REPORT_BYTES } from '../server-limits/merge';
import { acceptWorkbook } from './accept';

const usage =
  'usage: bun run test:server-calculation [--mode pure | --mode accept --evidence <file> --report <file>]';

export function parseArgs(args: readonly string[]) {
  if (args.length === 0 || (args.length === 2 && args[0] === '--mode' && args[1] === 'pure'))
    return { mode: 'pure' } as const;
  if (args.length !== 6) return null;
  const fields = new Map<string, string>();
  for (let i = 0; i < args.length; i += 2) {
    const value = args[i + 1];
    if (!value || value.startsWith('-')) return null;
    fields.set(args[i]!, value);
  }
  const evidence = fields.get('--evidence');
  const report = fields.get('--report');
  return fields.get('--mode') === 'accept' && evidence && report && report !== evidence
    ? ({ mode: 'accept', evidence, report } as const)
    : null;
}

// Keep the real worker launch and resource measurements outside ordinary test runs.
const suites = [
  './packages/server/src/formula/',
  './packages/server/src/formula-engine/',
  './packages/server/src/function-register/',
  './scripts/function-register/',
  './packages/server/src/workbook-calculation/',
  './packages/server/src/workbook-source/',
  './packages/server/src/workbook/',
  './packages/server/src/workbook-access/',
  './scripts/server-calculation/',
];

if (import.meta.main) {
  const args = parseArgs(process.argv.slice(2));
  if (!args) {
    console.error(usage);
    process.exit(2);
  }
  if (args.mode === 'pure') {
    const result = spawnSync(process.execPath, ['test', ...suites], { stdio: 'inherit' });
    process.exit(result.status === 0 && !result.error && !result.signal ? 0 : 1);
  }
  const evidence = readRegularFile(args.evidence, MAX_STUDY_EVIDENCE_BYTES);
  const report = readBoundedJson(args.report, MAX_REPORT_BYTES);
  const result = !evidence.ok
    ? { accepted: false, gaps: [{ code: 'evidence-unread' }] }
    : acceptWorkbook(evidence.bytes, report.ok ? report.value : null, checkout());
  console.log(JSON.stringify(result, null, 1));
  process.exit(result.accepted ? 0 : 1);
}
