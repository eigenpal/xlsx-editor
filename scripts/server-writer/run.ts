#!/usr/bin/env bun
// The writer study checks (server-workbook-calculation task 2.3). By default it runs the small,
// trusted in-process tests. Acceptance checks an existing pair of controlled run files. This
// command never starts a live worker.
import { spawnSync } from 'node:child_process';
import { parseArgs } from '../server-calculation/run';
import { readRegularFile } from '../server-isolation/bounded-read';
import { checkout } from '../server-isolation/checkout';
import { MAX_STUDY_EVIDENCE_BYTES } from '../server-isolation/study-envelope';
import { readBoundedJson } from '../server-limits/json';
import { MAX_REPORT_BYTES } from '../server-limits/merge';
import { acceptWriter } from './accept';

const usage =
  'usage: bun scripts/server-writer/run.ts [--mode pure | --mode accept --evidence <file> --report <file>]';

const suites = [
  './packages/server/src/journal/',
  './packages/server/src/workbook-wire/',
  './packages/server/src/supervisor/',
  './packages/server/src/workbook-writer/',
  './packages/server/src/workbook-results/',
  './packages/server/src/workbook-save/',
  './packages/server/src/workbook-command/',
  './packages/server/src/workbook-access/',
  './scripts/server-writer/',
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
    : acceptWriter(evidence.bytes, report.ok ? report.value : null, checkout());
  console.log(JSON.stringify(result, null, 1));
  process.exit(result.accepted ? 0 : 1);
}
