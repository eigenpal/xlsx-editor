#!/usr/bin/env bun
// The evidence and inventory check of the server function register (server-workbook-calculation
// task 4.1). The CLI runs the cited unit tests. It starts no workbook worker.
//
//   bun scripts/function-register/check.ts           the problems, then the coverage report
//   bun scripts/function-register/check.ts --json    the coverage report and problems as JSON
//
// It fails on:
// - a generated inventory that is not current, or a table change without a version bump;
// - an inventory that differs from the planning totals of `functions.md` ("Local inventory
//   check"): 535 entries, the 356 names of ECMA-376 Part 1, 18.17.7, at their subclauses, 179
//   extensions, the treatment counts, the first set and the five inert names;
// - separate investigations and helpers that differ from `functions.md` or that the register holds;
// - a handler of the engine outside the first set, a first set name with no handler, or a handler
//   with no passing ordinary case;
// - an evidence record that names a missing file, a file outside the repository, a title that the
//   file does not hold, or a file whose digest changed since review (stale evidence).
// A gap is never a pass: the report shows every entry that is not verified.
//
// Exit codes: 0 pass, 1 problems, 2 usage.
import { createHash } from 'node:crypto';
import { existsSync, readFileSync } from 'node:fs';
import { join, normalize } from 'node:path';
import { observe, titles } from './observe';
import { syntaxProblems } from './syntax';
import { DYNAMIC } from '../../packages/server/src/workbook-calculation/dynamic';
import { WRITER_FUNCTIONS } from '../../packages/server/src/workbook-calculation/writer-functions';
import { FUNCTIONS } from '../../packages/server/src/formula-engine/functions/index';
import {
  FUNCTION_REGISTER,
  INVENTORY,
  INVESTIGATIONS,
  STORED_HELPERS,
  coverageReport,
  coverageText,
  registerProblems,
  type EvidenceRecord,
  type InventoryRow,
  type Register,
} from '../../packages/server/src/function-register/index';
import { EVIDENCE, INAPPLICABLE } from '../../packages/server/src/function-register/evidence/index';
import { SIGNATURES } from '../../packages/server/src/function-register/signatures';
import { committed, formatted, moduleText } from './build';
import {
  FUNCTIONS_MD,
  OUT,
  PREDEFINED,
  REGISTER_MD,
  REPO,
  inventoryDigest,
  predefinedNames,
  quotedUnder,
  readText,
  registerRows,
} from './parse';

/** The planning totals of `functions.md`, "Local inventory check". */
export const PLANNED_TOTALS = Object.freeze({
  entries: 535,
  standard: 356,
  extension: 179,
  treatments: {
    'First set': 26,
    Local: 474,
    Snapshot: 12,
    Context: 8,
    Field: 9,
    Inert: 5,
    Report: 1,
  } as Record<string, number>,
});
export const FIRST_SET =
  'ABS AND AVERAGE CONCATENATE COUNT COUNTA IF IFERROR INDEX LEFT LEN LOWER MATCH MAX MID MIN NOT NOW OR RIGHT ROUND SUM TODAY TRIM UPPER VLOOKUP'.split(
    ' '
  );
export const INERT = ['CALL', 'HYPERLINK', 'REGISTER.ID', 'RTD', 'WEBSERVICE'];

/** The problems of the inventory against the standard names and the planning totals. */
export function inventoryProblems(
  rows: readonly InventoryRow[],
  predefined: ReadonlyMap<number, string>
): string[] {
  const problems: string[] = [];
  if (rows.length !== PLANNED_TOTALS.entries) problems.push(`entries: ${rows.length}`);
  const keys = new Set(rows.map((r) => r.name.toUpperCase()));
  if (keys.size !== rows.length) problems.push('identifiers repeat without case');
  const standard = rows.filter((r) => r.definition !== 'extension');
  if (standard.length !== PLANNED_TOTALS.standard) problems.push(`standard: ${standard.length}`);
  if (rows.length - standard.length !== PLANNED_TOTALS.extension)
    problems.push(`extension: ${rows.length - standard.length}`);
  for (const r of standard) {
    const n = Number(r.definition.slice('18.17.7.'.length));
    if (predefined.get(n) !== r.name) problems.push(`${r.name}: not the name of ${r.definition}`);
  }
  const named = new Set(standard.map((r) => r.name));
  for (const [n, name] of predefined)
    if (!named.has(name)) problems.push(`18.17.7.${n} ${name}: not a standard entry`);
  for (const [t, count] of Object.entries(PLANNED_TOTALS.treatments)) {
    const got = rows.filter((r) => r.treatment === t).length;
    if (got !== count) problems.push(`treatment ${t}: ${got}, planned ${count}`);
  }
  const first = rows
    .filter((r) => r.treatment === 'First set')
    .map((r) => r.name)
    .sort();
  if (first.join() !== [...FIRST_SET].sort().join()) problems.push('the first set differs');
  for (const name of INERT) {
    const r = rows.find((x) => x.name === name);
    if (r?.treatment !== 'Inert' || r.recheck !== 'Never' || r.cost !== 'Refuse')
      problems.push(`${name}: not inert`);
  }
  for (const r of rows)
    if (r.treatment === 'Inert' && !INERT.includes(r.name)) problems.push(`${r.name}: inert`);
  return problems;
}

/** The problems of the separate cases against `functions.md` and the register. */
export function separateProblems(functionsMd: string, rows: readonly InventoryRow[]): string[] {
  const problems: string[] = [];
  const listed = quotedUnder(functionsMd, 'Additional cases to investigate');
  const ours = [...INVESTIGATIONS, ...STORED_HELPERS].map((i) => i.name);
  if ([...listed].sort().join() !== [...ours].sort().join())
    problems.push('the investigations and helpers differ from functions.md');
  if (INVESTIGATIONS.length !== 17) problems.push(`investigations: ${INVESTIGATIONS.length}`);
  const keys = new Set(rows.map((r) => r.name.toUpperCase()));
  for (const name of ours)
    if (keys.has(name.toUpperCase())) problems.push(`${name}: also a register entry`);
  return problems;
}

/** The problems of the engine handlers against the first set and its evidence. */
export function engineProblems(
  handlers: Iterable<string>,
  register: Register,
  evidence: readonly EvidenceRecord[],
  connected: Iterable<string> = []
): string[] {
  const problems: string[] = [];
  const names = [...handlers];
  const installed = new Set(names);
  for (const name of connected) {
    const e = register.entries.get(name);
    // A writer can inspect its pinned workbook and read records constructed
    // inside a call. These entries still require the corresponding input.
    const checkedInput =
      (e?.treatment === 'Context' &&
        [
          'ENTITY',
          'ISFORMULA',
          'FORMULATEXT',
          'SHEET',
          'SHEETS',
          'CELL',
          'INFO',
          'PHONETIC',
        ].includes(name)) ||
      (e?.treatment === 'Snapshot' && name === 'FIELDVALUE');
    if (
      !e ||
      (e.treatment !== 'Local' && e.treatment !== 'Field' && !checkedInput) ||
      installed.has(name)
    )
      problems.push(`unexpected connected handler ${name}`);
    installed.add(name);
    if (!evidence.some((r) => r.name === e?.name && r.kind === 'ordinary' && r.result === 'pass'))
      problems.push(`connected handler ${name}: no passing ordinary case`);
  }
  for (const name of INERT) {
    const entry = register.entries.get(name);
    if (entry?.status !== 'prohibited' || entry.next !== null || installed.has(name))
      problems.push(`${name}: check preservation and refusal`);
  }
  for (const name of names) {
    const e = register.entries.get(name.toUpperCase());
    if (e?.treatment !== 'First set') problems.push(`handler ${name}: not a first set entry`);
    if (!evidence.some((r) => r.name === e?.name && r.kind === 'ordinary' && r.result === 'pass'))
      problems.push(`handler ${name}: no passing ordinary case`);
  }
  for (const e of register.list)
    if (e.treatment === 'First set' && !names.includes(e.key))
      problems.push(`${e.name}: a first set entry with no handler`);
  return problems;
}

/** The problems of each evidence record against the repository files. */
export function evidenceProblems(
  evidence: readonly EvidenceRecord[],
  read: (file: string) => string | null
): string[] {
  const problems: string[] = [];
  const digests = new Map<string, string | null>();
  const tests = new Map<string, ReadonlyMap<string, number>>();
  for (const r of evidence) {
    const file = r.test.file;
    const where = `${r.name} "${r.test.title}"`;
    if (
      !/^packages\/(?:[A-Za-z0-9_-]+\/)*[A-Za-z0-9._-]+\.test\.ts$/.test(file) ||
      normalize(file) !== file ||
      file.startsWith('/') ||
      file.startsWith('..') ||
      file.startsWith('local/')
    ) {
      problems.push(`${where}: ${file} is not a committed repository path`);
      continue;
    }
    if (!digests.has(file)) {
      const text = read(file);
      if (text !== null) tests.set(file, titles(file, text));
      digests.set(file, text === null ? null : createHash('sha256').update(text).digest('hex'));
    }
    const digest = digests.get(file);
    if (digest === null || digest === undefined) {
      problems.push(`${where}: ${file} does not exist`);
      continue;
    }
    if (digest !== r.test.sha256)
      problems.push(`${where}: stale, ${file} now has digest ${digest}; review the record`);
    const count = tests.get(file)?.get(r.test.title) ?? 0;
    if (count > 1) problems.push(`${where}: ambiguous test title`);
    if (!count) problems.push(`${where}: ${file} has no test with this title`);
  }
  return problems;
}

/** The problems of the generated module against the table. */
export function moduleProblems(registerMd: string, generated: string | null): string[] {
  const { rows, lines } = registerRows(registerMd);
  const digest = inventoryDigest(lines);
  const current = committed(generated);
  if (current === null) return ['the inventory module is missing'];
  if (current.digest !== digest)
    return [`the table changed: review it and run the build with --version ${current.version + 1}`];
  // This independent ledger is never rewritten by build.ts. Append a pin
  // after reviewing the differences from the previous approved inventory.
  const approved = ['9148871f9b8161c7fe81c4b66bc3415f6e41ac03df45232fdbeebfd3626fdd35'];
  if (current.version !== approved.length || digest !== approved[current.version - 1])
    return ['the inventory needs an approved revision'];
  if (generated !== formatted(moduleText(rows, current.version, digest)))
    return ['the inventory module is not current: run the build'];
  return [];
}

export function allProblems(read: (file: string) => string | null): string[] {
  const registerMd = read(REGISTER_MD.slice(REPO.length + 1))!;
  const rows = registerRows(registerMd).rows;
  return [
    ...moduleProblems(registerMd, read(OUT.slice(REPO.length + 1))),
    ...inventoryProblems(rows, predefinedNames(read(PREDEFINED.slice(REPO.length + 1))!)),
    ...separateProblems(read(FUNCTIONS_MD.slice(REPO.length + 1))!, INVENTORY),
    ...registerProblems({
      inventory: INVENTORY,
      signatures: SIGNATURES,
      evidence: EVIDENCE,
      inapplicable: INAPPLICABLE,
    }),
    ...syntaxProblems(FUNCTION_REGISTER),
    ...engineProblems(FUNCTIONS.keys(), FUNCTION_REGISTER, EVIDENCE, [
      ...DYNAMIC.keys(),
      ...WRITER_FUNCTIONS.keys(),
    ]),
    ...evidenceProblems(EVIDENCE, read),
  ];
}

/** A reader of repository files, bounded to the repository. */
export const repoReader =
  (root = REPO) =>
  (file: string): string | null => {
    const path = join(root, file);
    return existsSync(path) ? readFileSync(path, 'utf8') : null;
  };

function main(args: readonly string[]): number {
  if (args.some((a) => a !== '--json')) {
    console.error('usage: bun scripts/function-register/check.ts [--json]');
    return 2;
  }
  const problems = allProblems(repoReader());
  if (!problems.length) problems.push(...observe(EVIDENCE));
  // Do not publish a coverage count for records that failed reconciliation.
  const report = problems.length ? null : coverageReport(FUNCTION_REGISTER);
  if (args.includes('--json')) console.log(JSON.stringify({ problems, report }, null, 2));
  else {
    for (const p of problems) console.error(`function register: ${p}`);
    if (report) console.log(coverageText(report));
  }
  return problems.length === 0 ? 0 : 1;
}

if (import.meta.main) process.exit(main(process.argv.slice(2)));

export { readText };
