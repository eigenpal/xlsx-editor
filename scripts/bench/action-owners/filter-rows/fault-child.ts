// Runs the cases against a source file with one injected fault, in a process of its own:
//
//   bun scripts/bench/action-owners/filter-rows/fault-child.ts <fault>
//
// The fault replaces text on one line while the module loads, so the file on disk and every line
// number stay. Prints the names of the cases that differ, and whether every case still says the
// same, as JSON. `woken` has the sites that must read nothing and do. A fault of `FAULTS` changes only the work. `COUNT_FAULTS` has the faults of the
// count of a new row, and the last ones of them give a wrong answer.

import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { isDeepStrictEqual } from 'node:util';
import { CHANGED_FILE } from './change-sites.ts';
import { ADDED_FILE, COUNTS_FILE, KEPT_SITES, PROGRESS_FILE } from './count-sites.ts';
import { AMOUNTS_FILE, NOTICES_FILE } from './sites.ts';

/** The file, the text, and the text in its place. */
const FAULTS: Readonly<Record<string, readonly [string, string, string]>> = {
  none: [AMOUNTS_FILE, 'let found = false;', 'let found = false;'],
  // The search for an amount reads each record of the list, not only the first one.
  'every-record': [
    AMOUNTS_FILE,
    'if (el && (found = isAmount(el))) break;',
    'if (el && isAmount(el)) found = true;',
  ],
  // The search runs again for the next entry of one change.
  'no-memo': [AMOUNTS_FILE, 'amounts.set(col, found);', ''],
  // The rows below the filter are found by a walk from the top of the sheet.
  'every-row': [
    NOTICES_FILE,
    '(part && rowsBetween(sheetIndex(part), rows[0], rows[1])) ?? [])',
    '[...((part && rowsBetween(sheetIndex(part), 0, rows[1])) ?? [])].filter((r) => r.byCol && r.row >= rows[0]))',
  ],
  // Each amount reads the run of entries above it again.
  'no-run-end': [AMOUNTS_FILE, 'sheet.runEnd = r;', ''],
  // Each entry below the new row reads that row again.
  'last-again': [AMOUNTS_FILE, 'if (count === 0 && !isEntry(', 'if (!isEntry('],
  // A lookup of one cell asks for the index twice. Both reads are warm.
  'second-read': [
    NOTICES_FILE,
    'return part && sheetIndex(part).cells.get(cellKey(row, col))?.el;',
    'return part && sheetIndex(part) && sheetIndex(part).cells.get(cellKey(row, col))?.el;',
  ],
  // The moved steps read the workbook once more for each cell.
  'second-workbook': [
    NOTICES_FILE,
    'const host = workbookIndex(before)?.sheets',
    'const host = workbookIndex(before) && workbookIndex(before)?.sheets',
  ],
};

const COUNT_FAULTS: typeof FAULTS = {
  'count-none': [COUNTS_FILE, 'let builds = false;', 'let builds = false;'],
  // Each question about a column walks its rows again.
  'column-again': [COUNTS_FILE, 'known.set(col, (cells = found));', 'cells = found;'],
  // Each search for the totals of the workbook walks every cell of every sheet again.
  'formulas-again': [COUNTS_FILE, 'allFormulas.set(part, known);', ''],
  // Each step looks at the totals of the list again, with no edit between them.
  'blocker-again': [COUNTS_FILE, 'if (!known.has(key)) {', '{'],
  // A check of one row starts at the top of the sheet.
  'rows-above': [
    PROGRESS_FILE,
    'of rowsBetween(sheetIndex(part), row, row) ?? [])',
    'of [...(rowsBetween(sheetIndex(part), 0, row) ?? [])].filter((r) => r.byCol && r.row === row))',
  ],
  // Each snapshot of one workbook counts the row again.
  'check-again': [ADDED_FILE, 'if (known?.pkg === pkg || (', 'if (('],
  // The list is found twice. Both reads are warm.
  'second-list': [
    ADDED_FILE,
    'const name = workbookIndex(pkg)?.sheets',
    'const name = workbookIndex(pkg) && workbookIndex(pkg)?.sheets',
  ],
  // A total takes the payment of any day, so a missing payment looks counted.
  'any-day': [COUNTS_FILE, 'if (!same) continue;', ''],
  // The editor forgets that the user left the row out.
  'answer-lost': [
    ADDED_FILE,
    "if (answer === 'left') left.push(",
    "if (answer === 'left') [].push(",
  ],
};

/** The faults of the search for records with a changed key. The last one gives a wrong answer. */
const CHANGE_FAULTS: typeof FAULTS = {
  'change-none': [CHANGED_FILE, 'let budget = MAX_COUNTS;', 'let budget = MAX_COUNTS;'],
  // Each change of the list reads the formulas near its row again.
  'keys-again': [CHANGED_FILE, 'const keeps = ops.every(keepsKeys);', 'const keeps = false;'],
  // A formula leaves the key columns as they were.
  'keys-old': [CHANGED_FILE, 'const keeps = ops.every(keepsKeys);', 'const keeps = true;'],
  // The other records of the day keep no total, and nothing says so.
  'day-alone': [
    CHANGED_FILE,
    'if (same && holdsAmount(byCol, column)) found.push(',
    'if (false) found.push(',
  ],
};

const name = process.argv[2] ?? '';
const isChange = Object.hasOwn(CHANGE_FAULTS, name);
const isCount = Object.hasOwn(COUNT_FAULTS, name);
const own = isChange ? CHANGE_FAULTS : isCount ? COUNT_FAULTS : FAULTS;
const fault = Object.hasOwn(own, name) ? own[name] : undefined;
if (!fault) throw new Error('unknown fault');
const [file, from, to] = fault;
const path = resolve(import.meta.dir, '../../../..', file);
const source = readFileSync(path, 'utf8');
if (source.split(from).length !== 2) throw new Error('the fault needs one place in the source');
let loadedFault = false;
Bun.plugin({
  name: 'filter-rows-fault',
  setup(build) {
    build.onLoad({ filter: new RegExp(`${file.split('/').at(-1)}$`) }, () => {
      loadedFault = true;
      return { contents: source.replace(from, () => to), loader: 'ts' };
    });
  },
});
const { CHANGE_CASES, runChangeCase } = await import('./change-cases.ts');
const { CASES, runCase } = await import('./cases.ts');
const { COUNT_CASES, runCountCase } = await import('./count-cases.ts');
const changed: string[] = [];
let sameAnswers = true;
const woken = new Set<string>();
for (const { name, expected, actual } of isChange
  ? CHANGE_CASES.map(runChangeCase)
  : isCount
    ? COUNT_CASES.map(runCountCase)
    : CASES.map(runCase)) {
  if (!isDeepStrictEqual(actual, expected)) changed.push(name);
  for (const [i, o] of actual.entries())
    sameAnswers &&= isDeepStrictEqual(o.told, expected[i]!.told);
  for (const read of actual.flatMap((o) => o.reads))
    if (!read.kept) for (const site of read.sites) if (KEPT_SITES.has(site)) woken.add(site);
}
if (!loadedFault) throw new Error('the fault did not load');
process.stdout.write(JSON.stringify({ changed, sameAnswers, woken: [...woken].sort() }));
