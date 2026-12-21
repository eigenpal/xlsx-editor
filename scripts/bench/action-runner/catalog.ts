// One definition supplies command-line selection, input identity, result assertions and
// independent counts. Work from a sibling case is never credited to a requested route.
import { createHash } from 'node:crypto';
import { COMMAND_FIXTURES, commandCases, commandWorkbook } from '../action-commands/index.ts';
import type { ActionName } from '../action-cases/cases.ts';
import {
  actionCounterNames,
  type ActionCounter,
  type ActionWork,
} from '../action-cases/harness.ts';
import {
  GRID_500,
  GRID_2000,
  FORMULAS,
  LAYOUT,
  SHEETS,
  type CasePins,
} from '../action-cases/pins.ts';
import { actionWorkbook, type ActionWorkbookSpec } from '../action-cases/workbooks.ts';
import { counterId, MEASURED_READS, WORK_PROBE_COUNTERS } from '../action/reads.ts';
import type { Owner, Phase, Unit } from '../action/schema.ts';
import type { WorkLimit } from '../action-report/limits.ts';
import { READS, type ReadCase } from './listeners.ts';

type Fixture = { spec: ActionWorkbookSpec; pins: CasePins };
export const FIXTURES = new Map<string, Fixture>([
  ['grid.500', { spec: { rows: 500 }, pins: GRID_500 }],
  ['grid.2000', { spec: { rows: 2000 }, pins: GRID_2000 }],
  [
    'formulas.500',
    {
      spec: { rows: 500, sharedFormulas: true, ordinaryFormulas: true, arrayFormula: true },
      pins: FORMULAS,
    },
  ],
  [
    'layout.500',
    { spec: { rows: 500, wrapEvery: 50, mergeEvery: 25, rules: true, anchors: 3 }, pins: LAYOUT },
  ],
  ['sheets.500', { spec: { rows: 500, otherSheets: 9 }, pins: SHEETS }],
]);

export const FIXTURE_NAMES = new Set([...FIXTURES.keys(), ...COMMAND_FIXTURES.keys()]);
export const ACTIONS: Record<ActionName, readonly [string, string]> = {
  open: ['editor.load', 'ready'],
  commit: ['keyboard.enter', 'number-written'],
  commitText: ['keyboard.enter', 'text-written'],
  select: ['editor.select', 'selection-changed'],
  undo: ['editor.undo', 'text-restored'],
  redo: ['editor.redo', 'text-reapplied'],
  refusal: ['editor.enter-value', 'shared-formula'],
  master: ['keyboard.enter', 'master-replaced'],
  firstSwitch: ['editor.set-active-sheet', 'second-sheet'],
  switchBack: ['editor.set-active-sheet', 'first-sheet'],
  revisit: ['editor.set-active-sheet', 'second-sheet'],
};
export const actionId = (name: ActionName) => 'grid.' + counterId(name);

export interface Case {
  id: string;
  caller: string;
  outcome: string;
  pin: Partial<ActionWork>;
  listener?: { reads: number; notifications: number };
}

// A host command reads the current selection once. Ten warm lookups must not rebuild any
// index. A change subscription reads once per write until it unsubscribes.
function readerCase(id: ReadCase): Case {
  const write = id === 'grid.active' || id === 'grid.inactive' || id === 'grid.reopened';
  const cells = write ? 127 : id === 'grid.read-only' ? 125 : 120;
  const notifications = write && id !== 'grid.inactive' ? 1 : 0;
  const reads = id === 'grid.warm' ? 10 : id === 'grid.commands' ? 1 : notifications;
  // A direct write has no keyboard draft. One paint follows the command. No hidden line
  // index is built, as the same visible row remains active. A write to the active sheet, or to
  // a reopened workbook, comes before any read of the formula fact of that sheet, so the store
  // has no fact to derive from the row delta (`row-fact-carry.ts`): the write scans the sheet
  // once, as before the incremental indexes. The inactive case derives it.
  const firstScan =
    id === 'grid.inactive'
      ? {}
      : { formulaScans: 1, formulaScanElements: 3508, formulaFactDeltas: 0 };
  const pin = {
    ...(write ? { ...GRID_500.commit, ...firstScan } : {}),
    hiddenLinesBuilds: 0,
    hiddenLinesRows: 0,
    layoutLooked: cells,
    layoutResolved: cells,
    layoutRuleChecks: cells,
    layoutSearches: 80,
    layoutSearchSteps: 160,
    layoutKeySteps: 120,
  };
  return { id, ...READS[id], pin, listener: { reads, notifications } };
}

export function commandId(id: string) {
  return 'commands.' + counterId(id);
}
export function catalog(fixture: string): Case[] {
  if (COMMAND_FIXTURES.has(fixture))
    return commandCases(fixture).map(({ command, caller, outcome, pin }) => ({
      id: commandId(command),
      caller,
      outcome,
      pin,
    }));
  const entry = FIXTURES.get(fixture);
  if (!entry) throw new Error('Unknown action fixture.');
  const cases: Case[] = [];
  for (const [name, pin] of Object.entries(entry.pins) as [ActionName, Partial<ActionWork>][]) {
    const [caller, outcome] = ACTIONS[name];
    cases.push({ id: actionId(name), caller, outcome, pin });
  }
  if (fixture === 'grid.500')
    for (const id of Object.keys(READS) as ReadCase[]) cases.push(readerCase(id));
  return cases;
}

export function input(fixture: string) {
  const commands = COMMAND_FIXTURES.get(fixture);
  if (commands) {
    const bytes = commandWorkbook(commands);
    return { bytes, spec: commands, digest: createHash('sha256').update(bytes).digest('hex') };
  }
  const item = FIXTURES.get(fixture);
  if (!item) throw new Error('Unknown action fixture.');
  const bytes = actionWorkbook(item.spec);
  const digest = createHash('sha256').update(bytes).digest('hex');
  return { bytes, spec: item.spec, digest };
}

export interface Metric {
  key: ActionCounter | 'reads' | 'notifications';
  owner: Owner;
  read: string;
  phase: Phase;
  unit: Unit;
  source: string;
}

function metric(key: ActionCounter): Metric {
  if (Object.hasOwn(WORK_PROBE_COUNTERS, key)) {
    const info = WORK_PROBE_COUNTERS[key as keyof typeof WORK_PROBE_COUNTERS];
    const phase: Phase =
      info.owner === 'layout'
        ? 'layout'
        : info.owner === 'editor'
          ? 'facts'
          : key.startsWith('touched') || key.startsWith('structure')
            ? 'validate'
            : key.startsWith('child') || key.startsWith('sharedString') || key.includes('ormula')
              ? 'transact'
              : 'index';
    return { key, ...info, phase };
  }
  const id = key.startsWith('rows')
    ? 'layout.row-height'
    : key.startsWith('layout')
      ? 'layout.window'
      : 'store.sheet-index';
  const entry = MEASURED_READS.find((r) => r.id === id)!;
  const name =
    key === 'sheetIndexes'
      ? 'builds'
      : key === 'cellsIndexed'
        ? 'cells'
        : key.replace(/^(?:rows|layout)([A-Z])/, (_, first: string) => first.toLowerCase());
  const def = entry.counters.find((c) => c.counter === name);
  if (!def) throw new Error('The action counter has no measured read.');
  return {
    key,
    owner: entry.owner,
    read: id,
    phase: entry.owner === 'layout' ? 'layout' : 'index',
    unit: def.unit,
    source: entry.source,
  };
}

const metrics = actionCounterNames().map(metric);
const host: Metric[] = [
  {
    key: 'reads',
    read: 'editor.snapshot',
    owner: 'editor',
    phase: 'snapshot',
    unit: 'call',
    source: 'packages/core/src/editor/xlsx-editor.ts#snapshot',
  },
  {
    key: 'notifications',
    read: 'editor.change',
    owner: 'editor',
    phase: 'notify',
    unit: 'notification',
    source: 'packages/core/src/editor/editor-events.ts#notify',
  },
];
export function counters(row: Case) {
  return row.listener ? [...metrics, ...host] : metrics;
}

export function limits(rows: readonly Case[]): WorkLimit[] {
  return rows.flatMap((row) =>
    counters(row).map(({ key, phase, owner, unit }): WorkLimit => {
      const pin =
        key === 'reads' || key === 'notifications' ? row.listener![key] : (row.pin[key] ?? 0);
      return {
        case: row.id,
        phase,
        owner,
        unit,
        counter: counterId(key),
        statistic: 'max',
        bound: 'exact',
        limit: pin,
        target: null,
      };
    })
  );
}
