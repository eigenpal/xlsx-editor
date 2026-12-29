import { expect, test } from 'bun:test';
import { execFileSync } from 'node:child_process';
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { inspect, readTasks, withWorkChecks } from './next.mjs';

const base = 'typed-ooxml-workbook-editor';
const sequence = readFileSync(new URL('./sequence.md', import.meta.url), 'utf8');
const acceptance = readFileSync(new URL('./acceptance.md', import.meta.url), 'utf8');
const workChecks = readFileSync(new URL('./work-checks.md', import.meta.url), 'utf8');

test('the first cases name fixtures, callers, owners, independent answers, work and faults', () => {
  function check(text) {
    const section = text.split('## First case evidence')[1].split('## 1. Standalone workbook')[0];
    const rows = section.split('\n').filter((line) => /^\| [a-z]/.test(line));
    const cases = rows.map((line) =>
      line
        .split('|')
        .slice(1, -1)
        .map((field) => field.trim())
    );
    expect(cases.map(([id]) => id)).toEqual([
      'file.offline',
      'file.move',
      'file.blocked',
      'quantity.manual',
    ]);
    for (const fields of cases) {
      if (!fields[4]) throw Error(`Missing expected result for ${fields[0]}`);
      expect(fields).toHaveLength(7);
      expect(fields.every(Boolean)).toBe(true);
      expect(fields[1]).toEndWith('.xlsx');
    }
    expect(cases[0][4]).toContain('stale');
    expect(cases[3][4]).toContain('31 to 41');
    expect(cases[3][5]).toContain('two evaluations at D2 and D4');
  }
  check(acceptance);
  const missing = acceptance.replace(/^(\| quantity\.manual (?:\|[^|]*){3}\|)[^|]+/m, '$1 ');
  expect(() => check(missing)).toThrow('Missing expected result for quantity.manual');
});

test('the text and JSON handoffs agree on each ready task and its work check', () => {
  const helper = fileURLToPath(new URL('./next.mjs', import.meta.url));
  const run = (...args) => execFileSync(process.execPath, [helper, ...args], { encoding: 'utf8' });
  const json = JSON.parse(run('--json'));
  const text = run();
  expect(json).toEqual(withWorkChecks(inspect(sequence), workChecks));
  for (const { step, proof, workCheck } of json.ready) {
    expect(text).toContain(`[${step}]`);
    expect(text).toContain(proof);
    expect(text).toContain(`[${workCheck.case}] ${workCheck.measure}`);
    expect(text).toContain(workCheck.fault);
  }
  for (const { step } of json.waiting) expect(text).not.toContain(`[${step}]`);
});

test('every ready and waiting task gets a case, a measurement and an injected fault', () => {
  const plan = inspect(sequence, (change) => readTasks(change).replace(/^- \[.\] /gm, '- [ ] '));
  const result = withWorkChecks(plan, workChecks);
  const rows = [...result.ready, ...result.waiting];
  expect(new Set(rows.map((row) => row.workCheck.case)).size).toBe(plan.steps);
  expect(rows.find((row) => row.step === 'baseline').workCheck.case).toBe('grid.commit');
  expect(rows.find((row) => row.step === 'quantity').workCheck).toMatchObject({
    case: 'quantity.manual',
    measure: expect.stringContaining('two evaluations'),
    fault: expect.stringContaining('viewport'),
  });
  expect(result.ready[0].workCheck.case).toBe('plan.scope');
  expect(rows.find((row) => row.step === 'worker').workCheck.case).toBe('worker.loss');
  expect(rows.find((row) => row.step === 'response').workCheck.case).toBe('input.next');
  expect(rows.find((row) => row.step === 'session').workCheck.case).toBe('input.connected');
  expect(plan.ready[0]).not.toHaveProperty('workCheck');
});

test('a missing, duplicate, malformed or unowned work check stops the handoff', () => {
  const plan = inspect(sequence);
  const row = workChecks.match(/^\| baseline .+$/m)[0];
  const check = (text) => () => withWorkChecks(plan, text);
  expect(check(workChecks.replace(row, ''))).toThrow('Missing');
  expect(check(workChecks.replace(/^\| scope .+$/m, ''))).toThrow('Missing');
  expect(check(workChecks + '\n' + row)).toThrow('Duplicate');
  expect(check(workChecks.replace('grid.commit', 'quantity.manual'))).toThrow('Duplicate');
  expect(check(workChecks.replace('grid.commit', 'missing'))).toThrow('Invalid');
  expect(check(workChecks.replace(row, row.replace(/[^|]+\|$/, ' |')))).toThrow('Invalid');
  expect(check(workChecks.replace(row, row.replace('baseline', 'nonexistent')))).toThrow('Unknown');
});

test('each planned change has a task order and an archive rehearsal', () => {
  const planned = acceptance
    .match(/^  changes="([^"]+)"/m)[1]
    .trim()
    .split(/\s+/);
  const plan = inspect(sequence);
  expect(sequence.match(/^## /gm)).toHaveLength(4);
  expect(plan.changes.toSorted()).toEqual([...planned, 'workbook-formulas'].sort());
  expect(plan.changes).not.toContain(base);
  const rows = [...sequence.matchAll(/^\| [a-z][a-z-]* \| ([a-z-]+) \|/gm)].map(
    (match) => match[1]
  );
  const lastUse = [...new Set(rows.reverse())].reverse();
  expect(lastUse).toEqual(['workbook-formulas', ...planned]);
  expect(planned.at(-1)).toBe('workbook-pro-modules');
});

test('worker qualification and module setup precede dependent work', () => {
  const rows = new Map(
    sequence
      .split('\n')
      .filter((line) => /^\| [a-z]/.test(line))
      .map((line) => {
        const [, step, change, tasks] = line.split('|').map((field) => field.trim());
        return [step, { change, tasks: tasks.split(/\s+/) }];
      })
  );
  expect(rows.get('worker').tasks.slice(0, 4)).toEqual(['1.2a', '1.3', '8.1', '1.4']);
  expect(rows.get('collaboration').tasks[0]).toBe('1.1');
  for (const [step, entry] of [
    ['chart-model', 'diagrams'],
    ['report-model', 'pivots'],
    ['data-input', 'data'],
    ['analysis', 'analysis'],
    ['audit', 'audit'],
    ['views', 'dashboards'],
    ['decisions', 'review'],
    ['collaboration', 'collaboration'],
  ]) {
    const { change, tasks } = rows.get(step);
    const first = tasks[step === 'collaboration' ? 1 : 0];
    const setup = readTasks(change)
      .split('\n')
      .find((line) => line.slice(6).startsWith(first + ' '));
    expect(setup).toContain(`\`./${entry}\``);
    expect(setup).toContain('disposal');
  }
});

test('restart after each task, then pass the external checkpoint in memory only', () => {
  const inputs = new Map();
  function load(change) {
    if (!inputs.has(change)) {
      let text = readTasks(change);
      if (change === base) text = text.replace(/^- \[.\] 7\.8 /m, '- [ ] 7.8 ');
      else text = text.replace(/^- \[.\] /gm, '- [ ] ');
      inputs.set(change, text);
    }
    return inputs.get(change);
  }
  function finish(change, id) {
    const before = load(change);
    const after = before.replace(`- [ ] ${id} `, `- [x] ${id} `);
    expect(after).not.toBe(before);
    inputs.set(change, after);
  }
  function run(acceptanceRecorded) {
    let plan = withWorkChecks(inspect(sequence, load), workChecks);
    while (plan.ready.length) {
      const first = plan.ready[0];
      expect(first.workCheck.measure.length).toBeGreaterThan(0);
      expect(first.workCheck.fault.length).toBeGreaterThan(0);
      if (!acceptanceRecorded) {
        expect(plan.ready.some((item) => item.change === 'workbook-collaboration')).toBe(false);
      }
      finish(first.change, first.id);
      const next = withWorkChecks(inspect(sequence, load), workChecks);
      expect(next.done).toBe(plan.done + 1);
      plan = next;
    }
    return plan;
  }
  finish('workbook-pro-modules', '3.1');
  expect(inspect(sequence, load).ready[0]).toMatchObject({
    change: 'workbook-action-performance',
    id: '1.1',
  });
  const held = run(false);
  expect(held.waiting.map((row) => row.step)).toEqual(['readiness', 'collaboration', 'combined']);
  finish(base, '7.8');
  const complete = run(true);
  expect(complete.done).toBe(complete.total);
  expect(complete.waiting).toHaveLength(0);
});

test('safety prerequisites survive plan edits without tying optional features together', () => {
  const fresh = inspect(sequence, (change) => readTasks(change).replace(/^- \[.\] /gm, '- [ ] '));
  const pending = new Map([...fresh.ready, ...fresh.waiting].map((row) => [row.step, row.needs]));
  function prerequisites(step) {
    const seen = new Set();
    function visit(name) {
      if (seen.has(name)) return;
      seen.add(name);
      for (const need of pending.get(name) ?? []) visit(need);
    }
    expect(pending.has(step)).toBe(true);
    visit(step);
    return seen;
  }
  for (const step of pending.keys()) {
    if (['scope', 'baseline', 'evidence', 'probes', 'counters', 'readiness'].includes(step))
      continue;
    expect(prerequisites(step).has('counters')).toBe(true);
  }
  for (const [step, needs] of [
    ['probes', ['baseline', 'evidence']],
    ['counters', ['probes']],
    ['response', ['counters']],
    ['indexes', ['response']],
    ['action-tests', ['response']],
    ['standalone', ['navigation-work']],
    ['workloads', ['professional', 'integration']],
    ['bench', ['engine', 'worker']],
    ['writer', ['bench', 'grants']],
    ['session', ['quantity', 'grants', 'response']],
    ['manual-api', ['api-map', 'registry', 'session']],
    ['formula-entry', ['entry', 'automation', 'registry']],
    ['coverage', ['formula-entry']],
    ['host-checks', ['formula-entry']],
    ['arrays', ['records']],
    ['connected', ['jobs', 'grants']],
    ['validation-stop', ['metadata']],
    ['entry', ['grants']],
    ['server-checks', ['report-sources', 'data-model']],
    ['comparison', ['arrays', 'modes']],
    ['limits', ['comparison', 'indexes', 'retention']],
    ['collaboration', ['standalone', 'feedback', 'session']],
  ]) {
    for (const need of needs) expect(prerequisites(step).has(need)).toBe(true);
  }
  for (const [step, unnecessary] of [
    ['registry', ['entry', 'automation', 'formula-entry']],
    ['validation-stop', ['records', 'entry']],
    ['contract', ['chart-model', 'report-model', 'analysis', 'audit', 'collaboration']],
    ['engine', ['worker', 'contract', 'response']],
    ['standalone', ['worker', 'contract', 'feedback']],
    ['quantity', ['registry', 'chart-edit', 'report-edit', 'records']],
    ['limits', ['data-model', 'chart-edit', 'report-edit', 'feedback']],
    ['charts', ['report-edit', 'refresh']],
    ['reports', ['chart-edit', 'fit', 'data-model']],
    ['data', ['data-model']],
    ['accounting', ['data-model']],
    ['construction', ['data-model']],
    ['single-user', ['feedback', 'collaboration']],
  ]) {
    for (const other of unnecessary) expect(prerequisites(step).has(other)).toBe(false);
  }
});

const simple = '| first | workbook-sample | 1.1 1.2 | - | First proof |';
const load = (name) => (name === base ? '- [ ] 7.8 External' : '- [ ] 1.1 One\n- [ ] 1.2 Two');

test('rejects unknown, repeated, missing and malformed tasks', () => {
  expect(() => inspect(simple.replace('1.2', '1.3'), load)).toThrow('Unknown');
  expect(() => inspect(simple.replace('1.2', '1.1'), load)).toThrow('repeated');
  expect(() => inspect(simple.replace(' 1.2', ''), load)).toThrow('Unassigned');
  expect(() => inspect(simple, (name) => load(name).replace('1.2', '1.1'))).toThrow('duplicate');
  expect(() => inspect(simple, (name) => load(name).replace('[ ] 1.2', '[?] 1.2'))).toThrow(
    'Invalid'
  );
});

test('rejects a cycle, a missing prerequisite and a premature checkmark', () => {
  expect(() => inspect(simple.replace('| - |', '| first |'), load)).toThrow('later step');
  expect(() => inspect(simple.replace('| - |', '| missing |'), load)).toThrow('unknown');
  const early = (name) => load(name).replace('[ ] 1.2', '[x] 1.2');
  expect(() => inspect(simple, early)).toThrow('Premature');
  const checked = (name) => load(name).replace('[ ] 1.1', '[x] 1.1');
  expect(() => inspect(simple.replace('| - |', '| feedback |'), checked)).toThrow('Premature');
});

test('a missing checkpoint or a removed collaboration dependency cannot enable collaboration', () => {
  expect(() => inspect(simple, () => '')).toThrow('checkpoint');
  expect(() => inspect(simple.replace('workbook-sample', 'workbook-collaboration'), load)).toThrow(
    'feedback'
  );
});

test('a passing suite cannot stand in for the hands-on checkpoint', () => {
  const approval = simple.replace('| - |', '| feedback |');
  const passing = (name) =>
    name === base
      ? '- [ ] 7.8 Hands-on assessment\n- [x] 8.1 All automated checks passed'
      : load(name);
  const plan = inspect(approval, passing);
  expect(plan.feedback).toBe(false);
  expect(plan.ready).toEqual([]);
  expect(() => inspect(approval, (name) => passing(name).replace('[ ] 1.1', '[x] 1.1'))).toThrow(
    'Premature'
  );
});
