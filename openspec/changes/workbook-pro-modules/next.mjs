// Read-only implementation aid for this proposal. Never run tasks or edit files.
import { existsSync, readdirSync, readFileSync } from 'node:fs';
import { basename, dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const folder = dirname(fileURLToPath(import.meta.url));
const parent = dirname(folder);
const root = basename(parent) === 'archive' ? dirname(parent) : parent;
const base = 'typed-ooxml-workbook-editor';

export function readTasks(change) {
  let path = join(root, change, 'tasks.md');
  if (!existsSync(dirname(path))) {
    const matches = readdirSync(join(root, 'archive')).filter(
      (name) => /^\d{4}-\d{2}-\d{2}-/.test(name) && name.slice(11) === change
    );
    if (matches.length !== 1) throw Error(`Missing or ambiguous change ${change}`);
    path = join(root, 'archive', matches[0], 'tasks.md');
    if (change !== base && /^- \[ \]/m.test(readFileSync(path, 'utf8'))) {
      throw Error(`Unfinished archived change ${change}`);
    }
  }
  return readFileSync(path, 'utf8');
}

function checkboxes(change, text) {
  const tasks = new Map();
  for (const line of text.split(/\r?\n/)) {
    if (!/^- \[/.test(line)) continue;
    const match = /^- \[([ xX])\] (\d+\.\d+[a-z]?) (.+)$/.exec(line);
    if (!match || tasks.has(match[2]))
      throw Error(`Invalid or duplicate task in ${change} — ${line}`);
    tasks.set(match[2], { id: match[2], done: match[1] !== ' ', text: match[3] });
  }
  return tasks;
}

// Requiring each dependency above its reader also rules out cycles.
export function inspect(sequence, load = readTasks) {
  const feedback = checkboxes(base, load(base)).get('7.8');
  if (!feedback) throw Error('Missing hands-on checkpoint 7.8');
  const complete = new Map([['feedback', feedback.done]]);
  const gated = new Set(['feedback']);
  const remaining = new Map();
  const ready = [];
  const waiting = [];
  let total = 0;
  let done = 0;

  for (const line of sequence.split(/\r?\n/)) {
    if (!line.startsWith('|') || line.startsWith('| Step |') || line.startsWith('| ---')) continue;
    const fields = line
      .split('|')
      .slice(1, -1)
      .map((field) => field.trim());
    const [step, change, ids, requires, proof] = fields;
    if (
      fields.length !== 5 ||
      fields.some((field) => !field) ||
      !/^[a-z][a-z0-9-]+$/.test(step) ||
      !/^(server|workbook)-[a-z-]+$/.test(change)
    ) {
      throw Error(`Invalid plan row — ${line}`);
    }
    if (complete.has(step)) throw Error(`Duplicate step ${step}`);
    const dependencies = requires === '-' ? [] : requires.split(/\s+/);
    const needs = dependencies.filter((name) => {
      if (!complete.has(name)) throw Error(`${step} requires unknown or later step ${name}`);
      return !complete.get(name);
    });
    if (dependencies.some((name) => gated.has(name))) gated.add(step);
    if (change === 'workbook-collaboration' && !gated.has(step)) {
      throw Error('Collaboration needs hands-on feedback');
    }
    if (!remaining.has(change)) remaining.set(change, checkboxes(change, load(change)));
    const tasks = remaining.get(change);
    let next;
    for (const id of ids.split(/\s+/)) {
      const task = tasks.get(id);
      if (!task) throw Error(`Unknown or repeated task ${change} ${id}`);
      tasks.delete(id);
      total++;
      if (task.done) {
        if (next || needs.length) throw Error(`Premature checkmark ${change} ${id}`);
        done++;
      } else {
        next ??= task;
      }
    }
    complete.set(step, !next);
    if (next) (needs.length ? waiting : ready).push({ step, change, ...next, needs, proof });
  }
  if (!total) throw Error('No plan tasks');
  for (const [change, tasks] of remaining) {
    if (tasks.size) throw Error(`Unassigned tasks in ${change} — ${[...tasks.keys()].join(' ')}`);
  }
  return {
    changes: [...remaining.keys()],
    steps: complete.size - 1,
    stepIds: [...complete.keys()].filter((step) => step !== 'feedback'),
    total,
    done,
    feedback: feedback.done,
    ready,
    waiting,
  };
}

// The case guides the first measurement. It does not certify the task or run any workload.
export function withWorkChecks({ stepIds, ...plan }, markdown) {
  const checks = new Map();
  const cases = new Set();
  for (const line of markdown.split(/\r?\n/)) {
    if (!line.startsWith('|') || line.startsWith('| Step |') || line.startsWith('| ---')) continue;
    const fields = line
      .split('|')
      .slice(1, -1)
      .map((field) => field.trim());
    const [step, example, measure, fault] = fields;
    if (
      fields.length !== 4 ||
      !line.endsWith('|') ||
      fields.some((field) => !field) ||
      !/^[a-z][a-z0-9-]*\.[a-z][a-z0-9-]*$/.test(example)
    ) {
      throw Error(`Invalid work check — ${line}`);
    }
    if (!stepIds.includes(step)) throw Error(`Unknown work check step ${step}`);
    if (checks.has(step) || cases.has(example))
      throw Error(`Duplicate work check ${step} ${example}`);
    checks.set(step, { case: example, measure, fault });
    cases.add(example);
  }
  for (const step of stepIds) {
    if (!checks.has(step)) throw Error(`Missing work check for ${step}`);
  }
  const attach = (row) => ({ ...row, workCheck: checks.get(row.step) });
  return { ...plan, ready: plan.ready.map(attach), waiting: plan.waiting.map(attach) };
}

if (import.meta.main) {
  const plan = withWorkChecks(
    inspect(readFileSync(join(folder, 'sequence.md'), 'utf8')),
    readFileSync(join(folder, 'work-checks.md'), 'utf8')
  );
  if (process.argv.includes('--json')) {
    console.log(JSON.stringify(plan, null, 2));
  } else {
    console.log(
      `${plan.done} of ${plan.total} tasks checked in ${plan.changes.length} changes across ${plan.steps} steps.`
    );
    if (!plan.feedback) console.log('Collaboration awaits hands-on checkpoint 7.8.');
    for (const { step, change, id, text, proof, workCheck } of plan.ready) {
      console.log(`[${step}] ${change}/tasks.md ${id} — ${text}`);
      console.log(`  Step check — ${proof}`);
      console.log(`  Work target [${workCheck.case}] ${workCheck.measure}`);
      console.log(`  Test fault — ${workCheck.fault}`);
    }
    if (!plan.ready.length)
      console.log(plan.waiting.length ? 'Waiting for prerequisites.' : 'All mapped tasks checked.');
  }
}
