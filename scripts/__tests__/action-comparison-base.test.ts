// Check which CI job runs each action and browser check, and exercise the action comparison step
// with a branch that predates the current base.
import { expect, test } from 'bun:test';
import { execFileSync, spawnSync } from 'node:child_process';
import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

type Step = {
  id?: string;
  if?: string;
  env?: Record<string, string>;
  run?: string;
  uses?: string;
  with?: Record<string, unknown>;
};
const workflow = Bun.YAML.parse(
  readFileSync(join(import.meta.dir, '../../.github/workflows/ci.yml'), 'utf8')
) as {
  jobs: { checks: { strategy: { matrix: { check: string[] } }; steps: Step[] } };
};
const { strategy, steps } = workflow.jobs.checks;
const baseStep = steps.find((step) => step.id === 'action_base');

const browserInstall = steps.find(
  (step) => step.if === "matrix.check == 'build'" && step.run?.includes(' install --with-deps ')
)?.run;
const COMPARE = 'bun run bench:actions --coverage --browser --list --base "$ACTION_BASE"';

test.each([
  [
    'actions',
    [
      'bun run bench:action-memory',
      'bun run bench:actions --profile --controlled --self-test',
      'bun run bench:actions --profile --builds',
    ],
  ],
  ['action-coverage', [COMPARE]],
  ['e2e', ['bun run test:e2e', 'bun run test:e2e:chat']],
])('the %s job installs the browser, then runs each of its checks once', (job, checks) => {
  expect(strategy.matrix.check).toContain(job);
  const own = steps.filter((step) => step.if?.includes(`matrix.check == '${job}'`));
  const commands = own.flatMap((step) => (step.run && step !== baseStep ? [step.run] : []));
  const restore = steps.find((step) => step.id === 'playwright-cache');
  expect(own).toContain(restore!);
  if (!browserInstall) throw new Error('The build has no browser install step.');
  expect(commands).toEqual([browserInstall, ...checks]);
  for (const command of checks) {
    const found = steps.filter((step) => step.run?.split('\n').includes(command));
    // Each check runs on both events and can fail its job.
    expect(found.map((step) => step.if)).toEqual([`matrix.check == '${job}'`]);
    expect(found[0]).not.toHaveProperty('continue-on-error');
  }
  expect(workflow.jobs.checks).not.toHaveProperty('continue-on-error');
});

test('each job that reads the base has its full history', () => {
  const checkout = steps.find((step) => step.uses?.startsWith('actions/checkout@'));
  const shallow = ['changeset', 'fidelity', 'action-coverage', 'policy']
    .map((job) => `matrix.check != '${job}'`)
    .join(' && ');
  expect(checkout?.with?.['fetch-depth']).toBe(`\${{ ${shallow} && 1 || 0 }}`);
});

test('the policy and action-coverage jobs compare against the same base', () => {
  expect(baseStep?.if).toBe("matrix.check == 'policy' || matrix.check == 'action-coverage'");
  expect(baseStep?.env).toEqual({
    PR_HEAD: '${{ github.event.pull_request.head.sha }}',
    PUSH_BASE: '${{ github.event.before }}',
  });
  for (const command of ['--work --compare', '--coverage --browser --list']) {
    const check = steps.find((step) => step.run?.includes(command));
    expect(steps.indexOf(check!)).toBeGreaterThan(steps.indexOf(baseStep!));
    expect(check?.env?.ACTION_BASE).toBe('${{ steps.action_base.outputs.sha }}');
    expect(check?.run).toContain('$ACTION_BASE');
  }
});

test('a pull request uses the base of the tested merge and a push uses the previous tip', () => {
  const cwd = mkdtempSync(join(tmpdir(), 'action-base-'));
  try {
    const git = (...args: string[]) =>
      execFileSync(
        'git',
        ['-c', 'user.name=test', '-c', 'user.email=test@example.invalid', ...args],
        { cwd, env: { PATH: process.env.PATH }, input: '', encoding: 'utf8' }
      ).trim();
    git('init', '-q');
    const tree = git('mktree');
    const start = git('commit-tree', tree, '-m', 'start');
    const target = git('commit-tree', tree, '-p', start, '-m', 'target');
    const head = git('commit-tree', tree, '-p', start, '-m', 'change');
    const merge = git('commit-tree', tree, '-p', target, '-p', head, '-m', 'test merge');
    git('update-ref', 'HEAD', merge);
    const output = join(cwd, 'output');
    function run(event: string, sha: string, prHead: string) {
      return spawnSync('bash', ['-eo', 'pipefail', '-c', baseStep!.run!], {
        cwd,
        env: {
          PATH: process.env.PATH,
          GITHUB_EVENT_NAME: event,
          GITHUB_SHA: sha,
          PR_HEAD: prHead,
          PUSH_BASE: start,
          GITHUB_OUTPUT: output,
        },
      }).status;
    }
    expect(run('pull_request', merge, head)).toBe(0);
    expect(run('pull_request', merge, target)).toBe(1);
    expect(run('pull_request', target, head)).toBe(1);
    expect(run('push', merge, '')).toBe(0);
    git('update-ref', 'HEAD', head);
    expect(run('pull_request', head, '')).toBe(1);
    expect(readFileSync(output, 'utf8')).toBe(`sha=${target}\nsha=${start}\n`);
  } finally {
    rmSync(cwd, { recursive: true, force: true });
  }
});
