// Exercise the action comparison step with a branch that predates the current base.
import { expect, test } from 'bun:test';
import { execFileSync, spawnSync } from 'node:child_process';
import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

type Step = { id?: string; if?: string; env?: Record<string, string>; run?: string };
const workflow = Bun.YAML.parse(
  readFileSync(join(import.meta.dir, '../../.github/workflows/ci.yml'), 'utf8')
) as { jobs: { checks: { steps: Step[] } } };
const steps = workflow.jobs.checks.steps;
const baseStep = steps.find((step) => step.id === 'action_base');

test('the policy and browser jobs compare against the same base', () => {
  expect(baseStep?.if).toBe("matrix.check == 'policy' || matrix.check == 'e2e'");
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
