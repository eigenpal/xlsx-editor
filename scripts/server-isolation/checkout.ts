// Current revision and uncommitted changes for controlled study acceptance. A failed check
// cannot provide either a clean checkout or a matching revision.
import { spawnSync } from 'node:child_process';

export interface Checkout {
  readonly commit: string | null;
  readonly dirty: boolean;
}

export function checkout(): Checkout {
  const git = (args: string[]) =>
    spawnSync('git', args, { encoding: 'utf8', timeout: 30_000, maxBuffer: 1024 * 1024 });
  const head = git(['rev-parse', '--verify', 'HEAD']);
  const commit =
    head.status === 0 && /^[0-9a-f]{40}\n?$/.test(head.stdout) ? head.stdout.trim() : null;
  const status = git(['status', '--porcelain', '--untracked-files=normal']);
  return { commit, dirty: status.status !== 0 || status.stdout.trim() !== '' };
}
