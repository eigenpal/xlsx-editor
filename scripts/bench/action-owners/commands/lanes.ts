// The lanes of the command checks (`browser-checks.ts`): the two adapters run side by side, each
// in one lane, in the one browser of the run. A lane runs one piece of work at a time, so there
// are never more than two at once. An adapter that the input names again waits for its earlier
// turn in the same lane, because its page server takes one fixed port.

import { settleAll } from '../../action-routes/release.ts';
import type { PageAdapter } from './subjects.ts';

/**
 * Runs `work` once for each entry of `adapters`, with the index of the entry. A failure ends its
 * own lane only. Waits for every lane to end, then rejects with every error, so the caller
 * releases what the lanes share only after the last one stopped.
 */
export async function runLanes(
  adapters: readonly PageAdapter[],
  work: (adapter: PageAdapter, index: number) => Promise<void>
): Promise<void> {
  const lanes = new Map<PageAdapter, number[]>();
  for (const [index, adapter] of adapters.entries()) {
    const turns = lanes.get(adapter);
    if (turns) turns.push(index);
    else lanes.set(adapter, [index]);
  }
  await settleAll(
    [...lanes].map(async ([adapter, turns]) => {
      for (const index of turns) await work(adapter, index);
    })
  );
}
