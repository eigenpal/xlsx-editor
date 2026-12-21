/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A caller can keep a decision handle forever. After release, the handle must not keep the
// snapshot descriptors, the grant record or the job alive. The negative control keeps the
// decision live and shows that the same check sees the descriptor retained.

import { expect, test } from 'bun:test';
import { createHostAuthority } from '../authority.ts';
import { ManualClock, countingRandom, digest, value } from './support.ts';

function scenario(release: boolean) {
  const authority = createHostAuthority({ clock: new ManualClock(), random: countingRandom() });
  const document = value(authority.registerDocument('t'));
  const source = value(authority.registerSource('t'));
  const descriptor = value(
    authority.publishSnapshot('t', source, {
      columns: [{ id: 'a', type: 'text' }],
      rowCount: 1,
      digest: digest('a'),
    })
  );
  const token = value(
    authority.issueGrant({
      tenant: 't',
      principal: 'u',
      scope: {
        document,
        operations: ['workbook.read'],
        sources: [{ source, operations: ['source.read'] }],
      },
      expiresAt: 2_000_000,
    })
  ).token;
  const handle = value(
    authority.gate.admit(token, {
      document,
      operation: 'workbook.read',
      sources: [{ source, operation: 'source.read' }],
    })
  );
  if (release) {
    authority.gate.release(handle);
    value(authority.disposeTenant('t'));
  }
  return { authority, handle, descriptor: new WeakRef(descriptor) };
}

async function collect(): Promise<void> {
  for (let i = 0; i < 8; i += 1) {
    await new Promise((resolve) => setTimeout(resolve, 2));
    Bun.gc(true);
  }
}

test('a released handle keeps no snapshot descriptor alive', async () => {
  const released = scenario(true);
  const live = scenario(false);
  await collect();
  expect(released.descriptor.deref()).toBeUndefined();
  expect(released.authority.counters().activeReferences).toBe(0);
  expect(released.authority.gate.confirm(released.handle, 'execution').ok).toBe(false);
  // Negative control: a live decision keeps its pinned descriptor.
  expect(live.descriptor.deref()).toBeDefined();
  expect(live.authority.counters().activeReferences).toBe(1);
});
