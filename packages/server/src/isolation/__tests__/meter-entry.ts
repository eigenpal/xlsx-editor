/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The entry that `meter.test.ts` compiles twice, with the test-only meter switch on and off, so
// the tests run the code that each build keeps. Test-only.
import { type ExecutorDeps, LinuxExecutor } from '../executor';
import { nodeClock, nodeScheduler } from '../node-host';
import { FAST, type FakeWorld, testConfig } from './fake-host';

export { FakeWorld, sleep } from './fake-host';

export function meteredExecutor(
  world: FakeWorld,
  onWorkerMeter?: ExecutorDeps['onWorkerMeter']
): LinuxExecutor {
  return new LinuxExecutor(testConfig(FAST), {
    host: world.host(),
    cgroupFs: world.cgroupFs(),
    files: world.staging(),
    clock: nodeClock,
    scheduler: nodeScheduler,
    arch: 'x64',
    ...(onWorkerMeter ? { onWorkerMeter } : {}),
  });
}

export { runGate } from '../gate';
export { TEST_MODE_RESIDENT } from '../test-payload';
