/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Entry point of the worker bundle `gate.mjs`. It starts the gate at import, so only the bundle
 * imports it. The payload bundle `payload.mjs` lies beside it in the read-only bundle mount.
 */
import { processGateIo, runGate } from './gate';

runGate(processGateIo(new URL('./payload.mjs', import.meta.url)));
