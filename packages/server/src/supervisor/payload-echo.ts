/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The production capsule payload entry, before the writer step (design section 6). It registers
 * no application handler: the built-in bounded echo works, and `compute`, `checkpoint` and
 * `restore` refuse as `unsupported`. Build it as one Node.js ESM bundle and pin its SHA-256 as the
 * executor's payload bundle. The writer step adds its handlers in its own entry.
 */
import { capsuleRun } from './capsule-payload';

export const run = capsuleRun({});
