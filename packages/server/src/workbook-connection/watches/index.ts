/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Authorized watches of a connected session (a candidate for server task 5.1): the watch hub of
 * one audit channel, its ports, messages and limits, and the reader of its client messages.
 */
export { createWatchHub } from './hub';
export { readWatchMessage } from './requests';
export * from './types';
