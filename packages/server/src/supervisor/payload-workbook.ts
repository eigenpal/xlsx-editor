/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Only this payload opens the workbook in the connected read path. The gate loads it after
 * release into the worker envelope (server design, section 6). Allocate the state on each
 * run, so two runs never share the current workbook or its counters.
 */
import { DEFAULT_WORKBOOK_ACCESS_LIMITS } from '../workbook-access/limits';
import { workbookHandlers } from '../workbook/handlers';
import { snapshotReader } from '../workbook/snapshot-reader';
import { capsuleRun, CAPSULE_TRANSPORT_LIMITS } from './capsule-payload';

export const run: ReturnType<typeof capsuleRun> = (control) => {
  const handlers = workbookHandlers(snapshotReader, {
    maxInputBytes: DEFAULT_WORKBOOK_ACCESS_LIMITS.maxUploadBytes,
    maxPageBytes: CAPSULE_TRANSPORT_LIMITS.channels.edit.pageBytes,
  });
  return capsuleRun(handlers)(control);
};
