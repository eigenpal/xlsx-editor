/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The gate releases the editable payload only inside the workbook worker.
// Each run owns one writer. Neither the journal nor an open runs calculations.
import { DESIGN_RESIDENCY_PROFILE } from '../residency/limits';
import { writerHandlers } from '../workbook-writer/handlers';
import { capsuleRun, CAPSULE_TRANSPORT_LIMITS } from './capsule-payload';

export const run: ReturnType<typeof capsuleRun> = (control) => {
  const handlers = writerHandlers({
    maxInputBytes: CAPSULE_TRANSPORT_LIMITS.channels.job.maxBodyBytes,
    maxPageBytes: CAPSULE_TRANSPORT_LIMITS.channels.edit.pageBytes,
    maxChunkBytes: DESIGN_RESIDENCY_PROFILE.ioChunkBytes,
  });
  return capsuleRun(handlers)(control);
};
