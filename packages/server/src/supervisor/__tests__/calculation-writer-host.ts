/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Install calculation handlers on the fake executor before the first launch.
// Each worker keeps its own writer. Other host tests keep their original inputs.
import type { WriterHandlers } from '../../workbook-writer/handlers';
import type { CapsuleHandlers } from '../capsule';
import { writerHost, type WriterHostOptions } from './writer-host';

interface CalculationHostOptions extends WriterHostOptions {
  readonly extra?: (worker: WriterHandlers) => Partial<CapsuleHandlers>;
}

export function calculationWriterHost({ extra, ...options }: CalculationHostOptions = {}) {
  const host = writerHost(options);
  const create = host.exec.handlers;
  if (typeof create !== 'function') throw Error('writer factory required');
  if (extra)
    host.exec.handlers = () => {
      const handlers = create();
      return { ...handlers, ...extra(host.workers.at(-1)!) };
    };
  return host;
}
