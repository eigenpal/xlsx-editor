/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A probe around the real automation host, for the work checks of the runtime. It separates
// what the runtime sent from what the host did:
//
// - RECEIVED. Each request, and the operations of each request in the order that they arrive,
//   with the cells that their addresses name. The addresses are read with the parser of the
//   host (`core/src/automation/range-address.ts`), so `A00000001` is one cell, and an address
//   that the host refuses names none.
// - VALIDATED. The operations of each request that the real host read. The host plans the
//   operations in order and stops at the first refusal, so a refused request shows the prefix
//   that the host checked. The probe sees each read of an operation through a proxy of the
//   operation list; the host code stays as it ships.
// - EVALUATED. The cell values that the host resolved (`hostWork.values`), the counter of the
//   host that its own tests read.
//
// A fault, when given, changes what crosses the boundary: it is a test double of a faulty
// transport. The real host still applies each batch that the fault passes on.

import {
  openAutomationHost,
  type AutomationBatchRequest,
  type AutomationBatchResponse,
  type AutomationHost,
  type AutomationOperation,
} from '@xlsx-editor.dev/core/automation';
import { hostWork } from '../../../core/src/automation/host-memo.ts';
import { boundsCells, parseRangeAddress } from '../../../core/src/automation/range-address.ts';
import { createRuntime, type XlsxEditorServerRuntime } from '../runtime/runtime.ts';

/** What the probe counted. */
export interface ProbeCounts {
  /** The `execute` calls. */
  requests: number;
  /** The operation kinds of each request, in arrival order. */
  readonly operations: string[][];
  /** The cells that the range operations of all requests name. */
  receivedCells: number;
  /** For each request, how many of its operations the real host read. */
  readonly validated: number[];
  /** The cells that the range operations that the host read name. */
  validatedCells: number;
  /** The cell values that the host resolved. */
  valuesResolved: number;
  /** The requests that the host refused. */
  refusals: number;
  saves: number;
  disposals: number;
}

/** A faulty transport: it gets the request and the real host, and gives the response. */
export type ProbeFault = (
  request: AutomationBatchRequest,
  host: AutomationHost
) => AutomationBatchResponse;

/** The cells that `address` names, as the host reads it: 0 for an address that it refuses. */
export function cellsOf(address: unknown): number {
  const parsed = parseRangeAddress(address);
  return parsed.ok ? boundsCells(parsed.bounds) : 0;
}

function cellsOfOperation(operation: AutomationOperation): number {
  return 'address' in operation ? cellsOf(operation.address) : 0;
}

/** The runtimes that probes made, for `disposeProbes`. */
const made: XlsxEditorServerRuntime[] = [];

/** Dispose each runtime that a probe made. Use it in `afterEach`. */
export function disposeProbes(): void {
  for (const runtime of made.splice(0)) runtime.dispose();
}

/** A real host over `bytes`, behind a probe, and a runtime over it. */
export function probeRuntime(
  bytes: Uint8Array,
  options: { fault?: ProbeFault; save?: boolean } = {}
): { runtime: XlsxEditorServerRuntime; counts: ProbeCounts; host: AutomationHost } {
  const opened = openAutomationHost(bytes);
  if (!opened.ok) throw new Error('the probe workbook did not open');
  const host = opened.host;
  const counts: ProbeCounts = {
    requests: 0,
    operations: [],
    receivedCells: 0,
    validated: [],
    validatedCells: 0,
    valuesResolved: 0,
    refusals: 0,
    saves: 0,
    disposals: 0,
  };
  // The position of each operation of the current request, and the positions the host read.
  let positions = new Map<unknown, number>();
  let read = new Set<number>();
  // The real host, with each read of an operation recorded. A fault gets this host, so an
  // operation that it passes on is recorded at its position in the request of the runtime.
  const watched: AutomationHost = {
    capabilities: host.capabilities,
    revision: () => host.revision(),
    execute(request) {
      const operations = new Proxy(request.operations as AutomationOperation[], {
        get(target, key, receiver) {
          const value: unknown = Reflect.get(target, key, receiver);
          const at = positions.get(value);
          if (typeof key === 'string' && at !== undefined) read.add(at);
          return value;
        },
      });
      const before = hostWork.values;
      const response = host.execute({ ...request, operations });
      counts.valuesResolved += hostWork.values - before;
      return response;
    },
    save: () => host.save(),
    dispose: () => host.dispose(),
  };
  const probe: AutomationHost = {
    capabilities: Object.freeze({
      document: host.capabilities.document,
      save: options.save ?? host.capabilities.save,
    }),
    revision: () => host.revision(),
    execute(request) {
      counts.requests += 1;
      counts.operations.push(request.operations.map((operation) => operation.op));
      for (const operation of request.operations)
        counts.receivedCells += cellsOfOperation(operation);
      positions = new Map(request.operations.map((operation, at) => [operation, at]));
      read = new Set();
      const response = options.fault ? options.fault(request, watched) : watched.execute(request);
      counts.validated.push(read.size);
      for (const at of read) counts.validatedCells += cellsOfOperation(request.operations[at]!);
      if (response?.ok !== true) counts.refusals += 1;
      return response;
    },
    save() {
      counts.saves += 1;
      return host.save();
    },
    dispose() {
      counts.disposals += 1;
      host.dispose();
    },
  };
  const runtime = createRuntime(probe);
  made.push(runtime);
  return { runtime, counts, host };
}
