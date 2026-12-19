/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Faulty transports and readers for the answer check tests: each fault changes one answer of the
// real host, and each reader asks the host directly, with no runtime between.

import type {
  AutomationBatchResponse,
  AutomationHost,
  AutomationRangeRead,
} from '@xlsx-editor.dev/core/automation';
import { isXlsxEditorError, type RequestContext } from '../index.ts';
import type { ProbeFault } from './probe-host.ts';

export const MISMATCH = 'GeneralException sync.response-mismatch';

/** A transport that changes the answer to request `n` (from 1), and passes the others. */
export function onRequest(
  n: number,
  change: (response: AutomationBatchResponse) => unknown
): ProbeFault {
  let count = 0;
  return (request, host) => {
    count += 1;
    const response = host.execute(request);
    return (count === n ? change(response) : response) as AutomationBatchResponse;
  };
}

/** The answer with results `a` and `b` swapped. */
export const swap =
  (a: number, b: number) =>
  (response: AutomationBatchResponse): AutomationBatchResponse => {
    const results = [...response.results];
    [results[a], results[b]] = [results[b]!, results[a]!];
    return { ...response, results };
  };

/** The answer with the value of result `at` changed by `patch`. */
export const patchValue =
  (at: number, patch: Record<string, unknown>) =>
  (response: AutomationBatchResponse): AutomationBatchResponse => {
    const results = [...response.results];
    const result = results[at] as { value: object };
    results[at] = { status: 'ok', value: { ...result.value, ...patch } as never };
    return { ...response, results };
  };

export async function outcomeOf(sync: Promise<unknown>): Promise<string> {
  try {
    await sync;
    return 'ok';
  } catch (error) {
    if (!isXlsxEditorError(error)) throw error;
    return `${error.code} ${error.debugInfo.innerError?.code ?? '-'}`;
  }
}

/** Whether a loaded property is readable. */
export function loaded(read: () => unknown): boolean {
  try {
    read();
    return true;
  } catch {
    return false;
  }
}

/** The value of `A1` of each worksheet of `names` in the host, read with no runtime. */
export function hostValues(host: AutomationHost, names = ['Data', 'My Sheet']): unknown[] {
  const response = host.execute({
    operations: names.map((name) => ({
      op: 'readRange' as const,
      sheet: { name },
      address: 'A1',
      values: true,
    })),
  });
  return response.results.map((result) =>
    result.status === 'ok' ? (result.value as AutomationRangeRead).values![0]![0] : result
  );
}

export const sheets = (context: RequestContext) => context.workbook.worksheets;
