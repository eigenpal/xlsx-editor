/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual writer calculations with a saved and reopened result. Refusals give no evidence.
// These cases have no reviewed signature or mode. They can support partial status only.
import type { CaseKind, EvidenceRecord } from '../types';

export function reviewed(
  file: string,
  sha256: string,
  cases: readonly (readonly [string, CaseKind, string])[]
): EvidenceRecord[] {
  return cases.map(([name, kind, title]) => ({
    name,
    kind,
    signature: null,
    mode: null,
    result: 'pass',
    test: { file, title, sha256 },
  }));
}
