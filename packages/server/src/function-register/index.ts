/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The versioned function register of the server (server-workbook-calculation task 4.1). Internal
// to the server: the package entry exports nothing of it. It grants no capability. The engine
// (`formula-engine/functions`) keeps its own handler table; the check script keeps the two equal for
// the first set, and a later task can ask the register before it runs a handler. How to add proof,
// change the table and integrate the register: scripts/function-register/README.md.
import { EVIDENCE, INAPPLICABLE } from './evidence/index';
import { INVENTORY } from './inventory';
import { buildRegister, type Register } from './register';
import { SIGNATURES } from './signatures';

export { coverageReport, coverageText, type CoverageReport } from './coverage';
export { INVENTORY, INVENTORY_SHA256, REGISTER_VERSION } from './inventory';
export { INVESTIGATIONS, PRESERVED_PREFIXES, STORED_HELPERS } from './investigations';
export { buildRegister, registerProblems, requiredKinds, type Register } from './register';
export type * from './types';

/** The register of this version, with every committed signature and evidence record. */
export const FUNCTION_REGISTER: Register = buildRegister({
  inventory: INVENTORY,
  signatures: SIGNATURES,
  evidence: EVIDENCE,
  inapplicable: INAPPLICABLE,
});
