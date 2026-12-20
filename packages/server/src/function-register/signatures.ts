/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The reviewed signatures of the function register (server-workbook-calculation tasks 4.1 and 4.7;
// `functions.md`, "Assign work by signature"). Empty at register version 1: no signature has been
// reviewed against its subclause, so no entry can be `verified`.
//
// To add one, read the subclause in the local standard (or the committed evidence of an extension),
// write the argument counts, the optional positions and the modes that need separate evidence,
// and cite the source. Never copy the counts of a handler table or of an extracted parameter list
// without that review: the written grammar and the parameter tables of one subclause can disagree.
// For example:
//
//   ['ROUND', [{ id: 'default', source: '18.17.7.278', minArgs: 2, maxArgs: 2, optional: [],
//     modes: ['default'], review: null }]],
import type { Signature } from './types';

/** Reviewed signatures by the identifier as the register spells it. */
export const SIGNATURES: ReadonlyMap<string, readonly Signature[]> = new Map();
