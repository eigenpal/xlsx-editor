// The generated inputs of the route checks. Each build gives the same bytes, so a digest names
// the input of a check. Nothing in them comes from a private workbook.
//
// The content, by ECMA-376 Part 1:
// - A1 holds a number with the default cell format 0. The default format has no `x:protection`
//   child, so the cell is locked (`x:protection/@locked`, 18.8.33, `CT_CellProtection`, default
//   true). Bold is the font property `x:b` (18.8.2, `CT_BooleanProperty`).
// - B1 holds a number with cell format 1, whose `x:protection/@locked` is 0: an unlocked cell.
// - The protected variant adds `x:sheetProtection` (18.3.1.85, `CT_SheetProtection`) with
//   `@sheet="1"`. Its `@formatCells` is absent, so the schema default `true` applies: formatting
//   cells is not allowed while the sheet is protected.

import { createHash } from 'node:crypto';
import { buildXlsx, c, row } from '../../fixtures/builder.ts';
import { openModeOf, pressOf, setupOf, type RouteCase } from './cases.ts';
import { A1_VALUE, A2_VALUE, B1_VALUE, ROUTE_SHEET, setupToken } from './inputs.ts';
import type { SetupEdit } from './page/probe.ts';
import type { RouteState } from './types.ts';

export {
  A1_VALUE,
  B1_VALUE,
  FORMAT_TARGET,
  ROUTE_SHEET,
  SETUP_VALUE,
  UNLOCKED_TARGET,
} from './inputs.ts';

/** The variants of the generated workbook. */
export type RouteWorkbook = 'plain' | 'protected';

/** The bytes of one variant. */
export function routeWorkbook(variant: RouteWorkbook): Uint8Array {
  return buildXlsx({
    sheets: [
      {
        name: ROUTE_SHEET,
        rows:
          row(1, [c('A1', A1_VALUE), c('B1', B1_VALUE, { s: 1 })]) + row(2, [c('A2', A2_VALUE)]),
        ...(variant === 'protected' ? { beforeMerges: '<sheetProtection sheet="1"/>' } : {}),
      },
    ],
    styles: {
      cellXfs: [
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection locked="0"/></xf>',
      ],
    },
  });
}

/** SHA-256, in hexadecimal, over the bytes and the tokens of one check. */
export function inputDigest(bytes: Uint8Array, tokens: readonly string[]): string {
  const hash = createHash('sha256');
  hash.update(bytes);
  for (const token of tokens) hash.update(`\u0000${token}`);
  return hash.digest('hex');
}

/** Everything that a check feeds the page: the bytes, the setup and the chord it presses. */
export interface RouteInput {
  readonly variant: RouteWorkbook;
  /** The setup edit, the same object that the page performs, or null. */
  readonly setup: SetupEdit | null;
  readonly target: 'A1' | 'B1';
  readonly openMode: 'edit' | 'view';
  /** The browser chord of a key route, `pressOf(binding)`; null for a toolbar route. */
  readonly press: string | null;
  /** The tokens of the digest after the bytes, in order. */
  readonly tokens: readonly string[];
}

/** The workbook variant of a state. */
export const variantOf = (state: RouteState): RouteWorkbook =>
  state === 'protected' ? 'protected' : 'plain';

/**
 * The input of one case in one state. Throws when a key case's `press` is not the chord that
 * its binding names: the runner presses `press`, and the digest holds it, so a changed chord
 * changes the digest and a press that differs from the binding cannot run.
 */
export function routeInput(state: RouteState, rc: RouteCase): RouteInput {
  let press: string | null = null;
  if (rc.source === 'key') {
    press = pressOf(rc.binding);
    if (rc.press !== press)
      throw new Error(`case ${rc.check} presses another chord than its binding`);
  } else if (rc.press !== undefined) throw new Error(`toolbar case ${rc.check} names a chord`);
  const { setup, target } = setupOf(state, rc);
  const openMode = openModeOf(state, rc);
  return {
    variant: variantOf(state),
    setup,
    target,
    openMode,
    press,
    tokens: [
      state,
      rc.check,
      rc.source,
      rc.binding,
      press ?? '-',
      rc.action,
      setupToken(setup),
      target,
      rc.fault ?? '-',
      rc.control ?? '-',
      openMode,
    ],
  };
}

/** The input digest of one case: `inputDigest` over its variant's bytes and its tokens. */
export function routeInputDigest(state: RouteState, rc: RouteCase, bytes?: Uint8Array): string {
  const input = routeInput(state, rc);
  return inputDigest(bytes ?? routeWorkbook(input.variant), input.tokens);
}
