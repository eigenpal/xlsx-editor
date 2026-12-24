/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// CELL and INFO (ECMA-376 Part 1, 18.17.7.34 and 18.17.7.168)
// can request information outside the workbook. Only use facts from
// this calculation and its pinned source. Never query the host.
import { columnLetters } from '@xlsx-editor.dev/core/store';
import { errorValue, numberResult, unsupported } from '../../formula/formula-values';
import { eager, MANY, ONE, type FunctionContext, type FunctionEntry } from '../functions/table';
import type { StackValue } from '../evaluate';

const refuse = (name: string) => unsupported('function-not-calculated', name);
const host = new Set([
  'directory',
  'memavail',
  'memused',
  'numfile',
  'origin',
  'osversion',
  'release',
  'system',
  'totmem',
]);
const styles = new Set([
  'color',
  'filename',
  'format',
  'parentheses',
  'prefix',
  'protect',
  'width',
]);

function result(text: string, context: FunctionContext): StackValue {
  context.counter.text(text.length);
  return { kind: 'string', text };
}

const info = eager(1, 1, ONE, ([arg], context): StackValue => {
  if (arg?.kind === 'error' || arg?.kind === 'unsupported') return arg;
  if (arg?.kind !== 'string') return refuse('INFO');
  context.counter.step(arg.text.length);
  const key = arg.text.toLowerCase();
  if (host.has(key)) return refuse('INFO');
  if (key !== 'recalc') return errorValue('#VALUE!');
  // x:calcPr/@calcMode (CT_CalcPr, 18.2.2) is checked before dispatch.
  if (context.mode === 'manual') return result('Manual', context);
  // autoNoTable also uses automatic calculation (ST_CalcMode, 18.18.4).
  if (context.mode === 'auto' || context.mode === 'autoNoTable')
    return result('Automatic', context);
  return refuse('INFO');
});

const cell = eager(
  1,
  2,
  (i) => (i === 0 ? 'one' : 'many'),
  ([category, arg], context): StackValue => {
    if (category?.kind === 'error' || category?.kind === 'unsupported') return category;
    if (arg?.kind === 'unsupported' || arg?.kind === 'error') return arg;
    if (category?.kind !== 'string') return refuse('CELL');
    context.counter.step(category.text.length);
    const key = category.text.toLowerCase();
    // An omitted reference depends on the most recent edit in the host.
    if (!arg || arg.kind === 'array' || !context.references || styles.has(key))
      return refuse('CELL');
    if (arg.kind !== 'reference') return errorValue('#VALUE!');
    const area = arg.areas[0];
    if (!area || arg.areas.length !== 1) return refuse('CELL');
    const { top, left } = area;
    switch (key) {
      case 'row':
        return numberResult(top + 1);
      case 'col':
        return numberResult(left + 1);
      case 'address':
        return result('$' + columnLetters(left + 1) + '$' + (top + 1), context);
      case 'contents':
      case 'type': {
        // Use only the upper left cell. Implicit intersection with the
        // formula row would select a different position in a range.
        const value = context.references.scalar({
          kind: 'reference',
          sheet: arg.sheet,
          areas: [{ ...area, right: left, bottom: top }],
        });
        if (value.kind === 'unsupported') return value;
        if (key === 'contents') return value.kind === 'empty' ? numberResult(0) : value;
        if (value.kind === 'empty') return result('b', context);
        if (value.kind !== 'string') return result('v', context);
        const formula = context.references.inspectFormula?.(arg.sheet, top, left);
        if (formula === undefined) return refuse('CELL');
        return result(formula === null ? 'l' : 'v', context);
      }
      default:
        return refuse('CELL');
    }
  }
);

// PHONETIC (18.17.7.251) reads the upper left string item. Neither
// cached text nor a guessed pronunciation establishes an annotation.
const phonetic = eager(1, 1, MANY, ([arg], context): StackValue => {
  if (arg?.kind === 'error' || arg?.kind === 'unsupported') return arg;
  if (arg?.kind !== 'reference') return refuse('PHONETIC');
  if (arg.areas.length > 1) return errorValue('#N/A');
  const area = arg.areas[0];
  if (!area) return refuse('PHONETIC');
  const text = context.references?.phonetic?.(arg.sheet, area.top, area.left);
  return text === undefined ? refuse('PHONETIC') : { kind: 'string', text };
});

export const environmentEntries: ReadonlyMap<string, FunctionEntry> = new Map([
  ['CELL', cell],
  ['INFO', info],
  ['PHONETIC', phonetic],
]);
