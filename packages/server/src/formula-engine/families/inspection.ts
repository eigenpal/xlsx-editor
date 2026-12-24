/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Workbook order comes from x:sheets (CT_Sheets, 18.2.20) and x:sheet
// (CT_Sheet, 18.2.19). Inspect the presence and text of x:f (CT_CellFormula,
// 18.3.1.40) independently of x:v (18.3.1.96). A self reference for text
// must not create a value cycle. See writer-inspection.test.ts.
import { formulaEditText, MAX_FORMULA_LENGTH, sheetNameKey } from '@xlsx-editor.dev/core/store';
import { booleanValue, errorValue, numberResult, unsupported } from '../../formula/formula-values';
import type { StackValue } from '../evaluate';
import { eager, MANY, type FunctionEntry } from '../functions/table';

const refuse = (name: string) => unsupported('function-not-calculated', name);

function inspect(name: 'ISFORMULA' | 'FORMULATEXT'): FunctionEntry {
  return eager(1, 1, MANY, ([arg], context): StackValue => {
    if (arg?.kind === 'unsupported' || arg?.kind === 'error') return arg;
    if (arg?.kind === 'array') return refuse(name);
    if (arg?.kind !== 'reference') return errorValue('#VALUE!');
    const area = arg.areas[0];
    if (!area || arg.areas.length !== 1) return refuse(name);
    // One text from the upper left of a range. A Boolean array needs
    // separate evidence for every position. Do not select just one.
    if (name === 'ISFORMULA' && (area.top !== area.bottom || area.left !== area.right))
      return refuse(name);
    const cell = context.references?.inspectFormula?.(arg.sheet, area.top, area.left);
    if (cell === undefined) return refuse(name);
    if (name === 'ISFORMULA') return booleanValue(cell !== null);
    if (!cell) return errorValue('#N/A');
    if (cell.protected || (cell.type !== 'normal' && cell.type !== 'shared') || !cell.text)
      return refuse(name);
    if (cell.text.length > MAX_FORMULA_LENGTH) return errorValue('#N/A');
    context.counter.step(cell.text.length);
    const text = '=' + formulaEditText(cell.text);
    context.counter.text(text.length);
    return { kind: 'string', text };
  });
}

function sheet(name: 'SHEET' | 'SHEETS'): FunctionEntry {
  return eager(0, 1, MANY, (args, context): StackValue => {
    const order = context.references?.order;
    if (!order || !context.position) return refuse(name);
    const arg = args[0];
    if (arg?.kind === 'unsupported' || arg?.kind === 'error') return arg;
    if (arg?.kind === 'array') return refuse(name);
    if (name === 'SHEETS') {
      if (!args.length) return numberResult(order.count);
      if (arg?.kind !== 'reference') return errorValue('#REF!');
      return arg.areas.length === 1 ? numberResult(1) : refuse(name);
    }
    if (arg?.kind === 'string') {
      context.counter.step(1 + arg.text.length);
      const index = order.named(sheetNameKey(arg.text));
      if (index === null) return refuse(name);
      return index === undefined ? errorValue('#N/A') : numberResult(index + 1);
    }
    if (args.length && (arg?.kind !== 'reference' || arg.areas.length !== 1)) return refuse(name);
    const index = order.position(arg?.kind === 'reference' ? arg.sheet : context.position.sheet);
    return index === undefined ? refuse(name) : numberResult(index + 1);
  });
}

export const inspectionEntries: ReadonlyMap<string, FunctionEntry> = new Map([
  ['ISFORMULA', inspect('ISFORMULA')],
  ['FORMULATEXT', inspect('FORMULATEXT')],
  ['SHEET', sheet('SHEET')],
  ['SHEETS', sheet('SHEETS')],
]);
