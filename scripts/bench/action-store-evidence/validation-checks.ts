// An empty entry only clears a value when the cell holds one. Compare the same paste over
// an absent cell and a stored number. ECMA-376 Part 1, 18.3.1.4 (x:c, CT_Cell) and
// 18.3.1.32 (x:dataValidation, CT_DataValidation, allowBlank and showErrorMessage).
import { EN_US } from '../../../packages/core/src/cascade/index.ts';
import { validationRefusal } from '../../../packages/core/src/editor/entry-validation.ts';
import { WorkbookDocumentStore } from '../../../packages/core/src/store/store/document-store.ts';
import type { WorkbookOp } from '../../../packages/core/src/store/store/ops.ts';
import { workbookIndex } from '../../../packages/core/src/store/workbook/workbook-index.ts';
import { consumerId, type StoreCase } from './kit.ts';

const CELLS = consumerId('editor/entry-validation.ts', 'excludedEntry', 'store.sheetIndex', 1);
const ENTRY = consumerId('editor/entry-validation.ts', 'validationRefusal', 'store.sheetIndex', 1);
export const VALIDATION_CONSUMERS = {
  [CELLS]: ['validationRefusal', 'sheetIndexBuilds'],
  [ENTRY]: ['validationRefusal', 'sheetIndexBuilds'],
};

const emptyEntry = (filled: boolean): StoreCase => ({
  check: filled ? 'store.validation.clear-number' : 'store.validation.already-blank',
  ids: [ENTRY, CELLS],
  books: [
    {
      sheets: [
        {
          name: 'Weights',
          rows: `<row r="2"><c r="${filled ? 'A2' : 'B2'}"><v>4</v></c></row>`,
          afterMerges:
            '<dataValidations count="1"><dataValidation type="decimal" operator="greaterThan" allowBlank="0" showErrorMessage="1" sqref="A2"><formula1>0</formula1></dataValidation></dataValidations>',
        },
      ],
    },
  ],
  expected: {
    result: filled ? ['data-validation', 'Weights!A2', 0] : ['unchanged', null, 0],
    work: { sheetIndexBuilds: 1, sheetIndexCells: 1 },
  },
  run([pkg], call) {
    const store = new WorkbookDocumentStore(pkg!);
    const target = { pkg: store.package, index: workbookIndex(store.package)!, store };
    const refused = call('validationRefusal', (op: WorkbookOp) =>
      validationRefusal(target, [op], EN_US)
    )({ op: 'setCellValue', sheet: 'Weights', ref: 'A2', value: { type: 'empty' } });
    return [refused?.code ?? 'unchanged', refused?.subject ?? null, store.revision];
  },
});

export const VALIDATION_CASES = [emptyEntry(false), emptyEntry(true)];
