/**
 * The rows of the support matrix for the formula bar: the content field, which edits the
 * active cell, and the name box, which selects a typed reference. `support-matrix.ts` lists
 * them in its order; the rules of that file hold here.
 */

import type { SupportFeature } from './support-matrix.ts';

const CORE = 'packages/core/src';

export const FORMULA_BAR_FEATURES: readonly SupportFeature[] = [
  {
    id: 'editing.formula-bar',
    name: 'Formula bar input',
    category: 'editing',
    status: 'partial',
    notes:
      'The formula bar and cell editor hide storage prefixes when the input reader can restore the exact formula text. Typing in the content field of the formula bar edits the active cell. The grid shows the same text as you type. Enter, Tab, Shift+Enter, and Shift+Tab commit and move, and Escape cancels. Alt+Enter adds a line break. A refused commit keeps the text in the field and shows the reason. Text for an active cell in a hidden row or column is refused with `hidden-entry`. An input method composes with no early commit. A text with more than one line shows a line count. A press on it, or on the gap beside the field, puts the caret at the end of the shown line, in view. With Shift, while the field has the keyboard, the press extends the text selection. The field is read-only in view mode. For a formula cell, the field shows a direct `x:f` first. Else it reads the `mc:AlternateContent` wrappers in document order: in each, `mc:Fallback` first, then each `mc:Choice`. A shared formula child in a branch shows the formula of its master, moved to the child, when the master holds its `x:f` directly. A cell with an empty `x:f` has no formula text, so the field shows the value. No reference measures which wrapped formula a consumer reads (approximation "Wrapped formula values"). The field shows a cell text of more than 65,536 UTF-16 code units shortened and read-only, with a note. F2 in the grid edits the cell. An edit applies only a text of at most 32,767 UTF-16 code units, the limit of a cell value.',
    evidence: {
      approximations: ['wrapped-formula-values'],
      saveVerified: ['basic-values'],
      tests: [
        `${CORE}/editor/__tests__/formula-bar-edit.test.ts`,
        `${CORE}/editor/__tests__/several-ranges.test.ts`,
        `${CORE}/editor/__tests__/stale-notice.test.ts`,
        'packages/react/src/__tests__/formula-bar.test.tsx',
      ],
    },
  },
  {
    id: 'editing.formula-point-mode',
    name: 'Point to cells while you type a formula',
    category: 'editing',
    status: 'unsupported',
    notes:
      'A press on a cell while you type a formula does not insert a reference. It commits the edit, or shows why the edit cannot commit. Type the reference instead.',
    evidence: {
      tests: [
        `${CORE}/editor/__tests__/formula-bar-edit.test.ts`,
        `${CORE}/editor/__tests__/cell-editing.test.ts`,
      ],
    },
  },
  {
    id: 'viewer.name-box',
    name: 'Name box: go to a cell, a range, or a defined name',
    category: 'viewer',
    status: 'supported',
    notes:
      'Enter in the name box selects a typed cell, range, whole columns, or whole rows, with an optional sheet name, in any letter case. A defined name goes to its range when its text is one reference with a sheet name; another defined name is refused with `go-to-name`. A sheet that is not a visible worksheet is refused with `go-to-sheet`, and other text with `go-to-reference`. Several references, space delimited (`B2:C4 E5` or `A:A C:C`), select those ranges on the shown sheet. A sheet name with a space cannot be one of them. More than `MAX_SELECTION_RANGES` references are refused with `too-many-ranges`. With several ranges selected, the name box shows the active cell, and Enter with no typed text keeps every range.',
    evidence: {
      tests: [
        `${CORE}/editor/__tests__/formula-bar-edit.test.ts`,
        'packages/react/src/__tests__/formula-bar.test.tsx',
      ],
    },
  },
];

export const FORMULA_ENTRY: SupportFeature = {
  id: 'editing.formulas',
  name: 'Enter formulas',
  category: 'editing',
  status: 'supported',
  notes:
    'The formula (`x:f`) is stored with no cached value (`x:v`). Formula references and defined names treat `A03` and `A3` as the same cell. An edit to a shared formula master unshares its children. When the `x:f` of a child is inside `mc:AlternateContent` in its cell, an edit or a clear of its master is refused. A clear that also clears that child is refused with `cell-alternate-content`, as is any edit of a cell with a formula there. Typed and pasted calls accept predefined names from ECMA-376 Part 1, 18.17.7 and checked local expressions. Checked calls include `XLOOKUP`, `IFNA`, `UNIQUE` and `TEXTSPLIT`. Entry stores `FILTER` and `SORT` with the `_xlfn._xlws.` prefix. A single formula can consume an array. The editor does not write spill cells. Local expressions include `LET`, direct `LAMBDA` calls, `ISOMITTED` for a parameter and literal callbacks in `MAP`, `BYROW`, `BYCOL`, `MAKEARRAY`, `REDUCE` and `SCAN`. You can enter `DBCS`, `EUROCONVERT`, `ENCODEURL`, `FILTERXML`, `TEXTJOIN`, `REGEXTEST`, `REGEXEXTRACT` and `REGEXREPLACE` with all required arguments. `FORECAST.ETS`, `FORECAST.ETS.CONFINT`, `FORECAST.ETS.SEASONALITY` and `FORECAST.ETS.STAT` accept observation and timeline arguments. `FORMATNUMBER`, `ENTITY`, `FIELDVALUE` and `VALUETOTEXT` accept checked arguments. Field calls such as `(1).SetFields("Cost",3).HasField("Cost")` keep the receiver separate from the field name. A cell with unverified value metadata cannot supply a result. A calculated `#FIELD!` can be saved. `GROUPBY` and `PIVOTBY` accept a checked aggregate or a literal callback. The editor stores each prefix once. A connected calculation reads sheet positions, counts hidden sheets and inspects a single formula. It withholds formula text on protected sheets. A range in `FORMULATEXT` selects its upper left cell. The limit is 126 variables or parameters per definition. Only ASCII letters match without regard to case. The editor refuses other calls with `unsupported-function`. A recognized spelling alone gives no calculation support. A formula that the workbook holds keeps its stored text.',
  evidence: {
    saveVerified: ['basic-values', 'formulas'],
    tests: [
      `${CORE}/store/__tests__/formula-edits.test.ts`,
      `${CORE}/editor/__tests__/clipboard-cases.test.ts`,
      `${CORE}/store/__tests__/formula-scan.test.ts`,
      `${CORE}/editor/__tests__/cell-editing.test.ts`,
      `${CORE}/store/formula/__tests__/tokenizer.test.ts`,
      `${CORE}/store/formula/__tests__/binding-input.test.ts`,
      `${CORE}/store/formula/__tests__/encoding-input.test.ts`,
      `${CORE}/store/formula/__tests__/pattern-input.test.ts`,
      `${CORE}/store/formula/__tests__/currency-input.test.ts`,
      `${CORE}/store/formula/__tests__/group-input.test.ts`,
      `${CORE}/store/formula/__tests__/forecast-input.test.ts`,
      `${CORE}/store/formula/__tests__/field-input.test.ts`,
      `${CORE}/store/formula/__tests__/extension-input.test.ts`,
      `packages/server/src/workbook-calculation/__tests__/entered-inspection.test.ts`,
      `packages/server/src/workbook-calculation/__tests__/writer-inspection.test.ts`,
      'packages/server/src/workbook-calculation/__tests__/entered-extensions.test.ts',
      'packages/server/src/workbook-calculation/__tests__/entered-fields.test.ts',
      'packages/server/src/workbook-source/__tests__/values.test.ts',
    ],
  },
};
