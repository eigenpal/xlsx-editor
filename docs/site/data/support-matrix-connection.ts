import type { SupportFeature } from './support-matrix.ts';

const CORE = 'packages/core/src';
const CALCULATION = 'packages/server/src/workbook-calculation/__tests__';
const ENGINE = 'packages/server/src/formula-engine';

export const CONNECTION_FEATURES: readonly SupportFeature[] = [
  // One row for each function group that a connected session calculates. The page
  // `connected-editing.mdx` lists every name. A new group adds a row here and a line there.
  {
    id: 'editing.connected-conditions',
    name: 'Conditional counts, sums and averages',
    category: 'editing',
    status: 'partial',
    notes:
      'An explicit calculation evaluates `AVERAGEIF`, `AVERAGEIFS`, `COUNTIF`, `COUNTIFS`, `SUMIF` and `SUMIFS` on the server. Conditions can use whole numbers, text, wildcards and logical values. An exact code such as `"B12"` can start with an ASCII letter and contain only ASCII letters and digits. It matches `b12` and skips `B012`. In a text column, exact conditions can also match `"INV-2024-01"` and `"1 to 30"`. These comparisons stay unresolved for numbers and logical values. A comparison with a decimal in text stays unresolved. A condition also stays unresolved when the precision of a calculated decimal can change the result. A text condition over text outside ASCII stays unresolved. So does a number condition over text with a digit. A selected text in the range to add also leaves the result unresolved. `COUNTIF`, `SUMIF` and `SUMIFS` stay unresolved when an empty cell can change the result. `COUNTIFS` and `AVERAGEIFS` treat an empty cell as 0. A formula over the calculation limit of 200,000 steps gets no result and has a separate notice. Another explicit calculation tries it again with the same limit. A formula that changes without an edit can then have no result in that calculation. Conditional functions share the reads of ranges with the same columns and first row. `MAXIFS` and `MINIFS` are not calculated.',
    docsLink: '/docs/connected-editing',
    evidence: {
      tests: [
        `${CALCULATION}/writer-criteria.test.ts`,
        `${CALCULATION}/writer-work-limit.test.ts`,
        `${CALCULATION}/writer-turns.test.ts`,
        `${CALCULATION}/writer-decimals.test.ts`,
        `${CALCULATION}/writer-resized.test.ts`,
        `${CALCULATION}/writer-shape.test.ts`,
        `${CALCULATION}/writer-dependencies.test.ts`,
        `${ENGINE}/criteria/__tests__/conditional.test.ts`,
        `${ENGINE}/criteria/__tests__/criteria-modes.test.ts`,
      ],
    },
  },
  {
    id: 'editing.connected-lookups',
    name: 'Lookups and references in a session',
    category: 'editing',
    status: 'partial',
    notes:
      'An explicit calculation evaluates `ADDRESS`, `AREAS`, `CHOOSE`, `COLUMN`, `COLUMNS`, `HLOOKUP`, `LOOKUP`, `ROW` and `ROWS` on the server. An approximate match needs sorted keys of one type. Other keys stay unresolved. `HLOOKUP` and `LOOKUP` stay unresolved when the precision of a calculated decimal can change the key that they select. `ADDRESS`, `CHOOSE` and `HLOOKUP` stay unresolved when the precision of a position does not decide its integer part. `INDEX`, `MATCH`, `OFFSET` and `VLOOKUP` use the stored number without these checks. `ADDRESS` needs a sheet name that is not empty, or no sheet name. `LOOKUP` formulas with the same range of sorted keys read it once. A lookup over the calculation limit of 200,000 steps gets no result, and another explicit calculation tries it again. `XLOOKUP` and `XMATCH` are not calculated.',
    docsLink: '/docs/connected-editing',
    evidence: {
      tests: [
        `${CALCULATION}/writer-horizontal.test.ts`,
        `${CALCULATION}/writer-recovery.test.ts`,
        `${CALCULATION}/writer-decimals.test.ts`,
        `${CALCULATION}/writer-reference.test.ts`,
        `${CALCULATION}/writer-shape.test.ts`,
        `${CALCULATION}/writer-dependencies.test.ts`,
      ],
    },
  },
  {
    id: 'editing.connected-information',
    name: 'Cell information in a session',
    category: 'editing',
    status: 'partial',
    notes:
      'An explicit calculation evaluates `ERROR.TYPE`, `FALSE`, `ISBLANK`, `ISERR`, `ISERROR`, `ISEVEN`, `ISLOGICAL`, `ISNA`, `ISNONTEXT`, `ISNUMBER`, `ISODD`, `ISREF`, `ISTEXT`, `N`, `NA`, `TRUE` and `TYPE` on the server. A test of an unresolved input stays unresolved. `ISEVEN` and `ISODD` need a number: an empty cell, a text or a logical value stays unresolved. `N` of a range reads its first cell. `TYPE` of a range of several cells stays unresolved.',
    docsLink: '/docs/connected-editing',
    evidence: {
      tests: [
        `${CALCULATION}/writer-information.test.ts`,
        `${CALCULATION}/writer-dependencies.test.ts`,
      ],
    },
  },
  {
    id: 'editing.connected-arithmetic',
    name: 'Arithmetic and trigonometry in a session',
    category: 'editing',
    status: 'partial',
    notes:
      'An explicit calculation evaluates 45 functions for rounding, division, powers, logarithms and trigonometry on the server. A number outside the domain of a function gives an error value. A rounding, a division or a truncation stays unresolved when the precision of the number does not decide one result. `GCD`, `LCM` and `MULTINOMIAL` need at least one number. `ROMAN` leaves some numbers unresolved in forms 1, 2 and 3. `RAND` and `RANDBETWEEN` are not calculated.',
    docsLink: '/docs/connected-editing',
    evidence: {
      tests: [
        `${CALCULATION}/writer-arithmetic.test.ts`,
        `${CALCULATION}/writer-arithmetic-inputs.test.ts`,
        `${CALCULATION}/writer-arithmetic-bounds.test.ts`,
      ],
    },
  },
  {
    id: 'editing.connected-results',
    name: 'Updates to calculated results',
    category: 'editing',
    status: 'partial',
    notes:
      'An edit marks each result that depends on it as out of date. `SUMIF` and `AVERAGEIF` also depend on cells outside the written target range. Undo and redo of a value follow the same rules. A partial calculation can leave other results out of date. The server checks the clock only when it calculates. On a later date, it marks other results that use `TODAY` as out of date. At a later time, it does the same for `NOW`. Saving alone does not check the clock. A cancelled calculation publishes no partial result.',
    docsLink: '/docs/connected-editing',
    evidence: {
      tests: [
        `${CALCULATION}/writer-clock.test.ts`,
        `${CALCULATION}/writer-dependencies.test.ts`,
        `${CALCULATION}/writer-publication.test.ts`,
        `${CALCULATION}/writer-resized.test.ts`,
        `${CALCULATION}/writer-restore.test.ts`,
      ],
    },
  },
  {
    id: 'editing.connected-editing',
    name: 'Connected cell edits and calculation',
    category: 'editing',
    status: 'partial',
    notes:
      'Connect an unedited workbook to an authorized writer under the EigenPal Pro License. Send cell values, formulas, clears, undo and redo. Read a bounded view or watch a range. Localized notices distinguish pending edits, cancelled runs, work limits, text conversion problems and confirmed results. A current view does not confirm the entire worksheet. If confirmed results expire, calculate the workbook again before saving. A paste or an entry that equals the content of a cell writes nothing there, unless a pending edit, clear, undo or redo changes that cell. So the cell keeps its rich text, error, formula result or array formula. When a change of a cell and its undo both wait, an equal value replaces that content, because the undo can fail. An array formula or a data table range is the exception: the writer refuses each edit there, so an equal value never goes there. Other edits are refused. One edit sends at most 1,024 operations. A larger edit is refused with `command-too-large` before anything is sent. A paste sends one operation for each changed cell. So does a clear that hidden lines split into more than 32 parts. That clear also removes an entry that waits for its confirmation. During a pending undo or redo, that clear sends one operation per visible, unlocked cell. The editor refuses more than 1,024 such cells. A clear of a locked value is refused with `locked` before anything is sent. The live region says that hidden cells stayed only after the writer confirms the clear. A saved copy can contain old values for unresolved formulas.',
    docsLink: '/docs/connected-editing',
    evidence: {
      approximations: ['hidden-cells'],
      tests: [
        `${CORE}/editor/__tests__/connected-editor.test.ts`,
        `${CORE}/editor/__tests__/connected-notices.test.ts`,
        `${CORE}/editor/__tests__/hidden-cells-connected.test.ts`,
        `${CORE}/editor/__tests__/connected-cells.test.ts`,
        `${CORE}/editor/connection/watches/__tests__/client.test.ts`,
        'packages/server/src/workbook-connection/__tests__/bridge-watches.test.ts',
        'packages/server/src/workbook-connection/__tests__/edit-limit.test.ts',
        'packages/server/src/supervisor/__tests__/calculation-idle-save.test.ts',
        'scripts/server-connected/result.test.ts',
        'scripts/server-connected/notice.test.ts',
        'packages/server/src/workbook-calculation/__tests__/writer-text-conversion.test.ts',
      ],
    },
  },
];
