import type { SupportFeature } from './support-matrix.ts';

const CORE = 'packages/core/src';
const CALCULATION = 'packages/server/src/workbook-calculation/__tests__';
const ENGINE = 'packages/server/src/formula-engine';

export const CONNECTION_FEATURES: readonly SupportFeature[] = [
  // One row for each function group that a connected session calculates. The page
  // `connected-editing.mdx` lists every name. A new group adds a row here and a line there.
  {
    id: 'editing.connected-records',
    name: 'Record selection and products in a session',
    category: 'editing',
    status: 'partial',
    notes:
      'An explicit calculation evaluates 12 record functions, such as `DSUM` and `DGET`, and seven product functions, such as `SUMPRODUCT`, on the server. Records and conditions need field names in the first row. A text condition with a digit stays unresolved. `SUMPRODUCT` accepts ranges of one size. A comparison or arithmetic between ranges inside `SUMPRODUCT` stays unresolved.',
    docsLink: '/docs/connected-editing',
    evidence: {
      tests: [
        `${CALCULATION}/writer-database.test.ts`,
        `${CALCULATION}/writer-database-numbers.test.ts`,
        `${CALCULATION}/writer-records.test.ts`,
        `${CALCULATION}/writer-reductions.test.ts`,
      ],
    },
  },
  {
    id: 'editing.connected-engineering',
    name: 'Units, number systems and complex numbers in a session',
    category: 'editing',
    status: 'partial',
    notes:
      'An explicit calculation evaluates unit conversions, number systems, bit operations, complex numbers and Bessel functions on the server. It also evaluates error functions, reciprocal trigonometry and added rounding modes. Complex numbers need whole coefficients in the arguments and the result. Some units, letter digits in `BASE` and `DECIMAL`, and supplied rounding modes stay unresolved.',
    docsLink: '/docs/connected-editing',
    evidence: {
      tests: [
        `${CALCULATION}/writer-engineering.test.ts`,
        `${CALCULATION}/writer-engineering-complex.test.ts`,
        `${CALCULATION}/writer-engineering-extensions.test.ts`,
        `${CALCULATION}/writer-engineering-inputs.test.ts`,
        `${CALCULATION}/writer-engineering-scale.test.ts`,
        `${ENGINE}/families/engineering/__tests__/convert.test.ts`,
        `${ENGINE}/families/additional-math/__tests__/numerals.test.ts`,
      ],
    },
  },
  {
    id: 'editing.connected-dates',
    name: 'Dates, times and working days in a session',
    category: 'editing',
    status: 'partial',
    notes:
      'An explicit calculation evaluates date parts, date differences, working days, week numbers and times on the server. Text dates need year, month and day in that order. Text times need 24 hours. Other text forms stay unresolved. In the 1900 date system, serial numbers from 2 to 60 stay unresolved.',
    docsLink: '/docs/connected-editing',
    evidence: {
      tests: [
        `${CALCULATION}/writer-date-text.test.ts`,
        `${CALCULATION}/writer-regional-dates.test.ts`,
        `${CALCULATION}/writer-regional-time.test.ts`,
        `${CALCULATION}/writer-regional-conventions.test.ts`,
      ],
    },
  },
  {
    id: 'editing.connected-text',
    name: 'Text functions in a session',
    category: 'editing',
    status: 'partial',
    notes:
      'An explicit calculation searches, replaces, joins, splits and converts text on the server. A session has no setting for regional conventions. `DOLLAR` and `ARRAYTOTEXT` therefore stay unresolved. `TEXT` with a decimal point or a month name also stays unresolved. `SEARCH` and `PROPER` stay unresolved for text outside ASCII.',
    docsLink: '/docs/connected-editing',
    evidence: {
      tests: [
        `${CALCULATION}/writer-regional-text.test.ts`,
        `${CALCULATION}/writer-regional-strings.test.ts`,
        `${CALCULATION}/writer-regional-extensions.test.ts`,
        `${CALCULATION}/writer-regional-conventions.test.ts`,
      ],
    },
  },
  {
    id: 'editing.connected-samples',
    name: 'Sample statistics and linear trends in a session',
    category: 'editing',
    status: 'partial',
    notes:
      'An explicit calculation evaluates spread, shape, correlation, frequency and linear or exponential trends on the server. Trend functions accept one input variable. A single cell receives the first value of a longer result. A pair with only one number stays unresolved.',
    docsLink: '/docs/connected-editing',
    evidence: {
      tests: [
        `${CALCULATION}/writer-moments.test.ts`,
        `${CALCULATION}/writer-regression.test.ts`,
        `${CALCULATION}/writer-statistics.test.ts`,
        `${CALCULATION}/writer-sample-limits.test.ts`,
      ],
    },
  },
  {
    id: 'editing.connected-matrices',
    name: 'Matrix calculations in a session',
    category: 'editing',
    status: 'partial',
    notes:
      'An explicit calculation evaluates `MDETERM`, `MINVERSE`, `MMULT` and `TRANSPOSE` on the server. A matrix result needs a function that reads it, such as `INDEX` or `SUM`. For large products of two whole-number ranges, `MMULT` can give an exact total or one item at fixed coordinates. The session does not write a matrix to several cells. An empty cell or text in a numeric matrix, or a matrix with no inverse, stays unresolved.',
    docsLink: '/docs/connected-editing',
    evidence: {
      tests: [
        `${CALCULATION}/writer-matrix.test.ts`,
        `${ENGINE}/families/matrix/__tests__/one-result.test.ts`,
        `${ENGINE}/families/transpose/__tests__/connected.test.ts`,
      ],
    },
  },
  {
    id: 'editing.connected-finance',
    name: 'Loans, cash flows and depreciation in a session',
    category: 'editing',
    status: 'partial',
    notes:
      'An explicit calculation evaluates payments, interest, returns, net present values and depreciation on the server. `IRR` and `XIRR` need cash flows that change sign exactly once. `VDB` with partial periods stays unresolved. A result has no currency format.',
    docsLink: '/docs/connected-editing',
    evidence: {
      tests: [
        `${CALCULATION}/writer-cash.test.ts`,
        `${CALCULATION}/writer-cash-limits.test.ts`,
        `${CALCULATION}/writer-payments.test.ts`,
        `${CALCULATION}/writer-loan-schedule.test.ts`,
        `${CALCULATION}/writer-assets.test.ts`,
      ],
    },
  },
  {
    id: 'editing.connected-securities',
    name: 'Security prices, yields and coupon dates in a session',
    category: 'editing',
    status: 'partial',
    notes:
      'An explicit calculation evaluates prices, yields, accrued interest, durations and coupon dates on the server. Security dates must be numbers, such as a `DATE` result. A date in text stays unresolved. A yield stays unresolved when the search finds no definite result.',
    docsLink: '/docs/connected-editing',
    evidence: {
      tests: [
        `${CALCULATION}/writer-securities.test.ts`,
        `${CALCULATION}/writer-bonds.test.ts`,
        `${CALCULATION}/writer-bond-dates.test.ts`,
        `${CALCULATION}/writer-bond-yield.test.ts`,
      ],
    },
  },
  {
    id: 'editing.connected-ranks',
    name: 'Ranks, percentiles and modes in a session',
    category: 'editing',
    status: 'partial',
    notes:
      'An explicit calculation evaluates ranks, percentiles, quartiles, medians and modes on the server. Rank functions need a cell range for the list. An array of positions in `LARGE` or `SMALL` stays unresolved. `MODE.MULT` needs a function that reads several values.',
    docsLink: '/docs/connected-editing',
    evidence: {
      tests: [
        `${CALCULATION}/writer-order.test.ts`,
        `${CALCULATION}/writer-sample-boundaries.test.ts`,
        `${CALCULATION}/writer-sample-legacy.test.ts`,
      ],
    },
  },
  {
    id: 'editing.connected-distributions',
    name: 'Probability distributions and tests in a session',
    category: 'editing',
    status: 'partial',
    notes:
      'An explicit calculation evaluates continuous and discrete distributions, their inverses and statistical tests on the server. Older and newer function names are both available. Some invalid arguments give an error value with an older name and stay unresolved with the newer name.',
    docsLink: '/docs/connected-editing',
    evidence: {
      tests: [
        `${CALCULATION}/writer-discrete.test.ts`,
        `${CALCULATION}/writer-inverses.test.ts`,
        `${CALCULATION}/writer-normal.test.ts`,
        `${CALCULATION}/writer-sample-extensions.test.ts`,
        `${CALCULATION}/writer-sample-legacy.test.ts`,
      ],
    },
  },
  {
    id: 'editing.connected-arrays',
    name: 'Array lookups, filters and sorts in a session',
    category: 'editing',
    status: 'partial',
    notes:
      'An explicit calculation evaluates `XLOOKUP`, `XMATCH` and functions that filter, sort or reshape arrays on the server. An array result needs a function that reads it, such as `SUM` or `INDEX`. The session does not fill adjacent cells. `MAXIFS`, `MINIFS`, `IFS` and `SWITCH` return one value.',
    docsLink: '/docs/connected-editing',
    evidence: {
      tests: [
        `${CALCULATION}/writer-array-history.test.ts`,
        `${CALCULATION}/writer-array-modes.test.ts`,
        `${CALCULATION}/writer-array-positions.test.ts`,
        `${CALCULATION}/writer-selection-history.test.ts`,
        `${CALCULATION}/writer-selection-modes.test.ts`,
      ],
    },
  },
  {
    id: 'editing.connected-visible-totals',
    name: 'Totals of visible rows in a session',
    category: 'editing',
    status: 'partial',
    notes:
      'An explicit calculation evaluates `SUBTOTAL` and `AGGREGATE` on the server. The first argument of `SUBTOTAL` selects whether manually hidden rows count. Rows that a filter hides never count in `SUBTOTAL`. If the writer cannot verify a filter result, the total stays unresolved.',
    docsLink: '/docs/connected-editing',
    evidence: {
      tests: [`${CALCULATION}/writer-totals.test.ts`, `${CALCULATION}/writer-visibility.test.ts`],
    },
  },
  {
    id: 'editing.connected-random',
    name: 'Random values in a session',
    category: 'editing',
    status: 'partial',
    notes:
      'An explicit calculation evaluates `RAND`, `RANDBETWEEN` and `RANDARRAY` on the server. The values change only in a new calculation. A block of several values needs a function that reads it. A fractional limit in `RANDBETWEEN` stays unresolved.',
    docsLink: '/docs/connected-editing',
    evidence: {
      tests: [`${CALCULATION}/writer-random.test.ts`],
    },
  },
  {
    id: 'editing.connected-callbacks',
    name: 'Local names, callbacks and groups in a session',
    category: 'editing',
    status: 'partial',
    notes:
      'An explicit calculation evaluates `LET`, direct `LAMBDA` calls, callback functions, `GROUPBY` and `PIVOTBY` on the server. Group totals with `SUM` ignore empty amounts. An array result needs a function that reads it. The session does not fill adjacent cells. An uncalled `LAMBDA` stays unresolved.',
    docsLink: '/docs/connected-editing',
    evidence: {
      tests: [
        `${CALCULATION}/writer-bindings.test.ts`,
        `${CALCULATION}/writer-scopes.test.ts`,
        `${CALCULATION}/writer-groups.test.ts`,
        `${CALCULATION}/entered-groups.test.ts`,
      ],
    },
  },
  {
    id: 'editing.connected-forecasts',
    name: 'Timeline forecasts in a session',
    category: 'editing',
    status: 'partial',
    notes:
      'An explicit calculation fits an additive forecast to values on a timeline. A series can miss at most 30% of its observations. An exact trend accepts 20,000 observations, and a noisy series accepts 640. An unsupported fit stays unresolved.',
    docsLink: '/docs/connected-editing',
    evidence: {
      tests: [`${CALCULATION}/writer-forecast.test.ts`, `${CALCULATION}/entered-forecast.test.ts`],
    },
  },
  {
    id: 'editing.connected-fields',
    name: 'Patterns, encoded text and local fields in a session',
    category: 'editing',
    status: 'partial',
    notes:
      'An explicit calculation evaluates text patterns, bounded XML selection, fixed historical currency rates and fields of local records on the server. It requests no external data. Lookaround and backreferences stay unresolved. A cell cannot store a record, an icon or a preferred format.',
    docsLink: '/docs/connected-editing',
    evidence: {
      tests: [
        `${CALCULATION}/writer-patterns.test.ts`,
        `${CALCULATION}/writer-fields.test.ts`,
        `${CALCULATION}/writer-encoding.test.ts`,
        `${CALCULATION}/writer-currency.test.ts`,
        `${CALCULATION}/entered-patterns.test.ts`,
        `${CALCULATION}/entered-fields.test.ts`,
        `${CALCULATION}/entered-encoding.test.ts`,
        `${CALCULATION}/entered-currency.test.ts`,
      ],
    },
  },
  {
    id: 'editing.connected-inspection',
    name: 'Formula, sheet and cell inspection in a session',
    category: 'editing',
    status: 'partial',
    notes:
      'An explicit calculation evaluates `FORMULATEXT`, `ISFORMULA`, `SHEET`, `SHEETS`, `CELL`, `INFO` and `PHONETIC` on the server. The writer withholds formula text on protected sheets. `CELL` supports five categories and needs a reference. Categories of `INFO` that describe the server stay unresolved.',
    docsLink: '/docs/connected-editing',
    evidence: {
      tests: [
        `${CALCULATION}/writer-inspection.test.ts`,
        `${CALCULATION}/writer-environment.test.ts`,
        `${CALCULATION}/entered-inspection.test.ts`,
      ],
    },
  },
  {
    id: 'editing.connected-conditions',
    name: 'Conditional counts, sums and averages',
    category: 'editing',
    status: 'partial',
    notes:
      'An explicit calculation evaluates `AVERAGEIF`, `AVERAGEIFS`, `COUNTIF`, `COUNTIFS`, `SUMIF` and `SUMIFS` on the server. Conditions can use whole numbers, text, wildcards and logical values. A comparison with a decimal in text, or a text with a digit and no wildcard, stays unresolved. A condition also stays unresolved when the precision of a calculated decimal can change the result. A text condition over text outside ASCII stays unresolved. So does a number condition over text with a digit. A selected text in the range to add also leaves the result unresolved. `COUNTIF`, `SUMIF` and `SUMIFS` stay unresolved when an empty cell can change the result. `COUNTIFS` and `AVERAGEIFS` treat an empty cell as 0. A formula over the calculation limit of 200,000 steps gets no result and has a separate notice. Another explicit calculation tries it again with the same limit. A formula that changes without an edit can then have no result in that calculation. Conditional functions share the reads of ranges with the same columns and first row. See `editing.connected-arrays` for `MAXIFS` and `MINIFS`.',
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
      'An explicit calculation evaluates `ADDRESS`, `AREAS`, `CHOOSE`, `COLUMN`, `COLUMNS`, `HLOOKUP`, `LOOKUP`, `ROW` and `ROWS` on the server. An approximate match needs sorted keys of one type. Other keys stay unresolved. `HLOOKUP` and `LOOKUP` stay unresolved when the precision of a calculated decimal can change the key that they select. `ADDRESS`, `CHOOSE` and `HLOOKUP` stay unresolved when the precision of a position does not decide its integer part. `INDEX`, `MATCH`, `OFFSET` and `VLOOKUP` use the stored number without these checks. `ADDRESS` needs a sheet name that is not empty, or no sheet name. `LOOKUP` formulas with the same range of sorted keys read it once. A lookup over the calculation limit of 200,000 steps gets no result, and another explicit calculation tries it again. See `editing.connected-arrays` for `XLOOKUP` and `XMATCH`.',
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
      'An explicit calculation evaluates 45 functions for rounding, division, powers, logarithms and trigonometry on the server. A number outside the domain of a function gives an error value. A rounding, a division or a truncation stays unresolved when the precision of the number does not decide one result. `GCD`, `LCM` and `MULTINOMIAL` need at least one number. `ROMAN` leaves some numbers unresolved in forms 1, 2 and 3. See `editing.connected-random` for `RAND` and `RANDBETWEEN`.',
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
    id: 'editing.connected-table-references',
    name: 'Calculations with table and column names',
    category: 'editing',
    status: 'partial',
    notes:
      'An explicit calculation on the server can read the columns, the current row, the header row and the totals row of a worksheet table. The formula must give the table name. A subtotal leaves out rows that a filter hides. An entered short form of the current row is stored in its long form. A calculation that reaches a work limit publishes no results. A reference without a table name, a table name alone, a name with two meanings and a table with an external source stay unresolved. The connected writer does not take table edits.',
    evidence: {
      tests: [
        `${CORE}/store/__tests__/table-references.test.ts`,
        'packages/server/src/formula-engine/__tests__/structured.test.ts',
        'packages/server/src/workbook-calculation/__tests__/table-changes.test.ts',
        'packages/server/src/workbook-calculation/__tests__/writer-table-sizes.test.ts',
        'packages/server/src/workbook-calculation/__tests__/writer-tables.test.ts',
      ],
    },
  },
  {
    id: 'editing.connected-editing',
    name: 'Connected cell edits and calculation',
    category: 'editing',
    status: 'partial',
    notes:
      'Connect an unedited workbook to an authorized writer under the EigenPal Pro License. Send cell values, formulas, clears, undo and redo. Read a bounded view or watch a range. Localized notices distinguish pending edits, cancelled runs, work limits and confirmed results. A current view does not confirm the entire worksheet. If confirmed results expire, calculate the workbook again before saving. A paste or an entry that equals the content of a cell writes nothing there, unless a pending edit, clear, undo or redo changes that cell. So the cell keeps its rich text, error, formula result or array formula. When a change of a cell and its undo both wait, an equal value replaces that content, because the undo can fail. An array formula or a data table range is the exception: the writer refuses each edit there, so an equal value never goes there. Other edits are refused. One edit sends at most 1,024 operations. A larger edit is refused with `command-too-large` before anything is sent. A paste sends one operation for each changed cell. So does a clear that hidden lines split into more than 32 parts. That clear also removes an entry that waits for its confirmation. During a pending undo or redo, that clear sends one operation per visible, unlocked cell. The editor refuses more than 1,024 such cells. A clear of a locked value is refused with `locked` before anything is sent. The live region says that hidden cells stayed only after the writer confirms the clear. A saved copy can contain old values for unresolved formulas.',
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
      ],
    },
  },
];
