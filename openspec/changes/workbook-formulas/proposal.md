## Why

The editor displays stored values. A new formula has no stored result. This change tests a read-only engine inside the planned server package. [Server workbook calculation](../server-workbook-calculation/proposal.md) defines package setup, integration and further coverage.

## What Changes

- Parse formula text into an expression tree with the operator precedence of ECMA-376 Part 1, 18.17.2.2. The parser reads the tokens of the existing bounded tokenizer (`packages/core/src/store/formula/tokenizer.ts`).
- Define the value semantics: numbers as IEEE 754 doubles, text, logical values, error values, and empty cells, with their conversions and comparisons.
- Resolve cell references, ranges, sheet prefixes, and defined names through a read-only `CellSource`. The engine never reads the package or the store.
- Evaluate a first function set: `SUM`, `AVERAGE`, `MIN`, `MAX`, `COUNT`, `COUNTA`, `ROUND`, `ABS`, `IF`, `AND`, `OR`, `NOT`, `IFERROR`, `CONCATENATE` and the `&` operator, `LEN`, `LEFT`, `RIGHT`, `MID`, `UPPER`, `LOWER`, `TRIM`, `VLOOKUP`, `INDEX`, `MATCH`, `TODAY`, and `NOW`.
- Build a dependency graph of formula cells, order it with explicit stacks, find cycles, and stop at fixed caps.
- Run every formula, or only the formulas that a set of changed cells reaches. A formula that is not reached keeps its stored `x:v`, and its readers read that value.
- Return a calculated value or a defined "unsupported" result for each formula cell. The engine never guesses a value. Nothing in the workbook changes.

## Capabilities

### New Capabilities

- `workbook-formula-engine`: the parser, the value semantics, references and names through a read-only cell source, the first function set, the dependency graph with its caps, the unsupported result, and the evidence.

### Modified Capabilities

None. No editor, store, save, or chrome behavior changes.

## Non-goals

- Any change to the workbook, the store, the editor state, the save, the history, the snapshot, or the chrome.
- Evaluation on open. Nothing in this change calls the engine on open, in a snapshot, in layout, or in a paint.
- Each item of "Later changes". The engine returns "unsupported" for each kind in that list.

## Later changes

The engine returns "unsupported" for the kinds in this list. Each item is its own later change.

- Array formulas, dynamic arrays and spill ranges, and data tables.
- Dynamic ranges, such as `OFFSET`, `INDIRECT`, and a range operator with an operand that is not a cell reference.
- Structured references, 3-D sheet ranges (`Sheet1:Sheet3!A1`), and references to other workbooks.
- Defined names that hold a formula, a constant, a relative reference, or another name.
- Iterative calculation.
- Conversions and comparisons that depend on the locale.
- Function groups after the first set.
- A measurement of results near the 15-digit limit on fixtures with cached `x:v`, for the approximation `double-arithmetic`.

## Integration and impact

Complete package setup in [server workbook calculation](../server-workbook-calculation/tasks.md) before engine work. Keep the parser, evaluator, functions and graph private to `packages/server/src/` under the EigenPal Pro License. Use the existing bounded tokenizer through `@xlsx-editor.dev/core/store`. The engine returns results without changing the store. Only the server integration can submit typed cache updates. The first function set and stored-input rules apply only to this isolated milestone.

Add the calculation fixture, its builder, `fixtures/calculated.json` and `scripts/bench/calc-graph-bench.ts`. Keep the public API, editor, strings and support matrix unchanged in this milestone.
