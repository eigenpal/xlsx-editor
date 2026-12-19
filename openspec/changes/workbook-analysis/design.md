## Trial model

Use ECMA-376 Part 1, 18.3.1.76, 18.3.1.75 and 18.3.1.52 for `x:scenarios` (`CT_Scenarios`), `x:scenario` (`CT_Scenario`) and `x:inputCells` (`CT_InputCells`). Use 18.3.1.40, `x:f` (`CT_CellFormula`), for one-input and two-input data tables. Keep those separate from ordinary tables and pivot reports.

1. Select editable inputs, objective, observed cells, bounds, constraints, accuracy and evaluation budget. Reject protected variables, unresolved references, unsafe functions and conflicting output ownership.
2. Pin one authorized revision, time, seed and source versions. Fork bounded trial values with copy-on-write storage. Share only immutable verified dependencies. Keep trial caches, random streams, data tables and graph changes isolated.
3. Compare named scenarios side by side. Save names, input cells and supported settings through typed operations. Evaluate sensitivity tables with checked dimensions. Never materialize the full trial history.
4. Search one variable for a target using bounded bracketing and iteration. Handle discontinuities and multiple roots explicitly. For multiple variables specify minimize, maximize or target, linear constraints, integer or binary variables and feasibility tolerances. Distinguish feasible, proven optimal, infeasible, unbounded, unsupported, cancelled and budget exhausted. Never describe a candidate as optimal without a certificate appropriate to the method.
5. Support descriptive statistics, bins, sampling, correlation, covariance, regression, moving averages, smoothing, forecasting, confidence intervals, hypothesis tests and repeatable simulations as independent tested operations. Report assumptions, units, omitted data, uncertainty and numerical failure. Use the same functions as worksheet calculation.
6. Return only permitted inputs, outputs, residuals, iterations and a bounded explanation. Recheck permissions and source versions before accepting. Apply chosen inputs once and recalculate normally. Reject stale candidates. Discarding a trial leaves history, saved data and client views unchanged.

## Auditing

- Show direct and transitive precedents and dependents by cell, range, name, table, spill, report and cross-sheet reference. Paginate large ranges. Separate potential dependencies from reads taken on the selected execution path.
- Explain the formula tree, argument types, conversions, selected branches, intermediate errors and first blocking dependency. Do not evaluate skipped branches to explain them. Use the same time and source versions as the inspected result.
- Add watch lists, search by formula or error, cycle navigation, missing names, inconsistent copied formulas, omitted adjacent cells, invalid references, stale caches and expensive dependency paths. Distinguish an advisory pattern from a calculation error. Never auto-correct a suspected formula.
- Redact restricted values, formulas, addresses and paths. Cap depth, edges, trace bytes and watch count. Require the same access checks for exports. Unsubscribe closed panels and cancel obsolete trace requests.
- Support formula inspection without a running solver. Basic error messages and the reason for a failed calculation remain in core.

## Local checks

Use `B1=3*A1+2` and target 17. Expect A1 equal to 5 within the declared tolerance. Bound A1 to [0,4] and require an explicit failure to reach the target. Cancel before acceptance and verify no edits. Compare a two-input table against independent substitution. Repeat a simulation with the same seed. Test a mutually dependent pair, a skipped error branch, a protected source, a stale candidate and a closed watch panel. Measure total work across all trials. Every nested evaluation consumes the same job budget.
