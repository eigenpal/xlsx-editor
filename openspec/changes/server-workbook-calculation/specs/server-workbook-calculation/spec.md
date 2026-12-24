## Purpose

Calculate affected worksheet values on an isolated server. Preserve edits and report reliable results within fixed resource limits.

## ADDED Requirements

### Requirement: Server package boundary

The server SHALL own formula evaluation, functions, dependency indexes and scheduling under the EigenPal Pro License. Browser packages SHALL remain usable without a server and SHALL contain no evaluator.

#### Scenario: Open with or without a connection

- **WHEN** a file contains a formula with a stored result and a calculation request flag
- **THEN** both paths display the stored result with its stale state
- **AND** neither path calculates on open or contacts an external data source

#### Scenario: Inspect a browser build

- **WHEN** either adapter builds with connected editing enabled
- **THEN** the browser graph excludes the server package, evaluation code and calculation workers

### Requirement: Authorized typed edits

The server SHALL authorize each action and apply workbook changes only through validated typed transactions. It SHALL acknowledge an edit only after durable acceptance and SHALL prevent duplicate application.

#### Scenario: Retry after a lost response

- **WHEN** the same authorized request arrives twice with the same base and payload
- **THEN** the server returns the original receipt and creates only one history entry

#### Scenario: Conflicting edit

- **WHEN** a new edit uses an old revision or attempts to write a calculated cache
- **THEN** the server refuses the whole batch and retains the current revision
- **AND** the client retains the proposed input for correction

### Requirement: Incremental calculation

The server SHALL track cell, range, name, table, structure, visibility and dynamic dependencies across worksheets. It SHALL evaluate dirty prerequisites before readers and reuse only proven results. It SHALL invalidate conservatively when it cannot prove the affected set.

#### Scenario: First value in an empty range position

- **GIVEN** a calculated total reads a sparse range and a second formula reads the total
- **WHEN** a user fills a gap in that range
- **THEN** the server updates both formulas and skips an unrelated nonvolatile branch

#### Scenario: Replace a dependency

- **WHEN** a formula switches to another range and calculation succeeds
- **THEN** changes to the new range reach its readers
- **AND** the previous range alone no longer triggers those readers unless another dependency requires it

#### Scenario: Imported prerequisite

- **WHEN** a new formula reads an unsupported formula with a stored value of uncertain validity
- **THEN** the server reports a blocked result and never labels the derived value current

### Requirement: Calculation modes and scope

The server SHALL honor calculation mode, save policy, precision, iteration and applicable full calculation flags. It SHALL distinguish dirty, scoped, full and dependency rebuild requests. It SHALL refuse unsupported settings explicitly.

#### Scenario: Manual edit and worksheet request

- **WHEN** a user edits a precedent in manual mode
- **THEN** the server marks dependent values stale without calculation
- **AND** a worksheet request includes required cross-sheet inputs and leaves excluded dirty readers stale

#### Scenario: Automatic calculation without data tables

- **WHEN** an input affects both a data table formula and an ordinary table column in `autoNoTable`
- **THEN** the column updates and the data table and its dependent readers remain stale until requested

#### Scenario: Volatile results

- **WHEN** a calculation includes volatile formulas
- **THEN** the server includes their affected readers and uses one consistent time for that run

#### Scenario: Displayed precision

- **GIVEN** `fullPrecision` is false and two inputs of 10.005 show two decimal places
- **WHEN** a formula with the same format adds them
- **THEN** its calculated and saved value is 20.02 and both stored inputs remain 10.005
- **AND** a change of an input number format recalculates the readers of that input

#### Scenario: Displayed value without evidence

- **WHEN** `fullPrecision` is false and a formula needs a displayed value outside the verified formats
- **THEN** the server refuses the run with `precision-unverified` and publishes no result
- **AND** no result of that run is current, and a saved copy keeps each stored result
- **AND** the run is not recorded as a cancellation, and each cell keeps its state from before the run unless a partial result is current

#### Scenario: Displayed zero without a digit

- **GIVEN** `fullPrecision` is false and a number is zero or rounds to zero in a section with no `0` placeholder, such as `#,###` or `#;-#;"-"` for -0.4
- **WHEN** a formula reads that number or gives it as its result
- **THEN** the server refuses the run with `precision-unverified` and publishes no result
- **AND** the same number in a section with a `0` placeholder, such as `#,##0`, is zero

#### Scenario: Displayed value without proven space

- **WHEN** `fullPrecision` is false and a formula needs a number whose cell is hidden or has no proven space for its digits
- **THEN** the server refuses the run with `precision-unverified`
- **AND** a new column width or row height calculates the workbook again

#### Scenario: Bounded reads for displayed precision

- **WHEN** a calculation at displayed precision reads a large list of styles or rules
- **THEN** the read uses the budget of the run, yields and stops on cancellation
- **AND** a later edit of a value does not read an unchanged list again

#### Scenario: Large content in a shared style entry

- **GIVEN** many cell formats name one font, fill or border
- **WHEN** a calculation at displayed precision finds content in that entry above the size limit
- **THEN** the server stops the run with `work-limit` before it resolves a cell format, and publishes no result
- **AND** a later run checks that entry again

#### Scenario: A request for some cells at a later date

- **GIVEN** a workbook calculation gave 12 totals that use `TODAY`, with readers on two worksheets
- **WHEN** the user requests only one of the totals after midnight
- **THEN** that total has the value of the new date
- **AND** the other 11 totals and their readers are stale until a later request calculates them
- **AND** a saved copy keeps their last calculated values and records incomplete calculation
- **AND** results that do not depend on the time stay current

#### Scenario: A request that reads no clock at a later date

- **WHEN** the user requests a cell that does not depend on the time, after midnight
- **THEN** each earlier result that depends on `TODAY` is stale, and a formula over the work limit keeps its reason
- **AND** the request does not change the order in which formulas over the limit have their turn

#### Scenario: A request for some cells on the same date

- **WHEN** the user requests one cell at a later time of the same date
- **THEN** a result that depends only on `TODAY` stays current when the request did not calculate its inputs
- **AND** a result that depends on `NOW` is stale unless the request calculated it

### Requirement: Formula entry and calculation coverage

The editor SHALL distinguish preservation, input syntax and calculation support. The writer SHALL recheck submitted formula text. A recognized name alone SHALL NOT authorize execution.

#### Scenario: A verified extension

- **WHEN** a user enters a call with verified syntax and no active evaluator
- **THEN** core can save the verified expression in its stored spelling and show a pending or stale result
- **AND** the browser never executes the function

#### Scenario: Unknown input

- **WHEN** a client sends a new call outside the verified input grammar
- **THEN** the writer refuses the edit without changing unrelated stored expressions

### Requirement: Function and array behavior

The server SHALL account for each entry in the function inventory and preserve unsupported expressions. It SHALL distinguish cell errors from unsupported results and enforce resource limits before materializing outputs. A conditional function, `HLOOKUP` or `LOOKUP` SHALL give an unsupported result when two numbers differ as doubles, are equal at 15 significant digits, and the difference can change the result.

#### Scenario: Inert functions

- **WHEN** evaluation encounters an external request or a call to embedded code
- **THEN** the server preserves the expression, reports the restriction and performs no external action

#### Scenario: A condition over a calculated decimal

- **WHEN** `A1` holds `=0.1+0.2`, `A2` holds 0.3 and a formula calls `SUMIF(A1:A2,0.3,B1:B2)`
- **THEN** the server reports an unsupported result and keeps the stored value of that formula
- **AND** the formula calculates after `A1` changes to `=ROUND(0.1+0.2,2)`

#### Scenario: A calculated decimal that cannot change the result

- **WHEN** `C1` holds `=4.35*100`, `C2` holds 435 and a formula calls `COUNTIF(C1:C2,"<=435")`
- **THEN** the server returns 2

#### Scenario: Blocked spill

- **WHEN** an array would overwrite a populated cell
- **THEN** the server reports the obstruction and preserves the cell
- **AND** clearing the obstruction triggers a bounded retry with an atomic output range

#### Scenario: Cycle

- **WHEN** iteration is disabled or fails to converge within limits
- **THEN** the server identifies the cycle and blocked readers without publishing an unverified value
- **AND** unrelated components remain eligible for calculation

### Requirement: Separate reason for a work limit

The server SHALL give a formula that needs more work than its calculation allows an unsupported result with the reason `work-limit`. It SHALL NOT use that reason for an argument that a function cannot use. It SHALL keep the results of the other formulas unless the small formulas reach the limit in the first pass or the dependency graph reaches a limit of its own. The client SHALL refuse a calculation reason outside the fixed list.

#### Scenario: One formula is over the limit

- **WHEN** a workbook holds a `SUMIF` that needs more than 200,000 steps, a `SUMIF` with the condition `"="`, and `=SUM(D1:D3)`
- **THEN** the first formula has the reason `work-limit`, the second has `function-not-calculated`, and the third has its result
- **AND** the client receives the state `current` with the reason `limits`
- **AND** a saved copy keeps the stored value of both unresolved formulas and records incomplete calculation

#### Scenario: Totals that need a second pass

- **WHEN** 12 totals `=SUM(OFFSET(Orders!C1,0,0,n,1))` come before their formula inputs, and a `SUMIF` reads 65,000 rows
- **THEN** the first calculation gives each total and refuses only the `SUMIF`
- **AND** the same applies after an edit, and after a saved copy is opened and calculated

#### Scenario: Shared lookup keys

- **WHEN** 400 `LOOKUP` formulas search the same 500 sorted keys
- **THEN** each one has its result after the first calculation
- **AND** an edit of any key calculates each formula again

#### Scenario: Shared reads

- **WHEN** 400 `SUMIF` formulas use ranges with the same columns and first row, and different last rows
- **THEN** each formula has the same result as a formula that is calculated alone
- **AND** the shared rows are read once in a pass

#### Scenario: The whole calculation stops

- **WHEN** the small formulas reach the limit in the first pass of a calculation
- **THEN** the server publishes no result of that calculation
- **AND** the client receives the state `failed` with the reason `limits`

#### Scenario: A client connects again

- **WHEN** a client opens its session again at a revision whose calculation left formulas over the limit
- **THEN** the reply gives the state `current` with the reason `limits`
- **AND** an accepted edit removes that reason

### Requirement: Identify a missing result that needs a conversion to or from text

A published run with a formula that cannot convert a value to or from text SHALL give the fixed reason `text-conversion` with the state `current`.
A cycle or a work limit SHALL take priority.
The reason SHALL contain no workbook content.
The server SHALL omit this reason and keep the results for clients that do not request it.
An accepted edit SHALL clear the reason until the next calculation.

#### Scenario: A condition refers to a date stored as text

- **WHEN** the user calculates a daily total with a condition that needs an unsupported conversion from text
- **THEN** the editor shows a notice to check text values in a view with missing results
- **AND** the server keeps the input and the results of independent formulas
- **AND** the notice clears when the user corrects the date and calculates a complete result

### Requirement: Another try for a formula over the work limit

An explicit calculation SHALL try each formula with the reason `work-limit` again, with its readers and the same limit. The server SHALL NOT start another calculation by itself.

#### Scenario: Another explicit calculation

- **WHEN** a calculation gave 385 of 400 lookups, and the user calculates again without an edit or after an unrelated edit
- **THEN** the server calculates the other 15 and their readers, and does not repeat the 385
- **AND** the workbook has no reason `limits`

#### Scenario: A formula that never fits

- **WHEN** a workbook holds `=SUM(B1:B120000)/SUM(C1:C120000)` and one `SUMIF` over 45,000 rows, and the user calculates twice
- **THEN** the `SUMIF` has its result, and the ratio has the reason `work-limit`
- **AND** an edit of a cell that both read does not change this in the next calculation

#### Scenario: Formulas that fit only one at a time

- **WHEN** a workbook holds four `SUMIF` formulas over 48,000 rows with different first rows
- **THEN** each explicit calculation after the first gives at least one more result, until all four are current

#### Scenario: A total that changes without an edit

- **WHEN** a workbook holds a `SUMIFS` that `TODAY` starts again in each calculation and an unrelated `COUNTIFS`, and each one needs more than half of the steps
- **THEN** both are current after three calculations
- **AND** an edit of an input of the `COUNTIFS`, or an undo, and three more calculations give both again

#### Scenario: Totals that change without an edit and do not fit together

- **WHEN** a workbook holds two such `SUMIFS` formulas and two unrelated `COUNTIFS` formulas
- **THEN** both `COUNTIFS` formulas and one `SUMIFS` are current after five calculations
- **AND** the other `SUMIFS` has the reason `work-limit`

#### Scenario: Many formulas that never fit beside a total that changes without an edit

- **WHEN** a workbook holds a small `SUMIFS` that `TODAY` starts again in each calculation, and several formulas that are over the limit in each calculation
- **THEN** after its first result, the `SUMIFS` is missing in two calculations in a row only when the first one gave another formula its result
- **AND** it is current in each calculation after every other formula had its turn, until an edit changes one of them
- **AND** a formula that fits only without the `SUMIFS` still gets its result
- **AND** a cancelled calculation or a saved copy does not change the order of the turns

#### Scenario: A circular reference that changes without an edit

- **WHEN** a circular reference through `INDIRECT` holds a `SUMIF`, with an unrelated `COUNTIFS`, and each one needs more than half of the steps
- **THEN** each calculation reports the circular reference
- **AND** the `COUNTIFS` is current after three calculations

#### Scenario: A finished total with an input that never fits

- **WHEN** a formula finished its own total, and another input of it is over the limit in each calculation
- **THEN** a later calculation does not repeat that total while the input has no result
- **AND** an unrelated formula that fits in one calculation gets its result, also after an edit or an undo

### Requirement: Consistent client feedback

The server SHALL publish revision-bound results atomically and bound delivery by viewport, watches and permissions. Both adapters SHALL show pending, stale, current and failure states consistently.

#### Scenario: A later edit overtakes calculation

- **WHEN** a second edit arrives while the first calculation runs
- **THEN** the next run includes all unpublished invalidations
- **AND** late results cannot change the grid, totals, chart or undo history

#### Scenario: Calculation crosses an edit

- **WHEN** a result arrives between reading an edit revision and submitting a batch
- **THEN** the result changes neither the edit revision nor the undo and redo stacks
- **AND** undo invalidates all formulas in each restored row or part

#### Scenario: Incomplete delivery

- **WHEN** a client misses a page or reconnects
- **THEN** it discards incomplete results and requests a consistent bounded view
- **AND** it keeps stale indicators until a valid response arrives

#### Scenario: Inspect a formula

- **WHEN** a user requests precedents, dependents or error details
- **THEN** the server returns bounded authorized results with a continuation or an explicit limit reason

### Requirement: Safe save and reopen

The server SHALL serialize a single committed revision and preserve unknown content and unresolved formulas. It SHALL retain stale flags until it proves completion. It SHALL preserve the existing calculation chain removal rule.

The server SHALL treat an implicit calculation on save as automatic work. A plain save SHALL NOT start it until automatic worksheet calculation passes the resource and recovery checks.

#### Scenario: A pending save before qualification

- **WHEN** an edit leaves pending work and the default save policy requires calculation before automatic work is enabled
- **THEN** a plain save starts no run and leaves the published file unchanged
- **AND** the caller can explicitly calculate and save, or explicitly request a stale save

#### Scenario: Calculation required on save

- **WHEN** a required calculation fails
- **THEN** the server retains the edits and leaves the published file unchanged
- **AND** an explicit stale save preserves available caches and records incomplete calculation

#### Scenario: Confirmed results lost before a save

- **WHEN** the host confirmed results for a revision and the worker that held them stops before the save
- **THEN** a plain save starts no run and returns a calculation-required status, also for an unedited revision
- **AND** the client stops showing the earlier results as current
- **AND** a new explicit calculation of the same revision allows the save

#### Scenario: Loss report after a newer calculation

- **WHEN** a report of lost results arrives after a newer calculation of the same revision
- **THEN** the client shows no result as current until a new calculation completes
- **AND** a calculation that started before the report does not restore the withdrawn result
- **AND** one calculation that starts after the report shows the results as current

#### Scenario: Unedited workbook without a calculation

- **WHEN** a worker stops and the session has no edit and no calculated result
- **THEN** a plain save returns the unchanged file without a calculation

#### Scenario: Unsupported function on save

- **WHEN** calculation completes with an unsupported formula
- **THEN** the server saves the expression and any prior cache with an incomplete status
- **AND** the server reports the unresolved address

#### Scenario: Successful save

- **WHEN** a user saves a fully calculated revision after replacing a formula
- **THEN** reopening shows the typed cached results without evaluation
- **AND** the file has no dangling calculation chain references and needs no repair

### Requirement: Bounded resource use

The server SHALL enforce admission, memory, CPU, time, storage and output limits independently of workbook content. It SHALL isolate workbook processes, bound queues and refuse untrusted work without hard isolation.

Every resident worker SHALL count toward the worker limit until its resources are reclaimed.

#### Scenario: No free worker slot

- **WHEN** both worker slots hold idle workers and another workbook requests activation
- **THEN** the supervisor verifies a recoverable checkpoint and reclaims one eligible worker before starting a replacement
- **AND** it refuses activation without losing edits if neither worker can be safely reclaimed

#### Scenario: Admission with idle workbooks

- **WHEN** the server reserves storage for two active workbooks and four idle workbooks
- **THEN** one temporary save still fits the global budget
- **AND** the server refuses additional sessions without deleting acknowledged edits

#### Scenario: Oversized output

- **WHEN** a formula requests an array larger than the allowed allocation
- **THEN** the server refuses before allocation and publishes no partial result

#### Scenario: Worker memory exhaustion

- **WHEN** a worker exceeds its hard memory limit
- **THEN** the supervisor survives, releases reservations and continues serving another workbook
- **AND** recovery restores acknowledged edits without replaying the failed calculation

#### Scenario: Slow client and CPU exhaustion

- **WHEN** a client stops reading while a calculation exceeds its CPU budget
- **THEN** the server bounds buffered output and terminates the job independently of the client
- **AND** later valid requests can proceed

### Requirement: Local evidence

The project SHALL check incremental equivalence, per-function evidence, round-trip safety and resource budgets before claiming support.

#### Scenario: Missing coverage

- **WHEN** a function lacks a required case or a stress test skips isolation
- **THEN** the check identifies the gap and cannot report complete coverage

### Requirement: Optional object operations

The server SHALL verify module versions, allowed operation types, ownership and permissions before accepting a request. It SHALL make derived output available to cell readers and save operations through the same verified layer.

#### Scenario: An incompatible handler

- **WHEN** a client submits a report edit with an unsupported operation version
- **THEN** the server refuses before any part, history entry or cache changes

#### Scenario: Deferred report refresh

- **WHEN** a report source changes and the report awaits manual refresh
- **THEN** both direct cell references and report lookups remain stale or blocked
- **AND** a save calculation alone does not refresh the report

#### Scenario: A spill reaches a report

- **WHEN** a spill would replace an existing report output
- **THEN** the server identifies the blocking owner without overwriting any report cell

### Requirement: Authored content and derived regions

The server SHALL validate against the effective output region and preserve authored cells across refresh, history, save and recovery.

#### Scenario: An output region shrinks

- **WHEN** a refresh releases a cell and the user types into it
- **THEN** saving and reopening retains the new value and never restores the old report value over it

#### Scenario: Undo reaches expanded output

- **WHEN** undo restores an authored value inside a region that expanded during refresh
- **THEN** the server invalidates the conflicting derived output and restores the authored value
- **AND** the report and dependent readers remain stale

### Requirement: Causal server diagnostics

Development checks SHALL link each edit, calculation request, attempt, result and delivery to its contributing actions. They SHALL count physical work once, including discarded work. The supervisor SHALL measure containment independently of worker traces.

#### Scenario: Coalesced changes

- **WHEN** two edits contribute to one replacement job after a previous attempt consumed CPU
- **THEN** the report links the replacement to both edits and counts its work once
- **AND** the previous attempt retains its CPU cost and cannot publish an obsolete result

#### Scenario: A worker disappears

- **WHEN** a worker exits before sending its final counters
- **THEN** the supervisor retains its last observed phase, resource evidence, recovery outcome and missing measurements
- **AND** it reports memory exhaustion only with independent evidence of that limit

### Requirement: Safe diagnostic isolation

The server SHALL bound and separate detailed test recordings from operational counters and user-facing workbook auditing. It SHALL enforce all resource and permission limits with diagnostics disabled, unavailable or overloaded.

#### Scenario: A blocked diagnostic reader

- **WHEN** a test stops consuming trace pages during calculation
- **THEN** the recorder cannot stall cancellation, receipt persistence or resource reclamation
- **AND** no workbook value, credential or persistent identifier appears in the report
