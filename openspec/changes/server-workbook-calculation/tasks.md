## 1. Package and process boundary

Follow the [cross-change order](../workbook-pro-modules/sequence.md). Complete package tasks 1.1 and 1.2 before pure engine tests. Use only trusted synthetic inputs for those tests. Require 1.3 and 1.4 before connecting the writer or accepting untrusted files. Add [server diagnostics](diagnostics.md) alongside each boundary. Section 8 verifies this work throughout the plan. Check the first connected edit in 3.7 before expanding the function families. Keep automatic calculation disabled until 6.4 passes.

- [x] 1.1 Create private `@xlsx-editor.dev/server` with the EigenPal Pro License, scoped legal file, headers, notices and peer core.
- [x] 1.2 Add build, type, package, license and browser exclusion checks. Verify one core instance with automation installed.
- [x] 1.2a Verify the [isolation prerequisites](validation.md) before worker tests. Check effective limits and denied network access. Reject an unbounded environment.
- [x] 1.3 Add the supervisor, sandbox, bounded transport, admission accounting and cancellation watchdog from design section 6.
- [x] 1.4 Implement the failure harness first. Demonstrate memory containment, CPU termination, queue refusal and cleanup with synthetic jobs.

## 2. First calculation and storage safety

- [ ] 2.1 Complete [workbook-formulas](../workbook-formulas/tasks.md) inside the isolated server package. Keep its entry points private.
- [ ] 2.2 Connect the read-only source to bounded workbook snapshots. Separate imported caches from proven results. Test open without evaluation.
- [ ] 2.3 Implement revision checks, durable edit receipts, checkpoint replay, undo and redo. Refuse invalid touched parts atomically.
- [ ] 2.4 Add a result layer and save-copy transactions for typed caches, incomplete flags, save policy and chain cleanup. Cover numeric, logical, text and error caches. Test pending saves with supplied results before the live evaluator connects.
- [ ] 2.5 Verify lease fencing, journal failure, history preservation and edited and unchanged files after reopen, including shared formulas, unknown content and failed saves. Record repair checks.

## 3. Incremental calculation

- [ ] 3.1 Build sparse indexes and reverse edges. Handle empty addresses, full columns, defined names, cross-sheet and shared references.
- [ ] 3.2 Patch indexes for existing value, formula, structural, visibility and format operations. Coalesce changes. Invalidate conservatively and rebuild for unknown effects, including table and filter changes.
- [ ] 3.3 Add deterministic ordering, cycle detection, dynamic edge replacement, volatile inputs and dependency proof across revisions.
- [ ] 3.4 Implement automatic, manual and data table exclusion modes, scoped requests, full calculation and rebuild.
- [ ] 3.5 Add precision settings, bounded iteration and one-input and two-input data tables. Refuse unverified modes.
- [ ] 3.6 Add separate independent expected fixtures. Pass the entire incremental comparison in [validation](validation.md), including cycles and unsupported readers.
- [ ] 3.7 Run the [connected quantity case](../workbook-pro-modules/acceptance.md) through the writer in manual mode. Check two evaluations, save, reopen and recovery.

## 4. Function coverage

- [ ] 4.1 Create the versioned registry from [the inventory](functions.md). Add coverage reporting and evidence checks before expanding it.
- [ ] 4.2 Implement criteria, database, lookup, reference, information and aggregate families. Test blanks, error order and filtered data.
- [ ] 4.3 Implement numeric, engineering, date, time and text families. Cover precision, calendars, encoding and regional conversions.
- [ ] 4.4 Implement statistical, forecasting, matrix and financial families. Verify numerical accuracy, convergence and CPU budgets.
- [ ] 4.5 Add arrays, spill ownership, bindings, higher-order calls, recursion limits, structured references, relative names and 3-D references. Patch indexes for typed table changes and filter visibility. Compare with fresh reads after resize, filtering and undo.
- [ ] 4.6 Complete legacy signatures, field operations and data-dependent cases. Test unavailable inputs and prohibited actions separately.
- [ ] 4.7 Reconcile every identifier, signature and mode. Retain explicit gaps until each required case passes.
- [ ] 4.8 Connect verified syntax to typed and pasted formulas. Check saved prefixes and missing capabilities. Keep other input routes on their verified subset.
- [ ] 4.9 After fill and automation exist, apply the same grammar to both. Compare stored formulas, adjusted references, refusal codes and atomicity across all four routes.

## 5. Connected editor

- [ ] 5.1 Add opt-in authorized session transport, bounded viewport snapshots, watch subscriptions, resync and retry. Keep standalone behavior.
- [ ] 5.2 Test batch order and manual calculation against the registry. List only verified members and modes in the compatibility manifest. Refuse unavailable modes.
- [ ] 5.3 Connect formula entry, validation, conditional formatting, tables, totals, charts and drawing labels to one result generation.
- [ ] 5.4 Connect authorized audit traces, watches and diagnostic details in both adapters. Keep static entry hints in core.
- [ ] 5.5 Test stale replies, undo during calculation, offline input, reconnect, permission failures and slow readers in both adapters.
- [ ] 5.6 Add localized pending, stale, current, error and cancellation states. Repeat the manual quantity case through both adapters.

## 6. Large workbooks and release checks

- [ ] 6.1 Implement all [validation](validation.md) commands and workloads. Include missing-handler tests. Register gates in CI, contributor instructions and applicable hooks.
- [ ] 6.2 Complete action performance tasks 2.1 to 2.3. Profile parse, graph, evaluation, cache transactions, history and save. Add bounded index reuse and streamed reductions.
- [ ] 6.3 Add paged storage, indexed row updates and incremental validation for large inputs. Verify equivalence with the existing store and enforce all existing security limits.
- [ ] 6.4 Check save eligibility before and after qualification. Run base load, soak, fault and recovery cases before enabling automatic worksheet calculation. Fail on missing evidence or a breached limit.
- [ ] 6.5 Update affected specifications, support matrix, approximations, guides, API reports and changesets for shipped changes.
- [ ] 6.6 Run repository checks for security, package boundaries, parity, schema, save, fidelity and browser behavior before release.

## 7. Optional module integration

- [ ] 7.0 Define typed job contracts, handler versions, output ownership and permission checks before connecting optional modules.
- [ ] 7.1 Register pure handlers for `@xlsx-editor.dev/pro/diagrams`. Test drawing operations without report authoring.
- [ ] 7.2 Register `@xlsx-editor.dev/pro/pivots` independently. Add output ownership, direct reads, mixed cycle checks and atomic save-copy operations.
- [ ] 7.3 Add fitted chart data, trend calculations, residual checks and permission-aware delivery.
- [ ] 7.4 Connect preparation, analysis, auditing and dashboards through the same versioned job contract.
- [ ] 7.5 Verify both handlers together and absent. Check stale previews, chart bindings, derived refresh recovery, ownership conflicts and download restrictions.
- [ ] 7.6 Qualify each optional handler under the same budgets before enabling automatic work for it. Repeat combined load and recovery checks.
- [ ] 7.7 Recheck mode and function claims after 6.4 and handler qualification. Update conformance evidence for newly verified behavior.

## 8. Diagnostic evidence at each boundary

Follow the [server diagnostic contract](diagnostics.md) from the first implementation of each boundary. The [task order](../workbook-pro-modules/sequence.md) places these checks beside the work they verify.

- [x] 8.1 Connect supervisor and worker counters before the first failure harness. Bound recording and survive a blocked diagnostic reader.
- [ ] 8.2 Trace admission, acceptance, retries, history, save copies, writer loss and replay. Verify one receipt and no duplicate mutation.
- [ ] 8.3 Attribute dirty reasons, reuse, graph visits, formula work and discarded results. Check the manual quantity case and duplicate-reader control.
- [ ] 8.4 Join client, transport and worker records. Verify pending and current frames, queue delay, overlapping inputs, late pages and disposal.
- [ ] 8.5 Verify peak and retained memory, actual and discarded CPU, bounded reports and independent termination evidence under load.
- [ ] 8.6 Repeat diagnostic checks for each optional handler. Test shared work, denied reads, projection isolation and combined release of resources.
