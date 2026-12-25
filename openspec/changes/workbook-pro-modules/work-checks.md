# Work checks for each implementation step

The [task helper](next.mjs) gives every step a case, a measurement and a fault to test. Use the case ID to reproduce the check as soon as its implementation exists. Use it to choose the first relevant measurement. The exit check in the [task order](sequence.md) still applies. These are acceptance targets. They do not claim current support.

For every new route, read, cache or job, include its work check with the implementation. For scaffolding, check imports and idle work. For a planning task, identify the measurement and its expected failure. For the baseline, run the current benchmark. Check the missing counter by inspecting a modified report copy. Plan and baseline cases can use manual inspection before the diagnostic commands exist. For an unimplemented path, keep its check pending. Never require a later module to finish an independent prerequisite. Use a synthetic input, verify the answer and record a matching negative control. Run the [action diagnostics](../workbook-action-performance/diagnostics.md) and [server diagnostics](../server-workbook-calculation/diagnostics.md) where applicable.

## First measurement, work limits and connected calculation

| Step | Case | Measure | Fault to inject |
| --- | --- | --- | --- |
| scope | plan.scope | Check that each feature has an owner and an implementation step. | Remove an owner from a test copy. |
| baseline | grid.commit | Compare row measurements, cached visits and index builds for numeric and text commits. Identify missing counters. | Remove an existing counter from a sample report. |
| evidence | plan.cases | Check the first standalone and connected cases for an independent answer and an assigned owner. | Omit the expected result from a test plan. |
| probes | trace.accounting | Reconcile requests, builds, shared charges, visits and releases with a known record sequence. | Lose one event or retain an uncharged buffer. |
| counters | route.changed | Compare discovered and exercised routes, caller IDs and work limits on the same inputs. | Route a new shortcut through a handler that already has a test. |
| response | input.next | Observe the complete draft, suffix, caret, first correct frame and next input in both adapters. | Block the next key after a fast first frame. |
| files | file.reopen | Count validated parts, output bytes and open handles during save, failure and reopen. | Keep an abandoned save buffer after a failed write. |
| tables-read | table.preview | Count table definitions, header reads, stored filters and row lookups during preview. | Scan every record for a header lookup. |
| chart-read | drawing.preview | Count visible anchors, decoded objects, retained preview bytes and unresolved bindings. | Decode every offscreen image after a selection change. |
| report-read | report.preview | Count stored output reads. Require zero refreshes and zero source requests during preview. | Start a refresh from a stored refresh preference. |
| package | package.server | Inspect resolved core instances, browser imports, initial bytes and deferred chunks. | Add a server import behind a lazy browser entry. |
| worker | worker.loss | Track admission, peak resources, supervisor observations, cancellation and restored capacity for synthetic jobs. | Stop a disposable worker before it sends its last record. |
| syntax | formula.parse | Count tokens, bounds checks, nesting depth and allocations before rejection. | Reserve a full range before checking its dimensions. |
| values | formula.sparse | Count existing inputs, interval visits and coercions for a sparse column and scoped names. | Walk empty coordinates while returning the correct value. |
| engine | formula.isolated | Verify the first function set, work units, cycle decisions and selected branches. | Evaluate an unused branch. |
| bench | formula.limits | Verify isolation before measuring graph and evaluation work at the caps. Check the last permitted unit and first refusal. | Remove an isolation signal in a test double. Require refusal before starting the workload. |
| grants | access.revoke | Count grant checks and active references before and after a scope change. | Reuse a cached decision after revocation. |
| writer | edit.retry | Reconcile receipts, revisions, history, journal writes, checkpoints and replay after a lost reply. | Apply a retry twice in a test store. |
| graph | graph.invalidate | Check affected identities and edges. Require a conservative rebuild for an unrecognized table change. | Invalidate the wrong formula while retaining the same count. |
| quantity | quantity.manual | Attribute one receipt, two evaluations and zero warm graph rebuilds to the correct actions. | Trigger another evaluation from a viewport request. |
| session | input.connected | Separate pending paint, acknowledgement, calculation, transfer, final display and the next input. | Hold an obsolete page until after a newer result appears. |

## Core editing and server workloads

| Step | Case | Measure | Fault to inject |
| --- | --- | --- | --- |
| indexes | grid.stable | Count rebuilt blocks, copied rows, validation visits and layout work for a stable edit. | Add a second index build after the visible update. |
| retention | history.release | Check unique retained bytes, pinned roots, history limits, undo and disposal after large edits. | Retain a discarded inverse operation. |
| preview | drawing.visible | Compare visible geometry, label layout, clipped regions and visited anchors at fixed zoom. | Lay out an unchanged distant drawing on every scroll. |
| display | grid.format | Count affected styles, text measurements, wrapped rows and paint regions. | Keep old measurements after a font change. |
| metadata | range.move | Count moved references, untouched ranges, validation passes and refused writes. | Miss a note in a shifted row. |
| validation-stop | validation.stop | Count rule checks for a two-row paste. Verify that refusal leaves the cells and undo history unchanged. | Write the first row before refusing the second row. |
| records | table.filter | Count existing rows visited, summary builds and invalidated readers after one edit. | Rescan the full range from a paint callback. |
| table-tests | table.restore | Compare filtered membership, manual hiding, note identity and undo after save and reopen. | Reveal an uncertain hidden record when clearing a filter. |
| navigation | grid.jump | Count preceding blocks visited, endpoint lookups, visible rows and selection notifications. | Traverse all preceding rows on a warm jump. |
| entry | grid.visible-paste | Check the twelve visible targets, one transaction, undo and the next key. | Change a hidden record while keeping the same edit count. |
| navigation-work | search.resume | Check ordered matches, truncation, resumed visits, edits before the cursor and inactive readers. | Resume an obsolete cursor after a row insertion. |
| standalone | file.offline | Verify visible edits, stale feedback, save and reopen with zero server activity. | Request a remote calculation on open. |
| contract | module.lifecycle | Open, hide, close and reopen a test module. Check idle reads, subscriptions and retained owners. | Leave one hidden subscription active. |
| snapshots | source.replace | Track staged pages, accepted versions, discarded bytes and dependent invalidations. | Mix pages from different source versions. |
| api-map | batch.order | Count requests, validated members, refusals and listeners after a failed batch. | Run a later read before an earlier write. |
| registry | formula.coverage | Join verified signatures to syntax, expected outcomes, work units and declared limitations. | Mark an unverified signature as supported. |
| manual-api | batch.manual | Verify one explicit calculation, ordered reads and refusal of unavailable modes. | Return cached values before the requested calculation finishes. |
| jobs | job.admission | Count allowlisted jobs, version checks, rejected requests and work before admission. | Invoke a handler after its version check fails. |
| automation | batch.retry | Reconcile per-file receipts, completed writes, retries, cancellations and cleanup. | Repeat one accepted item from a mixed batch. |
| formula-entry | formula.routes | Compare typed, pasted, filled and automated input, saved prefixes, refusal codes and transaction counts. | Accept an unverified call through a fill operation. |
| modes | formula.iteration | Count iteration steps, residual checks and changes to prior results by mode. | Publish an unconverged intermediate as current. |
| reductions | formula.lookup | Count index builds, range visits and reuse across equivalent lookups and filtered aggregates. | Repeat a full scan on each lookup hit. |
| numbers | formula.convert | Check both date systems, conversion work, precision and bounded text sizes. | Reuse a date conversion under different workbook settings. |
| numerical | formula.matrix | Check independent answers, multiplication counts, solver residuals, yields and temporary bytes. | Skip a work charge inside a matrix loop. |
| arrays | formula.spill | Check table and filter invalidations, spill ownership, touched cells and bytes reserved before expansion. | Keep an old dependency after filtering or resize a spill before checking its footprint. |
| comparison | graph.compare | Compare exact changed identities, errors and results with fresh runs and independent cases. | Reuse a dirty prerequisite that gives a plausible value. |
| connected | table.connected | Trace revision, result generation, preflight visits, cancellation and one commit for a large sort. | Apply a stale comparison plan after a new edit. |
| action-tests | edit.overlap | Check edit, undo, reconnect, late work, page identity and retained subscriptions. | Charge a late result to a newer selection. |
| scale | load.sparse | Vary unrelated rows and formulas. Count evaluations, copied bytes, graph builds and page faults. | Rebuild the graph for one independent input. |
| limits | load.recovery | Compare useful and discarded CPU, group peaks, reclaimed bytes and service to another workbook. | Stall a worker and block the diagnostic reader during cancellation. |

## Optional modules

| Step | Case | Measure | Fault to inject |
| --- | --- | --- | --- |
| chart-model | chart.open | Count diagram registrations, loaded readers and untouched drawing parts. | Load report authoring with the diagram entry. |
| report-model | report.open | Track report identities, references, required parts and retained records. | Duplicate a shared cache when reading two definitions. |
| chart-edit | chart.drag | Count preview frames, affected series, copied points and one final transaction. | Rescan source data on every pointer move. |
| report-edit | report.layout | Track changed fields, output footprints, history and stale readers after a layout change. | Claim current output without a verified source. |
| chart-handler | chart.binding | Count authorized source reads, changed series and points delivered to visible readers. | Deliver a cache after access to a bound source expires. |
| report-handler | report.footprint | Track output ownership, conflicts, superseded cells and publication attempts. | Expand a report into an existing spill. |
| refresh | report.shared | Count source reads, shared cache builds, groups, partitions and dependent updates. | Rebuild one source cache for each compatible report. |
| data-model | model.relationship | Measure dependency visits, join cardinality checks, cycle handling and denied aggregates. | Follow an ambiguous relationship twice. |
| report-sources | report.external | Count authorized snapshot reads, missing members and requests triggered by opening a file. | Attempt an unapproved source request through a test transport. |
| fit | chart.fit | Check fitted points, residuals, iterations, reused inputs and cancellation. | Accept an earlier fit after the input series changes. |
| charts | chart.reopen | Count verified cache updates, saved parts and invalidated series after reopen. | Combine fresh categories with stale points. |
| reports | report.recover | Reconcile source versions, output cells, blocked readers, refreshes and replay after loss. | Restore discarded report cells over a later user edit. |
| coverage | formula.reconcile | Reconcile signatures, context, unavailable results and inert operations against the register. | Count preserved inert content as an evaluated function. |
| data-input | import.join | Measure projected and actual join rows, disk partitions and peak bytes before commit. | Request an oversized allocation before checking the limit. |
| data | import.repeat | Count differences, protected manual edits, approval checks, commits and undo on reimport. | Overwrite a changed input without showing the difference. |
| analysis | analysis.trial | Count trials, iterations, reused inputs, temporary state and cleanup on cancellation. | Keep an abandoned trial running. |
| audit | audit.watch | Count authorized dependency visits, pages, active watches and released subscriptions. | Update a closed watch. |
| trials | analysis.apply | Check trial identity, changed inputs, stale refusals and exactly one approved mutation. | Apply a trial from a superseded revision. |
| views | dashboard.filter | Count shared jobs, visible widget updates and personal view generations. | Deliver a late personal filter into a shared total. |
| integration | result.publish | Join report, formula, chart and view updates to compatible generations and pending indicators. | Display one older series beside a current total. |
| module-limits | job.cleanup | Reconcile handler reservations, scratch bytes, blocked output, recovered capacity and retained work. | Keep a temporary partition after cancellation. |

## Professional workflows and collaboration

| Step | Case | Measure | Fault to inject |
| --- | --- | --- | --- |
| decisions | decision.retry | Check approval receipts, allocation versions, remaining balances and writes after retry. | Accept two decisions against the same remainder. |
| review | review.compare | Compare visited differences, pages, approvals and projected edits after a retry. | Count a derived cache change as an authored edit. |
| output | output.retry | Track page visits, spool bytes, published copies, authorization changes and final cleanup. | Retain a cancelled output or publish an incomplete copy. |
| shared | workflow.template | Compare targeted records, preserved identifiers, generated totals and allowed output fields. | Include a restricted source field in a summary. |
| accounting | period.match | Count candidate groups, comparisons, unmatched records and retained allocations. | Expand an ambiguous group beyond its candidate budget. |
| construction | estimate.rate | Count affected assemblies, price updates, reused quantities and projection writes. | Reprice an unrelated cost code or apply one approval twice. |
| professional | workflow.approval | Reconcile decisions, retries, restricted exports and materialized edits across both workflows. | Publish a superseded approval after a correction. |
| workloads | suite.disposal | Compare each single-user module alone and together. Reconcile requests, retained state and cleanup. | Keep one shared reader after the last module closes. |
| host-checks | host.delivery | Compare adapter and automation outcomes, payloads, delivery retries and resource release. | Lose a receipt after a completed test delivery. |
| server-checks | server.release | Check command coverage, supported signatures, load evidence, production imports and missing measurements. | Remove an isolation result from a sample evidence set. |
| single-user | suite.modules | Compare enabled, unavailable and revoked capabilities with one core and no hidden jobs. | Register an unavailable module during startup. |
| readiness | plan.feedback | Verify the recorded decision and resolution of blockers before permitting shared editing. | Use a passing test in place of feedback in a simulated plan. |
| collaboration | session.reconnect | After hands-on acceptance, trace two real sessions, ordered edits, duplicate receipts and convergence. | Replay an accepted edit after writer replacement. |
| combined | suite.sessions | Attribute shared work once. Reconcile both visible outcomes, disconnected readers and cleanup after revocation. | Retain an old session subscriber after reconnect. |

Inject faults only through bounded test doubles or controlled synthetic cases. For an unsafe allocation, fail a test allocator on the attempted request before reserving any memory. For a disclosure case, assert against synthetic markers in an isolated test sink. Never submit a real duplicate delivery, expose private data or start collaboration before its checkpoint.

## Close a task

Record a short summary in the implementation handoff. Keep detailed diagnostic records private.

- Give the change, task, case, route, fixture variant, seed and reproducible command.
- State the expected and observed behavior, including the first correct visible response when applicable.
- Identify the owner, caller, phase, unit, expected work, measured work, comparison status and first unexplained difference.
- For a cache change, compare cold, repeated, changed, evicted and uncached results. Give calibrated charges, observed memory growth and release conditions.
- For connected work, separate the accepted revision, calculation attempt, publication and final display. Explain any cancelled work and outstanding resources.
- Name the injected fault and verify the check rejects it. State unavailable evidence and the next independent task.

A new consumer needs its own exercised route even when these examples already cover its data owner. A missing measurement stays open. Do not copy fixture contents, raw traces or machine details into public text.
