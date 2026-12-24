## 1. Ownership and evidence

Use the package license file, source headers, checks and notices of `packages/editor-api` with scope set to `packages/server/`. Cover the source directory and every distributed copy of `@xlsx-editor.dev/server`. Preserve separate third-party terms.

Keep `LicenseRef-EigenPal-Pro-Evaluation-1.0` and the legal filenames. Check the packed files and root scope notice. Keep the server private until a separate release decision.

Refuse browser resolution and test the actual browser bundles. Core exports typed inputs and operations. It never imports the server.

Keep calculation code out of browser workers too.

Use ECMA-376 Part 1 and the Transitional schema for the following decisions.

| Subject | Subclauses | Element and type |
| --- | --- | --- |
| Stored and calculated values | 18.3.1.4, 18.3.1.96, 18.18.11 | `x:c` (`CT_Cell`, `ST_CellType`), `x:v` (`ST_Xstring`) |
| Normal, shared, array and data table formulas | 18.3.1.40, 18.18.6 | `x:f` (`CT_CellFormula`, `ST_CellFormulaType`) |
| Modes, precision, iteration and completion | 18.2.2, 18.18.4, 18.3.1.79 | `x:calcPr` (`CT_CalcPr`, `ST_CalcMode`), `x:sheetCalcPr` (`CT_SheetCalcPr`) |
| Names and tables | 18.2.5, 18.5.1.2 | `x:definedName` (`CT_DefinedName`), `x:table` (`CT_Table`) |
| Evaluation order | 18.6.1, 18.6.2, 18.17.6.4 | `x:c` (`CT_CalcCell`), `x:calcChain` (`CT_CalcChain`) |
| Expressions, errors, dates, precision, representation and functions | 18.17.2 through 18.17.7 | `x:f` (`CT_CellFormula`) |

Scheduling, transport and budgets are project decisions. Require committed synthetic cases for behavior outside the standard.

## 2. Edit and result contract

The host explicitly enables a server connection. Bind authorization to the tenant, workbook, session and action. Use an opaque session generation on each open.

Keep one writer per workbook session. Acquire a lease with a monotonically increasing token. Check it at journal append, result publication and save.

Reject the previous writer after failover. Recheck authorization before replaying a receipt. Keep session state outside the workbook tree.

Do not retain workbook data in module globals.

1. Stream the file once into bounded storage. Open it inside an isolated process with existing read limits. Return a revision and a bounded view. Show stored values, including stale flags. Do no evaluation.
2. Send a versioned batch with generation, base revision, request ID and typed operations. Check the receipt before the base revision. Allow only public user edits. Reject inverse operations, `setFullCalcOnLoad`, `dropCalcChain` and internal writes. Check permissions, protection, shape, size and base before applying `WorkbookDocumentStore.transact`. Keep the live store private to the worker. Buffer notifications until the journal commit succeeds. Persist the accepted commands and receipt atomically before acknowledging. Reopen from durable state on journal failure. A no-op keeps its revision and schedules no work. A retry with identical content returns the receipt. Reject reused IDs with different content. Expired IDs require resynchronization.
3. Return accepted revision, invalidations and calculation state, or a typed refusal with the unchanged revision. Mark affected views stale immediately. During uncertain discovery invalidate the whole workbook in constant space. A client may show pending input. Keep it separate from confirmed values. Preserve refused edits for correction.
4. Calculate against a fixed revision outside the edit transaction. Track both revision and run ID. Coalesce rapid edits by taking the union of pending changes since the last published result. Cancel superseded work. Keep only one running and one pending calculation per session.
5. Publish an immutable result layer outside the tree. Check generation, revision, run ID and formula identities first. Swap the layer atomically. Read it through the connected view, automation, validation and subsequent calculations. Never commit results to the live store. A non-history transaction clears both history stacks and advances the store revision. Undo and redo create new edit revisions. Inspect committed `StoreChange.ops`, including inverse operations. Invalidate every restored row or part, including formulas outside the original selection. Rebuild when necessary.
6. Send ordered, byte-limited pages with generation, revision, run ID, sequence and a completion marker. Use bounded snapshots for the viewport and watches. Invalidate other ranges by version. Reject late pages. On gaps, reconnect or slow readers, discard partial pages and request a fresh view. Never combine pages from different results. A disconnect keeps unconfirmed input available for retry.

Expose calculation through supported workbook automation members such as `Application.calculate` and `Worksheet.calculate`. Preserve `load()` and `context.sync()` ordering. Bind reads after calculation to its committed revision or return a typed failure.

Check signatures against the inventory and record differences in the compatibility manifest. Transport messages stay outside the public workbook object model.

## 3. Incremental calculation

The connected engine replaces the isolated milestone's per-call graph, cached-input rules and comparison exceptions. Use private operations to build an index, apply a committed change, plan a scope and evaluate a revision. Keep the index revision beside the result generation.

Discard a partial update on cancellation or version mismatch. Build the graph lazily on the first calculation. Reuse the bounded tokenizer from the core store entry.

Index formulas by stable sheet identity and position. Share parsed expressions for repeated relative formulas. Store compact forward and reverse edges.

Index rectangles by sheet and interval, including empty addresses. Intersect ranges with sparse cell and formula indexes. Account for blanks arithmetically.

Derive execution order from dependencies alone. Never use `/xl/calcChain.xml` as a scheduling input. The file can contain obsolete entries.

Preserve the chain on unchanged round trips and apply section 5 on edits.

| Change | Work |
| --- | --- |
| Write, paste, clear, fill or delete | Query point and rectangle readers, including the first write into an empty range. Deduplicate the batch. |
| Replace a formula | Invalidate old readers before removing edges. Parse the replacement, add edges and invalidate new readers. |
| Rename, move, insert or delete a sheet, row or column | Apply existing structural refusals. Remap positions, names, shared groups and 3-D references. Rebuild when uncertain. |
| Change a name or resize a table | Rebind scoped names, structured references, calculated columns, totals and their readers. |
| Filter, hide or format | Track visibility and format readers, including subtotals and precision-dependent values. Skip unrelated formatting. |
| Refresh or invalidate a report | Block stale readers. Invalidate direct output references, report lookups and bound charts together. |
| Change settings or time | Invalidate affected date, precision and volatile readers. Use one supplied time and deterministic random stream per run for tests. |
| Change a dynamic reference or spill | Track selector reads and target reads. Invalidate old and new footprints, including blocked output cells. |

Walk reverse edges with an explicit queue. Include dirty prerequisites across sheets before evaluating readers. Reuse a cached prerequisite only with proof from a successful calculation and unchanged dependencies.

Publish the results of one time only. A scoped request at a new date withdraws each earlier result that depends on `TODAY`. At a new instant it withdraws those that depend on `NOW`. Include readers on other sheets, also when the request itself reads no clock. Do not calculate formulas outside the scope for this. Keep the withdrawn results apart from the dirty formulas, because no input changed and the order of the work turns must stay the same. Other volatile results, such as those of `OFFSET`, stay current. Walk the readers only when the time differs, and count each visit in the graph limit. A request that reaches the limit publishes nothing.

An imported cache alone supplies no proof. The first run may require a full calculation. The integration must replace the initial engine's stored-input shortcut and cycle exclusions before publishing results.

Use a stable topological order. Find strongly connected components with explicit stacks. Resolve dynamic edges in bounded passes until stable.

Reorder and recheck cycles after each change. If dependency discovery fails, invalidate conservatively. A full rebuild must respect the same limits.

An unresolved dependency blocks its readers. Never guess based on an old value.

Stream aggregates in stable order. Reuse bounded lookup indexes per input version. Share aggregate work only when coercion, error order and numerical results remain identical.

Charge index construction and every scanned item. Avoid repeated graph builds on value edits. Evaluate one component at a time under the single-core profile.

Preserve deterministic reduction order. Yield after a fixed work-unit count. Use 10 ms as a secondary responsiveness target. Check cancellation between chunks and before publication.

Let the supervisor interrupt a blocked process as a last resort. Account for cancellation, reopening and journal replay. Avoid rebuilding the workbook on ordinary supersession.

## 4. Calculation controls and feedback

- In `auto`, schedule calculation after a committed input change. In `manual`, accumulate invalidations until a request. In `autoNoTable`, defer data table formulas and their readers. Ordinary table columns still update.
- Support dirty workbook calculation, worksheet and range requests with prerequisites, full calculation and full dependency rebuild. Keep excluded readers stale. Respect `forceFullCalc`. A full calculation reuses valid edges. A rebuild discards them.
- Evaluate shared children at their translated positions. Commit array outputs as a unit. Detect occupied cells, merged cells, table boundaries and grid limits before placing a spill. Never overwrite unrelated content. Clear only obsolete owned outputs. Retry when an obstruction changes.
- Isolate one-input and two-input data table trials from live inputs. Limit their product before starting. For cycles, report participants and blocked readers. When iteration is enabled, bound count and delta by policy. Require evidence for initial values, order, convergence and rounding. Report nonconvergence without publishing guesses.
- Distinguish stored, stale, queued, calculating, current, unsupported, cancelled and failed states. A calculated cell error is a valid typed result. An unsupported operation is a diagnostic. Return a stable reason, affected address and bounded dependency path. Localize feedback through shared strings.
- Core supplies static signatures, argument hints, syntax feedback, name scope, formula display, basic errors and status. Expose trace and watch endpoints only to authorized audit clients. Paginate traces. Enforce the same read permissions on diagnostics.
- Update visible cell values, number formats, conditional formatting, validation results, totals, chart series and drawing labels together. Evaluate custom validation before accepting a restricted edit. Refuse when a mandatory check cannot run. Bind sort and filter keys to one verified result generation and edit revision. Refuse stale keys. Handle report refresh and linked data separately. Mark unrefreshed consumers stale. Never refresh an external source automatically. Keep layout and paint on the client.

## 5. Save and recovery

Pin the edit revision and result generation together. Keep an unchanged round trip free of calculation. For edited data with pending work, `calcOnSave` defaults to true, including in manual mode.

A plain save does not authorize automatic calculation before server task 6.4 passes. If a run is required, keep the published file unchanged. Return a calculation-required status. Offer explicit calculation followed by save, or an explicit stale save. Never accept a stale save on behalf of an unattended caller.

After qualification, request a bounded run before save when true and work remains pending. Do not recalculate a proven current revision. A completed run can include unsupported formulas. Save those with a visible incomplete status.

A timeout, cancellation or worker loss aborts the required save. Retain edits and offer an explicit stale save after recovery. With `calcOnSave="0"`, save without starting a run.

Results live in one worker and are not durable. An idle eviction or a worker loss drops them. Keep only the last revision with a delivered result, outside the worker. When a save finds no result for that revision, treat the results as lost. Return a calculation-required status with the same offers, also for an unedited revision and with `calcOnSave="0"`. Never return an unchanged copy in this case. Never calculate during restoration. The client then stops showing the earlier results as current.

A loss report identifies only the revision. It can arrive after a newer run for the same revision. The bridge then withdraws the result. An observation or a read of the same result does not restore it, because each can be older than the report. Only a run that started after the last report restores it. A run that was in flight at the report does not. A slow save reply in the client does not withdraw a result that arrived after the request. The client reads that result again.

A calculation of one sheet after a loss publishes a partial result. A save then records incomplete calculation. Only a workbook calculation gives the results of every sheet again.

Create a disposable store over the pinned immutable package. Share unchanged parts. Use `WorkbookDocumentStore.transact` there with a new internal typed operation for cache values and calculation flags.

Validate identity, type, output ownership and touched parts. Keep this operation outside the client operation union. Distinguish derived cache writes from input and formula changes.

Do not trigger stale or chain effects for cache writes. Preserve existing chain removal for actual formula edits. Discard the save store after serialization.

Use `n`, `str`, `b` and `e` for `x:c/@t` with escaped `x:v`. Write dates as numeric serials. Preserve formula text, unknown parts, extensions and settings.

For an unresolved cell preserve the previous cache if present. Never fabricate a replacement. Set `calcCompleted="0"` and retain or set `fullCalcOnLoad="1"` for incomplete work.

Clear a sheet flag only when all its formulas are current. Keep or set it on each unresolved sheet. Clear the workbook flag and set `calcCompleted="1"` only after proving the entire workbook current.

Keep conservative flags for unreadable parts. Use a revision-bound view for finer status while connected. Fall back to the file flags after reopen.

Keep the existing calculation chain removal rule for formula changes, including relationships and content types. Validate touched parts and stream the output into a temporary object. Publish only after success and revision verification.

Keep a bounded durable checkpoint and ordered edit journal. Replay typed operations without calculation after process loss. Persist logical edit revisions independently of store revision numbers.

Map each restored revision to the new store counter. Journal user commands, selection metadata, undo and redo in order. Never serialize inverse tree nodes as client commands.

Keep a checkpoint before the oldest retained undo entry and replay the retained history to rebuild both stacks. Preserve the advertised undo window on recovery. Reserve checkpoint space before compaction and verify replay before deleting the old journal.

Discard uncommitted results, restore receipts and mark uncertain caches stale. Never retry a failed calculation indefinitely.

## 6. Resource limits and failure containment

Use ESM child processes. Match the `engines.node` range of `packages/editor-api`. Run each resident workbook in a disposable child process.

Isolate the supervisor and other workbooks from its memory limit. Apply a hard process-group memory limit and CPU quota before accepting bytes. Include descendants, native allocations, buffers, mapped pages and temporary storage charges.

A heap limit alone cannot provide this guarantee. Refuse untrusted jobs when hard isolation is unavailable. Deny outbound connections, child creation and access to host secrets.

Grant only scoped file handles. Keep the supervisor on bounded messages. Never deserialize the workbook, graph or complete result there.

Use this initial acceptance profile. These are proposed limits. Measure before enabling the service.

| Resource | Policy |
| --- | --- |
| Host test envelope | 4 GiB, four CPU cores. Reserve 1 GiB for supervision and system use. Admit at most two 1 GiB workers. Keep 1 GiB spare. |
| Worker | One CPU core. Refuse new work at 768 MiB estimated or sampled usage. Hard limit 1 GiB with swap disabled. |
| Calculation queue | 32 requests globally, four per tenant, one pending run per workbook. Limit metadata to 64 KiB per request. Reject excess before buffering bodies. |
| Transport | 256 KiB pages, four outstanding pages per session. Cap total in-flight bytes across sessions at 16 MiB. Disconnect blocked receivers. |
| Storage | Reserve 1 GiB per active workbook, 256 MiB per idle workbook and 1 GiB for one temporary save. Limit total storage to 4 GiB. |
| Time | Per job, 30 CPU seconds and 60 seconds elapsed. Queue expiry 10 seconds. Terminate after 250 ms without cancellation acknowledgement. |
| Lifetime | Evict idle workers after at most five minutes. Limit to two active and four idle sessions and 1,024 recent receipts each. Keep an expiry watermark. |

Use a separate edit queue with eight batches and 512 KiB per session. Pause intake before that limit. Keep unaccepted edits on the client.

Expiry of a calculation preserves its invalidations for the next run. Reserve memory before admission, including resident sessions, staging, serialization and recovery. Allow at most two pinned revisions per worker.

Charge retained rows, parts and selections against a 64 MiB history budget. Compact history only at a recoverable boundary. Refuse an edit before exceeding the budget if compaction fails.

Include input, scratch files, journal, checkpoint and compaction copies in each workbook storage reservation. Always reserve one save slot. Serialize saves.

Reject a save before writing if its output bound exceeds 1 GiB. Require active storage plus idle storage plus the save slot to fit the global storage limit. Compact idle sessions to 256 MiB of storage.

If compaction fails, retain the active slot and its full reservation. Charge both sides of any transition until ownership transfers. Refuse admission when a slot is unavailable.

Every resident worker occupies a worker slot, including an idle or terminating worker. Before launching a third worker, reclaim the least recently used eligible idle worker. Exclude workers with pending edits, saves or pinned readers. Verify the durable checkpoint, replay boundary and idle storage reservation before eviction. Release the slot only after exit and resource reclamation. Refuse admission with a capacity reason if no safe eviction is possible. Never start a third worker while waiting.

Expire idle sessions after the agreed retention interval. Never discard an acknowledged edit to admit another session. Use the lower of configured and available resources.

Enforce global and tenant quotas together. Schedule tenants in weighted rotation with reserved capacity for small edits. Rate-limit retries and progress updates.

Charge CPU across retries, validation, graph rebuilds and nested functions. Never reset a budget inside a function. Use checked arithmetic before sums and products.

Charge before allocating, including temporary copies. Bound decompression, XML, strings, tokens, depth, nodes, edges, interval hits, array dimensions, output bytes and iterations. Use fixed work units per primitive operation.

Check cancellation between bounded chunks. Sandbox expensive native calls or refuse them. Use bounded pattern matching.

Use independent watchdogs for elapsed time, CPU and resident memory. Stop a stalled process group even during parse or save. A soft refusal returns the exhausted resource.

A hard exit reports worker loss unless the limit event proves its cause. Reclaim tokens, handles and temporary files on every exit. Quarantine repeated failures by input revision.

Keep other sessions responsive. In production record only bounded counts, timings, peak memory and reason codes. Keep resource enforcement independent of diagnostic collection. Exclude input contents in every build. Use [server diagnostics](diagnostics.md) for detailed synthetic tests. Implement each measurement with its owning boundary.

Use separate finite server work ceilings for the connected engine. Keep the first engine's benchmark caps for isolated tests. Derive server work units from the measured cost of each primitive and the CPU allowance.

One step meter counts a pass of at most 200,000 steps and 12,500 formulas. Give each function with a high cost for each cell an allowance inside that meter. Give the same to an ordinary call, such as a lookup, `SUM` or `GCD`, when its range is large. A small ordinary call runs in its normal place. Run the formulas in stages: small formulas, large ordinary calls, then calls with a high cost for each cell. A call that would pass its allowance gives the unsupported result `work-limit` with the function name. The allowance never raises the pass limit.

All the passes of a run use one step count. A pass ends after its small formulas when one of them read an input before its result, such as a new target of `OFFSET`. The next pass keeps each settled result and pays only for the formulas with no result. So a large call cannot use the steps of a small total. When the small formulas of the first pass reach the limit, the run publishes nothing. In a later pass, or for a formula that an earlier run refused, refuse only that formula. Before another pass, check that the graph visits can cover it and the publication. If they cannot, publish the settled results and refuse the formulas that still wait. A graph limit in the first pass still stops the run.

A formula that waits can reuse a finished call at the same position in the same pass. Keep only a scalar result that took at least 32 steps. Skip text longer than 128 characters. Record the inputs again on reuse. Discard these results before the next pass.

An explicit request also calculates the formulas with the reason `work-limit` and their readers. Keep the most steps that each one had, with the steps for totals that the pass keeps. In its first turn, an expensive call leaves a quarter of the free steps to the others. A refused formula then gets all the free steps, because equal formulas could otherwise all fail in each request. Put it after the other large calls unless its shared part alone is at least 5/4 of the steps that it had.

Never spend the same number of steps on a refused formula again while its inputs do not change. After an edit, or with a volatile input, the same number can be sufficient. Run such a formula after all the others when it can have no more steps than before. So a formula that can never fit uses the free steps of a few requests at most, and then the others get them. Such a request can end with no new result. Volatile formulas run again in each request, so their results do not add up over several requests.

A volatile formula and its readers can use most of each request, with or without a result. When a refused formula can keep its result until an edit, let all the volatile ones wait for it, and give it all the free steps at once. They can then have the reason `work-limit` for that request. When the turn gives no result, let the volatile formulas go first in the next request, and give the refused ones the rest. After that, the refused ones have the turn again. So once a volatile total has a result, and it fits beside the small formulas and the other volatile ones, it misses two requests in a row only when the first one gave a refused formula its result. After a workbook opens, its first result can take three requests, or more while other formulas get results. A volatile formula also yields when it already waited for a refused input. Else it could use its steps directly after that input in each request, and leave none for an unrelated refused formula. A refused formula never uses the same number of steps again. With many formulas that never fit, a volatile total can still miss about one request for each of them, and again after an edit that changes them. A cancelled request does not use a turn, and neither does a request for cells that need no large volatile formula. A range that a refused call did not finish is only a possible read. A volatile formula there does not count as an input of the refused one.

A real cycle has no value until an edit or a changed volatile input. Keep its proof, and do not calculate it again in a retry. The same applies to a formula that finished its large calls but has no value because an input has none. Calculate it again when that input gets a value.

Keep the known reads of a refused formula when its new trace holds a part of them in the same order. The trace has gaps, because a refused call never reports its range. Without those reads, a formula starts before an input that has no value, and repeats its large total in each request. An unrelated total can then wait without end. The kept reads are only edges and never supply a result. Inside one request, use a finished formula with no value again only when each input has the same value and the same state.

Keep the reads of a large formula when a later pass finds it in a cycle and has too few steps to calculate it again. Give the members the reason `work-limit`, because the pass did not prove the cycle. The next request then finds the cycle in its first pass. A cycle through the branches of `IF` stays unproven when two members each need more than half of a request. Other cycles with several large members, or with a volatile one, can stay unproven too. Their members then use steps in each request, and a large unrelated total can stay without a result.

An automatic request does not try the refused formulas, so no loop can start. A request for a part of the workbook that recovers a formula marks its readers outside that part as out of date.

Share the reads of conditional functions within one pass. Ranges on one sheet with the same columns use one scan when each starts on the first row of the scan or on a lower row that it has reached. A scan grows only downward, so a range that starts higher needs another scan. The formula order and the first rows therefore change the number of steps, and can change which calls pass their allowance. They never change a published value. Keep the keys of `LOOKUP` in the same store after one call read all of them and found them valid. A later call over the same line searches them and still reports the whole line as its input. In one pass, keep the total of `SUM`, `AVERAGE`, `MIN`, `MAX`, `COUNT` and `COUNTA` over one range too. Never reuse a scan, keys or a total in a later pass, because a formula input can change.

Name `work-limit` as the diagnostic of the run when at least one formula has it, unless the run has a cycle. Send the client the fixed reason `limits` with the state `current`. Send the same reason with the state `failed` when the run stopped. Repeat the reason when a client connects again. The file has no field for it.

If no cycle or work limit takes priority, give `text-conversion` when a formula needs an unsupported conversion to or from text. Append the diagnostic to the list of codes. Keep older codes in place. Send this reason only for a published run. Send it only after the client sets `textConversion` to `true` in its `hello` message. A client that does not know the new reason would discard the whole message. Clear this choice at the end of the channel. The client can suggest a check of text values without receiving any cell address, value or formula in the reason. The reason describes the workbook. A view with all its results keeps its normal status.

Only trusted configuration can lower these ceilings. Never accept limits from workbook settings. Start with the existing bounded workbook reader.

Apply lower limits through `resolveLimits`. Check actual expanded bytes and element counts incrementally. Never trust archive size declarations.

Derive the element budget from measured peak bytes per element with a safety margin and remaining worker memory. Compare charged and observed peaks per phase. Count allocator overhead and temporary copies.

A sparse calculation graph cannot reduce the cost of the original tree. Measure parse, transaction copies, history and save separately. For files beyond that envelope, plan a paged core store.

Index worksheet blocks on disk, retain opaque bytes, and load bounded windows with eviction. Keep copy-on-write pages, transactional indexes and streamed serialization under the same validation rules. Require equivalent edits, refusal reasons and saved content before using this path.

Never bypass existing parse limits.

### Memory accounting

Keep at most two pinned result layers, including readers and pending publication. Drop a slow view before admitting a third. Measure retained bytes per parsed expression, cell, forward edge, reverse edge, interval, lookup key and result. Charge each allocated block once and count references separately. Include unshared copies, spill buffers and pending messages. Sample cold, warm and peak phases on sparse and paged workloads. Compare worker growth over a warmed baseline with estimates. Require the conservative estimate plus a fixed 32 MiB reserve to cover observed growth in every phase. Fail calibration on underestimation. Investigate excess reservation above twice the observed growth for workloads over 64 MiB. Keep independent hard limits active during calibration and normal jobs.

## 7. Optional handlers and publication order

Use the [module contract](../workbook-pro-modules/design.md). A result generation consists of session generation, logical edit revision and run ID. Check the writer token, authorization version and source versions separately. A run ID never substitutes for an edit revision.

- Load only host-installed, compatible pure planners from optional peer modules. Never import client controls. Negotiate operation kinds, schema versions, read limits and allowed actions at connection and again after a capability change. Recheck every request. Refuse unavailable handlers before staging. Do not accept client-supplied cache or XML writes.
- Classify requests as authored edits, derived jobs or save-copy writes. Report definition and chart edits enter history. A pivot refresh is a derived job. It never advances the edit revision or clears redo. An approved data import into editable cells enters history, even on repeat. A preparation preview remains a derived job. Keep a bounded durable refresh receipt with its source versions and result identity. Recover the last verified layer when available. Otherwise mark results stale and require a new authorized refresh.
- Maintain a sparse output ownership index for tables, spills, data tables, query outputs and pivot reports. Reserve both old and proposed footprints while validating. Refuse overlapping writers before publication. Resolve reads through the active result layer, including direct cell references into report output. Protect spill, data table and pivot outputs from direct edits. Imported query cells remain editable. Track imported areas for collision detection and explicit replacement only.
- Mark all report outputs stale on a source change. Block dependent report functions, direct cell readers and chart data. Refresh only on an explicit request or an authorized automatic refresh policy. Calculation on save does not request refresh. Order source formulas, eligible report refresh, report output, downstream formulas and chart caches by dependencies. Disallow mixed cycles without verified semantics. Invalidate charts on visibility, label or formatting changes too.
- Add typed save-copy operations for report definitions, records, output and invalid flags. Verify ownership of `c:numCache` (`CT_NumData`, 21.2.2.120) and `c:strCache` (`CT_StrData`, 21.2.2.199) before updating them. Preserve unresolved prior caches on stale saves. Refuse a save when an object cannot be preserved safely. Never export hidden data through embedded caches. Restrict the entire download when the viewer lacks full access.
- Keep basic diagnostics and progress available through core. Advanced trace exploration belongs to `@xlsx-editor.dev/pro/audit`. Run chart fits and trend calculations under the same budgets as numerical worksheet functions. Require a tested method, source mask, coefficients, residual checks and explicit handling of insufficient or singular input.

## 8. Effective cell ownership

Calculate once per authorized workbook run under the writer's scoped authority. Never grant the writer implicit access to external data. Authorize the initiating action and every input source. Keep one canonical result layer for that run. Authorize each delivery separately, including derived values, traces and cached exports. Exclude restricted data before serialization. Never use a viewer-specific filter to change a cell result, chart cache or shared report. Personal projections use separate view versions and cannot enter canonical history or save operations.

Resolve each cell against the authored store and the active layer before accepting a write. The layer includes the current report region and tombstones for obsolete report cells. A tombstone masks only the identified old report output. It cannot mask a later user value. When a report shrinks, allow input in a released cell. Journal the authored value and its ownership. When undo or redo restores content under newly expanded output, invalidate the conflicting derived layer first. Restore the authored entry and mark the report and its readers stale. Never refuse history solely because of derived output. If recovery loses the layer, retain ownership exceptions from accepted edits. Never resurrect obsolete output over those edits.

On the disposable save copy, remove only superseded cells still owned by the previous report. Apply verified result cells next. Preserve winning authored cells and check their values last. Do not replay user operations twice. Validate the final state in one typed transaction. For an unrefreshed report preserve prior safe caches and mark the cache invalid. If that report blocks a formula, complete the save with `calcCompleted="0"` and stale flags. Block publication only when the file cannot represent the resulting ownership safely or a required job fails.
