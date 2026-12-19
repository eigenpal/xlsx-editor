## First investigation

Run these checks at the repository root. The first command runs existing assertions. The grid commands hold the edit and visible window fixed while changing unrelated rows. The final command also measures a worksheet switch. Use these short runs to check work counts only. Three samples cannot establish a latency percentile.

```sh
bun test scripts/bench/edit-bench-gates.test.ts
bun run bench:edit -- --rows 500 --workbooks grid --runs 3 --warmup 1
bun run bench:edit -- --rows 2000 --workbooks grid --runs 3 --warmup 1
bun run bench:edit -- --sheets 10 --workbooks sheets --runs 3 --warmup 1
```

The [existing pins](../../../scripts/bench/edit-bench-gates.test.ts) document one 2,000-row case. A numerical commit measures one row, reads 1,999 cached row heights and indexes 40,000 cells. Keep these checks until the optimized path proves equivalent. Lower the allowed work when each cost disappears. A cache hit on every unchanged row still counts as a visit.

1. Trace `WorkbookDocumentStore.transact` through the changed row, touched-part validation, worksheet facts and editor snapshot. Record row-list copies, ordering checks, blocked cells, formula detection, array ranges, shared masters and string table copies.
2. Extend [the worksheet index recorder](../../../packages/core/src/store/workbook/sheet-index.ts) with copied keys, rebuilt blocks and sorted entries. For a value replacement with stable coordinates, reuse unaffected index blocks. Update the changed cell and its row. For insertion or deletion update ordered membership, sparse bounds and hidden intervals. Verify first and last cells after shrinking.
3. Replace whole-sheet height enumeration on ordinary edits with indexed row offsets and deltas. Invalidate wrapped rows when their font, width, text or merge changes. Keep geometry separate from cell membership.
4. Compare the updated index, validations, snapshots and geometry with a newly opened equivalent workbook. Preserve exact refusal reasons, transaction atomicity, unknown content, selections and undo behavior. If a change lacks sufficient proof, rebuild exactly. Record the reason. Never skip validation to meet a budget.

## Ownership and measurement

Use one typed function for each query. Prefer a point or interval lookup to enumeration. Share an answer within an action before retaining it across actions. For each read record its stable identifier, owner, callers, input identity, result size, invalidation and release rule.

| Owner | Reads and retained state | Invalidation examples |
| --- | --- | --- |
| Store | Worksheet indexes, typed references, format records, protection, sparse bounds | Changed rows, part replacement, name scope, structural edits |
| Cell formatting | Resolved formats, display text and conditional rules | Value, style, rule, theme, number settings or calculated result |
| Layout | Text measures, row offsets, merged areas, anchors, visible regions | Width, wrap, font availability, zoom, pane or drawing change |
| Editor | Selection, command eligibility, draft and read-only state | Selection, draft, permissions, history, host capability or revision |
| Adapters | Visible controls, subscriptions, focus and accessibility text | Open, close, mount, unmount and selection |
| Server | Parsed expressions, dependency ranges, dirty nodes, lookup indexes | Changed inputs, dynamic targets, settings, source versions or lost proof |
| Pivot tables | Shared cache, groups, filters, measures and output membership | Source version, field layout, filter, access change or refresh |
| Diagrams | Binding membership, point data, label geometry and visible drawing commands | Source, axis, style, theme, size or viewport change |

Instrument the caller before any list conversion or copy. Count calls, unique inputs, visits, copied bytes, builds, result items, cache hits, evictions, retained byte estimates, validation passes and fallback reasons. Calibrate browser estimates against observed growth under the [diagnostic contract](diagnostics.md). Attribute each event to an ephemeral action ID, route, caller, phase, session generation, edit revision and result generation. Carry the parent ID through asynchronous jobs, page delivery, cancellation and paint. Separate draft and committed results. Record shared jobs once and list their consumers. Report physical execution separately from per-action attribution. Avoid cell contents, formula text, sheet names, document IDs and persistent object identities in reports.

Keep bounded event buffers and aggregate counters. An overflow marks the run incomplete. Limit caches by entry count and retained bytes. Count history roots, undo snapshots, job references and pending views. Weak keys alone cannot bound memory while old versions remain reachable. Release on close, revocation, cancellation or eviction. Verify a miss produces exactly the same answer.

## Work contracts

These are targets for the specified cases. Existing tests remain authoritative until each target has evidence.

| Action with fixed visible input | Required work | Forbidden work after warm-up |
| --- | --- | --- |
| Move selection across ordinary cells | Active cell, format, visible selection and command state | Sheet scan, index build, all names, server calculation or save |
| Open and close a pane | One initial bounded view, then unsubscribe | Hidden pane reads or continued updates |
| Type during composition | Draft text, caret and hints | Workbook transaction, dependency traversal or upload before commit |
| Commit one scalar in a stable row | Validate affected facts, update the row, dirty readers and visible output | Full index rebuild, every cached row, unrelated worksheet or whole workbook upload |
| Paste a rectangular block | One validated batch, deduplicated invalidations and history entry | Independent full validation and graph build per cell |
| Scroll with fixed zoom | Newly visible cells, headings, drawings and clipped regions | Formula evaluation, report refresh or offscreen object layout |
| Switch to a visited sheet | Reuse unchanged facts and update visible geometry | Rebuild independent sheet indexes |
| Change a font or width | Affected measures and positions | Parse formulas again or refresh unrelated data |
| Open a formula watch | Authorized bounded result and subscription | Recalculate unrelated cells or retain closed watches |
| Edit one independent input | One dependent evaluation in the independent-pair fixture | Rebuild graph or scan all formulas |
| Filter one report | Reuse source and recompute affected aggregates | Rebuild unchanged source or refresh every independent report |
| Drag a chart | Local transform preview and one final transaction | Source scan, formula job or cache rewrite on each pointer move |
| Change one data point | Affected series, scales, labels and dependent objects | Rebuild unrelated charts, tables or sheets |
| Undo and redo | Validate restored rows and parts and invalidate affected readers | Stale data reuse or extra history entries for derived results |
| Save | Pin one revision, validate and serialize required content | Repeated package builds for the same save delivery |

Measure cold, repeated, changed, restored, evicted and cancelled cases. Scale unrelated rows, worksheets, strings, formatted blanks, formulas, charts, groups and hidden cells independently. Hold viewport size, visible outputs, affected fan-out and permissions fixed. Then vary true output size. Charge legitimate output work separately from discovery. Check visit identities as well as totals. A duplicate visit can hide a missed item.

## Coverage and decisions

Discover actions independently from tests. Enumerate `CHROME_GROUPS`, slot IDs, menu entries, key bindings, public methods, automation batches, pointer gestures, clipboard, composition, server messages and subscriptions in both adapters. Key a route by action, input source, binding and context. Verify the resulting state before accepting counters. Test absent, hidden, single and duplicate consumers. Exercise permission and protection changes between a read and a write. Always revalidate at commit. A shared toolbar answer must never authorize an edit.

Add a development inventory under `scripts/bench/`. Compare discovered routes with cases on both base and proposed revisions. Report uncovered existing routes. Fail new omissions, lost coverage, obsolete entries, changed answers and measured excess work. Require a reason and owner for each exclusion. Flag direct enumeration in frequent handlers for inspection. Follow helper calls in measured tests. A static warning alone does not establish a regression.

Use the [diagnostic contract](diagnostics.md) for proposed commands, report fields, attribution, display checks and injected faults. Start these checks with the first implementation. Use the [work checks](../workbook-pro-modules/work-checks.md) to choose cases. Use the same counters and diagnostics locally and in CI. A failure identifies route, fixture, read, caller, expected and actual work. Compare only matching inputs, work definitions and runtime profiles. Keep timing advisory for variable development machines. Measure median, p95 and p99 separately for queue, CPU, first feedback, final visible result and save. Report pauses, dropped frames, process memory, retained heap and bytes transferred. Require enough samples for each percentile. Enforce the server isolation profile separately. A fast run never excuses a memory breach or incorrect answer.

## Initial measurements and missing counters

Start with `CHROME_GROUPS`, `ChromeSlotId`, key bindings and `scripts/parity/parity.contract.json`. Expand to gestures, subscriptions, automation and server messages after the first command cases. Keep attribution, stack inspection and the read inventory in test wrappers. Verify their absence in built packages.

Reuse the existing row height and worksheet index recorders. Inspect the layout, host, cell-child and protection recorders too. Add separate counters for `blockedCells`, `masterCells`, `arrayRangesOf`, formula scans, `sheetFacts`, `touchedPartViolation`, `sortedKeys`, `hiddenLines`, shared string copies and cross-sheet structure checks. Pin each baseline independently. A reduction in one counter cannot cancel a regression in another. Track currently linear work explicitly until each optimization passes. Never relax a limit to accept it.

Add generated sheets with shared and ordinary formulas, wrapped rows, merges, conditional formatting and anchored objects. Exercise formula insertion, stale flags, chain removal, paste, clear, insert, delete, font changes, column width, undo and redo. Run 200 seeded edit sequences with a refusal and a structural operation. Compare fresh and incremental reads in both orders. Check problem ordering, membership, value types, geometry, hidden rows, stale indicators and history after each action.

Measure history by unique retained weight, including inverse row sets and shared package roots. Test 200 large undo entries. Propose a 64 MiB retained-history target for the connected profile. Measure and ratify a separate finite standalone budget before changing retention behavior. Never silently split an atomic edit or drop an advertised undo entry. Refuse before commit if required retention cannot fit. Collect at least 20 observations for p95 and 100 for p99. Label smaller samples insufficient.
