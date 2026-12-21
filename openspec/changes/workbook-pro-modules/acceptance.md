# Integrated acceptance plan

The first complete path is a quantity edit that updates a total and survives reopening. Add a chart, report and dashboard only after the underlying result is reliable. Each stage keeps the earlier tests. Start at the writer. Repeat connected cases through both adapters once the transport exists.

## First case evidence

These are test plans. Generate the fixtures independently of the editor. Write the expected answers before running either case. Record each fixture digest with the test result. A missing answer invalidates the plan.

| Case | Fixture | Caller | Owner | Expected result | Expected work | Injected fault |
| --- | --- | --- | --- | --- | --- | --- |
| file.offline | items-protected.xlsx | Grid quantity input and local save | Core store and preview readers | B2 becomes 4. Stored D2, D3 and D4 remain 10, 21 and 31 with a stale indication. Undo restores 2. | One history entry, zero requests and zero evaluations. A refused sort writes nothing. | Ask for a calculation on open or display 31 as current after the edit. |
| file.move | items-editable.xlsx | Sort by item, descending | Core record planner | B precedes A. The note follows A to row 3. Undo restores the original note at A2. | One atomic edit and one inverse. No rewrite of the unrelated extension. | Exchange values alone and leave the note at A2. |
| file.blocked | items-opaque.xlsx | Sort by item, descending | Core record planner | The unknown extension on a moved record blocks the sort. Reopening preserves both original records. | Zero accepted edits and zero history entries. | Drop the extension or move only the first row. |
| quantity.manual | items-manual.xlsx | Explicit writer calculation after B2 changes from 2 to 4 | Server writer and calculation worker | D2 changes from 10 to 20. D3 stays 21. D4 changes from 31 to 41. Reopen shows 41. | One receipt, two evaluations at D2 and D4, zero graph rebuilds and zero extra evaluations for a second reader. | Repeat the D3 evaluation or apply a retried edit twice. |

Use the two lines and formulas in section 2 for each case. Put the note on A2. For the local edit, unlock B2 and keep the formula column locked. Use a hidden row outside the records. For the editable copy, remove protection and keep the unknown extension on an unrelated object. For the blocked copy, attach it to the record instead. Keep the manual case independent of optional objects. Verify both formula text and stored values after reopening. Compare the relationship targets and the bytes of untouched opaque parts.

## 1. Standalone workbook

Use an input sheet with a table of items, quantities, prices and stored line totals. Include a hidden row, an existing note, a protected formula column, a linked chart and a saved report. Keep an unknown extension on a separate object. Record the expected parts, relationships and untouched content.

- With core only, open the workbook without network traffic. Check formatted values, note position and saved previews.
- Change a quantity. Check pending results and visibly stale dependent objects. Refuse a sort on a stale total.
- Check refusal when sorting would move a protected cell. Repeat on a separate editable copy without that restriction. Sort a safe literal column where all metadata can move. Check row identity, note movement and undo.
- Repeat with an unverified extension attached to the movement. Require refusal and exact preservation.
- Save, reopen, undo in the original editor and save again. Verify both copies with schema and repair checks.

## 2. Connected workbook

Use item A with quantity 2 and price 5. Use item B with quantity 3 and price 7. Use B2:B3 for quantities, C2:C3 for prices, D2 for `=B2*C2`, D3 for `=B3*C3` and D4 for `=SUM(D2:D3)`. Use the stages below to check the [server tasks](../server-workbook-calculation/tasks.md). Later stages do not block the earlier writer checks.

| Server task | Action | Required result |
| --- | --- | --- |
| 2.4 | Supply a pending revision to the save policy before automatic work is enabled. | No implicit run. Request explicit calculation or an explicit stale save. Test a supplied current result separately. |
| 3.7 | Calculate explicitly in manual mode at the writer. Change B2 to 4. | Start at 10, 21 and 31. D2 and D4 remain stale until the next calculation. |
| 3.7 | Calculate again, save the current result and reopen. | Evaluate only D2 and D4. Verify 20, 21 and 41 after reopening without evaluation. |
| 3.7 | Stop a disposable worker after durable acceptance. Recover the receipt and test undo and redo. | Recover the edit exactly once. Preserve the advertised undo window. |
| 8.3 | Attach a second reader to the same proven result. | No extra evaluation or graph rebuild. Detect a deliberate duplicate evaluation. |
| 5.6 | Repeat the manual case in both adapters. Hold a result before delivery. | Display the accepted quantity, mark affected totals stale or pending, then show 41. |
| 5.5 | Submit a second edit during calculation, deliver replies out of order and disconnect. | Reject obsolete replies. Preserve pending input and show unavailable actions until recovery. |
| 8.4 | Trace both inputs through delivery and paint. | Attribute delayed work to its original input. Verify the next visible response independently. |
| 6.4 | Verify automatic calculation in isolation before enabling it. Repeat the edit automatically and return to manual mode. | Check affected cells and both save settings. On a pending revision, only the qualified default save starts a run. |

## 3. Report and drawing integration

Start a fresh case from the two input rows. Create a report grouped by item and a chart bound to the report. Add an indicator showing the grand total. Add one direct output reference and one report lookup.

- Edit quantity 2 to 4. Under manual refresh the source total becomes 41. The old report total 31 remains stale.
- Refresh the report. Require 41 in the report, chart source, dashboard and both readers.
- Apply an item B filter to a personal view. Expect a filtered total of 21. Keep the source total at 41.
- Add a second chart using the same source. Move it 100 times during one drag. Expect one authored transaction.
- Block a growing report with a spill. Require an atomic refusal. Reverse the ownership conflict and repeat.
- Verify report deletion, chart rebinding, unknown fallback handling and undo. Save and reopen after each successful operation.
- Remove the pivots entry. Verify the available chart editor cannot modify the report definition.

## 4. Analysis, preparation and review

- Preview an append of item C with quantity 1 and price 9. Check that the source remains unchanged. Commit once. Expect a total of 50 from the previous 41. Undo and expect 41.
- With A at 4 and B at 3, solve for a grand total of 51 by changing A. Expect quantity 6. Verify no mutation before acceptance and one edit afterward.
- Trace the result through the grand total, first line and input. Compare against a restricted viewer with summary-only access.
- Compare the two revisions. Separate the quantity edit from changed formulas, report outputs and chart caches.
- Revoke access before a download. Require refusal without exposing source rows, diagnostic values or fallback images.

## 5. Concurrent editing after the checkpoint

Use two independent authenticated sessions. Pause one during an input draft. Commit a structural change in the other. Require explicit conflict resolution for a lost target. Retry a lost receipt and recover after writer replacement. Verify both views converge. Undo one participant's change without overwriting the other participant's input.

## 6. Work evidence

Run the applicable [work checks](work-checks.md) during each step. Start each check with a verified answer. Repeat single-user cases independently. Run the two-session cases only after the collaboration checkpoint. Prove a slow or incorrect second input cannot pass on the first input's result. For two readers, trace requests, shared builds, repeated traversal, late publications and disposal. Repeat with one reader hidden and then removed. Confirm that remaining subscribers still receive the right update. Trace one edit from local feedback through acknowledgement, calculation and delivery to the correct visible value. Count cancelled work and retained resources. A missing phase or an overflowing recording cannot certify complete coverage. Reproduce one injected regression per case. Require the report to identify the failing owner, caller, phase and unit. Confirm an agent can repeat the case from its case ID, variant, seed and command without copying workbook contents.

## 7. Release evidence

For each case record the fixture digest, enabled modules, expected operation count, access scope, initial revision, accepted edit sequence, final results, stale states, refusal reasons, work counters and retained memory. Check exact formula and object identity, visible output, unmodified parts, schema validation and repair records. Never store private workbook contents in reports. A missing dependency or omitted case remains a gap. Check the [server workload matrix](../server-workbook-calculation/validation.md) and [action contracts](../workbook-action-performance/design.md) separately.

## Check the plans locally

The following rehearsal archives only a disposable copy. It checks dependency order without closing active work. The archive command warns about unfinished tasks because these are proposals. The rehearsal checks how deltas combine. It cannot authorize closing an unfinished change. Apply the base editing and structure requirements first. Keep the coordinating change active until the end. The remaining order follows the last row for each change. The helper also reads completed task files in the archive.

```sh
sh <<'PLAN_CHECK'
(
  set -e
  openspec validate --all --strict
  temp=$(mktemp -d)
  trap 'rm -rf "$temp"' EXIT
  cp -R openspec "$temp/"
  cd "$temp"
  changes="workbook-table-editing workbook-everyday-editing workbook-diagrams
    workbook-pivot-tables workbook-data-preparation workbook-analysis
    workbook-dashboards workbook-review workbook-reconciliation
    workbook-construction-costs workbook-action-performance workbook-host-integration
    server-workbook-calculation workbook-collaboration workbook-pro-modules"
  for change in typed-ooxml-workbook-editor workbook-structure-editing workbook-formulas $changes
  do
    if test -d "openspec/changes/$change"
    then
      openspec archive "$change" --yes
    else
      set -- openspec/changes/archive/????-??-??-"$change"
      test "$#" -eq 1
      test -f "$1/tasks.md"
    fi
  done
  for capability in workbook-cell-editing workbook-cell-values workbook-formula-engine $changes
  do
    openspec validate "$capability" --type spec --strict
  done
)
PLAN_CHECK
```

## Additional ownership cases

- Filter one viewer's dashboard to B. Expect 21 there, 41 in the shared report and 41 after reopening. Apply the same filter as an explicit shared report edit. Verify a single undo entry followed by a derived refresh.
- Shrink a report and type into a released cell. Save and restart the worker. Verify the typed value both times. Expand the report across an empty cell. Undo a previous clear there. Verify the restored value wins and the report becomes stale.
- Change a materialized import cell manually. Preview a repeat import and decline replacement. Verify the user's value remains.
- Rename a report with a bound chart while only the pivots module is present. Verify the new name and unchanged unrelated bindings.
