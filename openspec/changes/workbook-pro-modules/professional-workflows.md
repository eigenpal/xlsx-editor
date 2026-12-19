# Professional workbook workflows

Start with two repeatable jobs. Use existing module boundaries and avoid separate industry-specific calculation engines.

| Job | Inputs | Decision | Evidence |
| --- | --- | --- | --- |
| [Reconcile a period](../workbook-reconciliation/design.md) | Statement, ledger, period and mapping versions | Accept matches and explain outstanding items | Control totals, exceptions, source records and approval revision |
| [Update a construction estimate](../workbook-construction-costs/design.md) | Quantity schedules, rate library, quotes and approved changes | Accept scope changes and explain remaining exposure | Versioned breakdown, original budget, approved changes and forecast |

## First delivery

1. **Keep source identities stable.** Preserve account codes, item identifiers, leading zeroes, source revision and original text. Test sort, filter, insertion, a repeated import and an edited source row.
2. **Make bulk edits safe.** Support keyboard selection, visible-only copy and paste, fill down, paste values, skip blanks, transpose, multi-range edits and one-step undo. Show affected, hidden, protected and excluded row counts. Never change the target set silently. Refuse ambiguous shapes and stale filters.
3. **Explain the number.** Trace an authorized total to a source item, effective rate, formula and previous version. Distinguish a changed input, changed formula, changed filter and changed rounding policy. Return to the same selection, scroll position and filters after inspection.
4. **Review exceptions quickly.** Keep two sheets or revisions visible with independent panes and synchronized row selection by identity. Support next and previous difference, search by reference, batch review and undo before approval. Never accept an ambiguous match through a bulk action.
5. **Lock approved versions.** Pin the source versions, applicable policies, workbook revision, result generation and decision history. Keep the signed-off version accessible after corrections. Require renewed review of affected records. Separate a workbook edit, an approval decision and a delivery to another system.
6. **Produce a reliable handoff.** Include selected columns, filters, cutoff date, units, currency, totals and unresolved items. Repeat headings, show page numbers and reconcile page totals to the approved snapshot. Create a separate authorized projection for recipients. Never rely on hidden tabs to remove sensitive values.

## Ownership and acceptance

| Tool | Owner | Required check |
| --- | --- | --- |
| Keyboard navigation, split views, frozen headings, fill, paste options, visible selection totals | Core | Keyboard-only edits leave hidden rows intact and undo once |
| Preserved templates with named inputs, protected formulas and editable exceptions | Core and host | Creating a period or project copy leaves the approved original unchanged |
| Repeat imports, reusable mappings, duplicate detection and source comparison | Data preparation | Reordered input does not create duplicates or overwrite manual edits |
| Parameter trials, grouped matching, quantity and rate differences | Analysis and server | A cancelled trial changes neither workbook history nor approved totals |
| Formula checks, copied-formula outliers, constants replacing formulas and source traces | Audit | Find an overwritten formula in a long column without reading restricted values |
| Exception queues, decisions, reason codes, version locks and evidence | Review and host | A stale approval fails after a source revision changes |
| Cost or account breakdowns, drill-downs, variance charts and saved views | Pivot tables, diagrams and dashboards | A private filter never changes shared results |
| Repeated reporting and bulk workbook processing | Automation and server | A retried job produces one accepted result and a per-file failure report |

## Hands-on checks

- Filter a 1,000-row register to 12 editable records. Paste 12 values by keyboard. Verify 12 changed records and 988 unchanged records. Undo once. Repeat with a protected target and require atomic refusal.
- Compare two versions after moving rows, changing one rate and replacing one formula with a constant. Require two substantive changes. Show row movement separately. Restore the original selection by record identity.
- Reuse an approved template for a new period or project. Reset designated inputs only. Verify formulas, names, protection, linked objects, unknown parts and the previous approved copy.
- Export a restricted summary. Inspect hidden sheets, caches, formulas, notes, metadata and embedded objects for restricted values. Refuse export when an unknown part prevents verification. Keep the original workbook intact.

## Delivery order

Ship the shared editing and evidence checks first. Then complete one reconciliation and one estimate revision end to end. Add multi-entity reporting, linked schedules and advanced forecasting after the simpler controls pass. Keep host policy configurable. Never assume a jurisdiction, reporting rule or contract term.

## Shared controls

Use the [input cases](../workbook-data-preparation/design.md) and [decision journal](../workbook-review/design.md) in both workflows. Test each restricted CSV and TSV export with descriptions starting with `=`, `+`, `-`, `@`, tab and carriage return. Escape each value. Reopen it as literal text. Reject unverified output rather than delivering restricted data. Run the same bulk operation with source rows reordered and with a revoked reviewer. Verify stable identity and denial before disclosure.
