## Start with bank and ledger reconciliation

A reviewer must be able to move from a difference to its source rows and back without losing filters. Use [data preparation](../workbook-data-preparation/design.md) for normalization and [analysis](../workbook-analysis/design.md) for bounded server matching. Use review for decisions and audit for authorized source traces. Keep daily grid navigation and selection in core.

1. Select the entity, account, period, currency, statement version and ledger version. Capture opening and closing balances, source row counts and signed control totals before transformation. Keep the source identifier, import batch, original text, row identity, posting date and value date. Preserve leading zeroes. A row position or amount alone cannot identify a transaction.
2. Normalize debit and credit direction explicitly. Check missing accounts, duplicate identifiers, reversed entries and out-of-period dates. Separate invalid rows from unmatched rows. Show exclusions in the control totals. Never silently discard a duplicate.
3. Keep transaction currency and reporting currency separate. Require rate source, quotation direction, effective date and precision. Reject a missing rate. Do not fetch one. Compare amounts in one approved currency and scale at a time. Keep original precision. Use bounded decimal or scaled integer arithmetic for control totals outside worksheet evaluation. Record the rounding stage and any residual. Never silently write a rounded difference to balance a report.
4. Index by scope, signed amount, reference and date. Find unique exact matches before proposing split or grouped matches. Support one-to-one, one-to-many, many-to-one, partial allocations, reversals and explicit fees. For ambiguous many-to-many cases, require manual allocation. Limit date windows, candidates, group size, steps and memory. A search limit means incomplete search. It never proves uniqueness or absence.
5. Present matched, partially allocated, unmatched, duplicate, excluded and unresolved items separately. Show the rule, confidence basis, date difference and remaining signed amount on both sides. Require explicit acceptance before allocating. Never consume a source amount twice. Preserve a difference inside a tolerance as a visible residual until an authorized disposition.
6. Recheck source versions, permissions and remaining balances atomically at acceptance. Persist the allocation journal in the host with an idempotency key and decision history. Reverse a decision with a linked correction. Never erase prior evidence. If a user materializes a report in editable cells, use one validated transaction and the workbook calculation mode. Undoing a worksheet copy does not reverse an approved host decision.
7. For review, pin the workbook revision, result generation, source versions, policy version and exception list. Block a clean status for stale, failed, incomplete or unexplained results. Distinguish approved exceptions from zero differences. Enforce independent approval when selected. Reopening a period requires permission and a reason. Preserve the old approved snapshot and start a new review after a relevant change.

## Other accounting workflows

| Workflow | Needed behavior | Acceptance case |
| --- | --- | --- |
| Trial balance | Group accounts by entity, account and period. Compare opening, movements and closing figures. | Catch an offsetting pair assigned to the wrong accounts even when totals agree. |
| Receivables and payables | Separate open items, credits, disputes and partial settlements. Age at an explicit cutoff. | A payment after the cutoff cannot reduce the earlier balance. |
| Month-end roll-forward | Copy mapping and template structure. Advance named periods and keep prior evidence read-only. | Carry an unresolved item once and retain its original source identity. |
| Budget and actuals | Compare approved versions by account, project and cost center. Separate amount and percentage variance. | An empty or zero baseline has no invented percentage. |
| Consolidation | Map entity accounts and currencies. Expose unmatched intercompany pairs and proposed eliminations. | A missing counterparty stays visible and prevents a clean status. |
| Recurring schedules | Support host-supplied allocation schedules, period cutoffs and reversal references. | A rerun creates no duplicate proposal. |
| Evidence package | Include an as-of date, source totals, exceptions, decisions, visible filters and page totals. | A restricted reviewer receives authorized summaries without raw source caches. |

## Formula and file boundary

ECMA-376 Part 1, 18.3.1.40 and 18.3.1.96 define `x:f` (`CT_CellFormula`) and `x:v` (`ST_Xstring`). Keep stored results separate from verified results. Respect worksheet precision in 18.17.5.2. Test `ROUND` (18.17.7.278) and `SUMIFS` (18.17.7.308) through the server. Treat control arithmetic as an independent check. Report disagreements without changing formula semantics. A downloaded workbook cannot establish approval authority. Keep evidence and policy records in the authorized host.

## Local acceptance

- Ledger movements are +100, +60, +40 and -15. Statement movements are +100, +100 and -15. Both totals are +185. With opening 500, expect closing 685. Give the first +100 pair a unique reference. Match the second +100 with +60 and +40. Remove the references and exchange the two statement IDs. Require an ambiguity warning instead of arbitrary pairing.
- Allocate 70 of a 100 receipt. Verify 30 remains. Reject a second allocation of 31 without changing either record.
- Under a test policy that rounds halves away from zero, compare two exact decimal inputs of 0.005. Rounding each to two places gives 0.02 in total. Rounding their sum gives 0.01. Report the difference.
- Retry an accepted batch after losing its receipt. Change one source after approval. Keep the approved version and invalidate the new comparison.
- Generate 100,000 unique pairs. Change one reference. Recheck only its old and new candidate groups plus affected controls. Repeat with 100,000 equal amounts and no references. Cap work before producing a Cartesian product. Exercise cancellation, failure recovery, revoked access, save and reopen under the [server limits](../server-workbook-calculation/validation.md).

## Boundary cases

- Use the shared input cases. Set the cutoff to June 30, posting date to June 30 and value date to July 1. Include the entry under a posting-date policy and exclude it under a value-date policy. Repeat with both date systems. A June 20 due date is ten calendar days overdue on June 30.
- The 0.005 example uses decimal strings in the independent control calculation. With halves to even, each 0.005 rounds to 0.00. The combined amount rounds to 0.01. Test worksheet rounding separately. Report any difference with the method and stage.
- For a test policy with a 0.02 per-item tolerance and 0.50 total limit, retain 100 positive residuals of 0.01. Their sum of 1.00 blocks a clean result. Report signed and absolute residuals separately.
- For the equal-amount stress case, lower the candidate limit below the group size. Mark the search incomplete, leave every ambiguous record unallocated and prohibit a clean result.
