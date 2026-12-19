## Estimate from a quantity schedule

1. Import an authorized bill of quantities. Keep project, phase, trade, location, cost code and stable line identity. Record the source document, revision, page, measured item, unit, quantity, exclusions and reviewer. Support one item measured across several locations. Retain the source of each contribution. Link to permitted evidence on request. Do not execute embedded content or retrieve remote drawings automatically.
2. Keep length, area, volume, mass, count, time and currency distinct. Support decimal and fractional entry, compound measurements, explicit conversions, waste factors and purchase pack rounding. Store the original measurement and conversion rule. Never convert area to volume without an explicit dimension. Reject ambiguous units and incompatible rate denominators. Distinguish purchased quantity from installed quantity.
3. Build versioned rate libraries for labor, materials, equipment and subcontract work. Include currency, effective dates, supplier, project overrides, provenance and approval state. Decompose assemblies into components. Detect recursive assemblies and duplicate cost inclusion. Separate hours per unit from units per hour. Reject missing or zero divisors.
4. Calculate direct costs and show allowances, waste, freight, overhead, contingency, tax and markup separately. Define the base, sequence and rounding stage for each approved rule. Distinguish margin from markup. Require explicit assumptions. Do not silently use zero for a missing quote or rate.
5. Compare quotes against the same scope, quantities and units. Identify exclusions, substitutions, alternates, minimum orders, delivery terms, lead times and expired quotes. Keep original quotes and normalization adjustments visible. Do not rank incomplete scopes as equivalent bids. Snapshot the selected rate version before approval.

## Revision and project controls

- Compare successive schedules by verified line identity. Distinguish additions, removals, splits, merges, unit changes and rate changes. A moved row is not a new order. Ask for review when a line cannot be mapped confidently.
- Preserve the original baseline. Keep proposed, accepted, rejected and superseded changes separate. Store effective date, approval identity, reason, source revision, breakdown and any schedule impact. Apply each approved change once. Reverse it with a linked amendment.
- Track original budget, approved changes, current budget, commitments, received work, posted costs and open obligations independently. Link purchase lines, deliveries and invoices by stable IDs and partial allocations. Show committed amounts already included in posted costs. Never add those amounts twice.
- Forecast final cost from actuals, remaining commitments and remaining uncommitted work under a named policy. Keep proposed changes as a separate exposure. Explain variance by quantity, rate, scope and timing.
- Record installed quantities, inspection status, previous claims, current claims, approved work, stored materials and retained amounts separately. Require a project-specific rule for payment calculations. Keep disputed work outside approved totals. Compare cumulative claims with prior certificates and flag duplicate, negative or excessive quantities for review.
- Use project calendars, nonworking days, milestones, task dependencies, lead times and resource availability for planning. Check dependency cycles. Show baseline and forecast dates, schedule variance, resource peaks and time-phased cash flow. Keep calculated dates and approved commitments separate. A cost edit must not silently alter contracted dates.
- Publish cost-code drill-downs, committed-versus-actual views, quantity histories, progress curves and milestone charts. Respect permissions on rates, labor detail, supplier quotes, documents and exports. Generate a client-facing summary from authorized fields only. Hiding a worksheet cannot protect confidential rates.

## Execution and file boundary

Core owns table editing, filtering, sorting, frozen headings and visible previews. Use [data preparation](../workbook-data-preparation/design.md) for imports and approved replacements. Use [analysis](../workbook-analysis/design.md) for trial rates, sensitivity and scenario comparison. Use server calculation for affected assemblies, summaries, calendars and report dependencies. Use [review](../workbook-review/design.md) for comparisons and decisions. Keep approvals outside workbook history. Personal dashboard filters cannot change a shared forecast. Export only a pinned, authorized version. Keep the source document link distinct from an editable worksheet chart.

For worksheet formulas use ECMA-376 Part 1, 18.3.1.40, `x:f` (`CT_CellFormula`). Verify `CONVERT` (18.17.7.48), `SUMPRODUCT` (18.17.7.309), `NETWORKDAYS.INTL` (18.17.7.227) and `WORKDAY.INTL` (18.17.7.348) within their tested signatures. Apply domain validation separately. A nonnumeric rate must not disappear into an aggregate as a zero cost. Never infer engineering suitability from unit compatibility or numerical convergence.

## Local acceptance

All amounts and factors below are synthetic test inputs.

- Begin with 100 square units at 20 per unit. Approve a baseline of 2,000. A revised quantity of 110 at a proposed rate of 22 gives a forecast of 2,420. Attribute 200 to quantity at the old rate and 220 to price on the revised quantity. Approve the quantity change only. Expect a current budget of 2,200 and exposure of 220. Replay the approval and confirm that the budget stays at 2,200.
- For a separate purchase case use 103 installed units, 5% waste and packs of 10. Expect 108.15 before pack rounding, 11 packs and 110 purchased units. Keep the installed quantity at 103.
- Start a separate case with a commitment of 1,000. Post 400 against that commitment and add 250 of uncommitted remaining work. Expect 600 still committed and a forecast of 1,250. Reject duplicate import of the 400 invoice.
- For one work item use 60 cumulative approved units and 45 previously certified units. Expect 15 new units. Flag a repeat claim without adding another 15.
- Use a Monday to Friday calendar with the next Monday excluded. One workday after Friday must land on Tuesday. Change a holiday and verify only dependent dates and views change.
- Generate 100,000 estimate lines across 1,000 cost codes. Change a rate used by 100 lines in one code. Verify 100 line updates and only dependent summaries. Check the same results after a full rebuild. Test a cyclic assembly, missing rate, mismatched unit, protected destination, stale approval, cancelled import and denied export. Check undo, recovery, save, reopen, visual evidence and [resource limits](../server-workbook-calculation/validation.md).

## Boundary cases

- Use the shared input cases. Repeat the holiday case with both workbook date systems. Set the variance convention explicitly. Quantity first assigns 200 to quantity and 220 to price. Price first assigns 200 to price and 220 to quantity. Both explain 420.
- For two test lines of 0.05, apply a 10% surcharge with two-place rounding and halves away from zero. Rounding each surcharge gives 0.02 combined. Rounding the aggregate surcharge gives 0.01. Show the selected stage.
- Against a commitment of 1,000, accept 400 and then receive a request for 700. Preserve the 700 request, show the 100 overrun and leave 600 open pending a separate decision.
- For a synthetic gross claim of 1,000, hold 5% under the supplied test rule. Expect 950 payable and 50 held. Approve release of 20. Expect 970 cumulatively payable and 30 still held. Retrying the release changes neither.
- Use only existing source lines in the 100,000-line case. Bound scans by actual inputs and affected dependencies. A whole-column reference never authorizes grid expansion.
