# Implementation order

Read the [implementation guide](execution.md) before starting. Use the first available row in order. Each row lists the exact IDs in its change's `tasks.md`. Finish them from left to right. Every named prerequisite must pass. A dash means no prerequisite. The separate `feedback` condition requires recorded hands-on acceptance. The last column names a check for the row. Each task also needs its own evidence. Use the [work checks](work-checks.md) with the first implementation, including new consumers of an existing operation.

## Establish safety and the first connected calculation

| Step | Change | Tasks | Requires | Exit check |
| --- | --- | --- | --- | --- |
| scope | workbook-pro-modules | 3.1 | - | Every feature group has an owner |
| baseline | workbook-action-performance | 1.1 | scope | Record current work and missing counters without changing behavior |
| evidence | workbook-pro-modules | 3.2 | baseline | Identify fixtures, expected outcomes and checks for the first two cases |
| probes | workbook-action-performance | 5.1 1.2 5.2 | evidence | Verify attribution, bounded recording, cache accounting and intentional failures |
| counters | workbook-action-performance | 1.3 5.3 5.4 1.4 4.1 | probes | Pin current work and compare exercised routes and callers before optimization |
| response | workbook-action-performance | 5.5 5.7 | counters | Check the first correct frame, next input, delayed work and recording overhead |
| files | workbook-everyday-editing | 1.1 1.2 | counters | Reopen intact copies and recover from failed saves |
| tables-read | workbook-table-editing | 1.1 1.2 4.4 | counters | Verify saved tables and separate evidence rows |
| chart-read | workbook-diagrams | 1.2 1.3 1.4 | counters | Preserve opaque drawings and block unsafe movement |
| report-read | workbook-pivot-tables | 1.2 1.3 1.4 | counters | Preview stored report output without a refresh |
| package | server-workbook-calculation | 1.1 1.2 | counters | Verify package scope, a single peer core and browser exclusion |
| worker | server-workbook-calculation | 1.2a 1.3 8.1 1.4 | package | Contain worker failures and restore capacity under hard limits |
| syntax | workbook-formulas | 1.1 1.2 2.1 2.2 | package | Parse bounded inputs and reject malformed syntax |
| values | workbook-formulas | 3.1 3.2 3.3 4.1 4.2 | syntax | Verify sparse reads, coercion, names and limits |
| engine | workbook-formulas | 5.1 5.2 6.1 6.2 6.3 6.4 6.5 | values | Check the first set, cycles and work counters with small trusted inputs |
| bench | workbook-formulas | 7.1 | engine worker | Measure the formula caps with verified CPU and memory isolation |
| grants | workbook-host-integration | 1.1 | counters | Bind authority, scope, revocation and expiry before accepting edits |
| writer | server-workbook-calculation | 2.1 2.2 2.3 2.4 2.5 8.2 | bench files grants | Verify receipts, history, save-copy flags and recovery |
| graph | server-workbook-calculation | 3.1 3.2 3.3 3.4 | writer | Edit dependencies without reusing an unproven cache |
| quantity | server-workbook-calculation | 3.7 8.3 | graph | Manual calculation changes 31 to 41 with two dependent evaluations |
| session | server-workbook-calculation | 5.1 5.6 5.5 8.4 | quantity grants response | Verify manual feedback, retry, delayed results and reconnect in both adapters |

## Keep everyday operations local and bound server work

| Step | Change | Tasks | Requires | Exit check |
| --- | --- | --- | --- | --- |
| indexes | workbook-action-performance | 2.1 2.2 2.3 2.4 | response | Remove full index and height work on eligible edits |
| retention | workbook-action-performance | 4.2 4.3 4.4 | indexes | Compare clean reads and bound history bytes |
| preview | workbook-diagrams | 2.1 2.2 2.3 | chart-read | Check each drawing family without licensed imports |
| display | workbook-everyday-editing | 3.1 3.2 3.3 | files preview report-read | Match styles, print geometry, placeholders and notes |
| metadata | workbook-table-editing | 4.1 | tables-read chart-read report-read | Verify every supported movement and its refusal cases |
| validation-stop | workbook-table-editing | 2.5 2.6 | metadata | Check stop alerts before applying a typed value or a paste |
| records | workbook-table-editing | 2.1 2.2 2.3 2.4 | metadata | Keep records, validation, formulas and filters together |
| table-tests | workbook-table-editing | 4.2 4.3 3.1 3.2 | records indexes | Preserve uncertain hiding and reject stale keys |
| navigation | workbook-everyday-editing | 1.3 1.4 | files metadata | Keep focus, pane geometry and safe reference movement |
| entry | workbook-everyday-editing | 2.1 2.2 2.3 2.4 2.5 | navigation records grants | Change twelve visible records and undo once |
| navigation-work | workbook-action-performance | 5.6 | entry response | Verify ordered matches, bounded traversal and inactive panes |
| standalone | workbook-everyday-editing | 3.4 | entry display table-tests retention navigation-work | Pass standalone acceptance in both adapters |
| contract | workbook-pro-modules | 1.1 1.2 1.3 1.4 | counters | Verify licensing, independent imports and one peer core with a test module |
| snapshots | workbook-host-integration | 1.2 | grants writer | Replace authorized input versions atomically |
| api-map | workbook-host-integration | 2.1 | counters | Map existing members, batch order, modes and typed refusals |
| registry | server-workbook-calculation | 4.1 4.8 | quantity | Link verified syntax to evidence and keep unverified calls unavailable |
| manual-api | server-workbook-calculation | 5.2 | session api-map registry | Verify the manual calculation subset before updating the manifest |
| jobs | server-workbook-calculation | 7.0 | session grants | Reject unregistered jobs and unowned writes |
| automation | workbook-host-integration | 2.3 | manual-api grants jobs | Order a batch and retry a mixed bulk job |
| formula-entry | server-workbook-calculation | 4.9 | entry automation | Verify filled and automated syntax against the same registry as direct input |
| modes | server-workbook-calculation | 3.5 | quantity | Verify iteration, precision and bounded input trials |
| reductions | server-workbook-calculation | 4.2 | registry records | Check ranks, criteria, lookups, references and aggregates |
| numbers | server-workbook-calculation | 4.3 | registry modes | Check dates, conversion, precision and bounded text |
| numerical | server-workbook-calculation | 4.4 | numbers | Verify matrix answers, root residuals and convergence limits |
| arrays | server-workbook-calculation | 4.5 | registry jobs records | Check bounded spills, table and filter index updates, bindings and structured references |
| comparison | server-workbook-calculation | 3.6 | arrays modes reductions numerical | Compare full and incremental results with independent cases |
| connected | workbook-everyday-editing | 4.1 4.2 | session standalone jobs grants | Check stale plans, cancellation and equivalent saves |
| action-tests | workbook-action-performance | 3.1 3.2 3.4 | session retention response | Attribute work through cancellation and reconnect |
| scale | server-workbook-calculation | 6.1 6.2 6.3 | action-tests comparison | Run sparse, numerical, burst and paged workloads |
| limits | server-workbook-calculation | 8.5 6.4 | scale | Prove containment, recovery and soak results before automatic use |

## Connect optional tools

| Step | Change | Tasks | Requires | Exit check |
| --- | --- | --- | --- | --- |
| chart-model | workbook-diagrams | 1.1 1.5 | contract chart-read | Load full chart models only on request |
| report-model | workbook-pivot-tables | 1.1 | contract report-read | Load the report editor on its own |
| chart-edit | workbook-diagrams | 3.1 3.2 3.3 3.4 3.5 3.6 | chart-model preview metadata | Edit series, diagrams and bindings without breaking shared parts |
| report-edit | workbook-pivot-tables | 2.1 2.2 2.3 2.4 | report-model metadata jobs | Preserve field identity, filters and drill permissions |
| chart-handler | server-workbook-calculation | 7.1 | jobs chart-edit | Verify drawing commands with the report handler absent |
| report-handler | server-workbook-calculation | 7.2 | jobs report-edit arrays | Check output ownership with the drawing handler absent |
| refresh | workbook-pivot-tables | 3.1 3.2 3.3 3.4 | report-handler reductions grants | Refresh shared sources and block stale readers |
| data-model | workbook-host-integration | 1.3 | snapshots | Verify hierarchies, relationships, measures and time rules |
| report-sources | workbook-pivot-tables | 3.5 | data-model refresh | Check authorized external and multidimensional sources |
| fit | server-workbook-calculation | 7.3 | chart-handler numerical | Check fitted data and source access |
| charts | workbook-diagrams | 4.1 4.2 4.3 | fit | Save verified caches and test missing handlers |
| reports | workbook-pivot-tables | 4.1 4.2 4.3 | refresh | Verify shared report results, scale and recovery |
| coverage | server-workbook-calculation | 4.6 4.7 | reductions numerical arrays refresh snapshots formula-entry | Reconcile signatures, context, unavailable inputs and inert calls |
| data-input | workbook-data-preparation | 1.0 1.1 1.2 2.1 2.2 2.3 3.1 | jobs contract entry snapshots | Prepare and apply one approved import without report authoring |
| data | workbook-data-preparation | 3.2 3.3 | data-input refresh | Reimport with differences, consent and one undo |
| analysis | workbook-analysis | 1.0 1.1 1.2 1.3 1.4 | contract jobs modes numerical | Verify isolated scenarios and constrained results |
| audit | workbook-analysis | 2.0 2.1 2.2 | contract jobs graph | Page authorized traces and explain uncertain results |
| trials | workbook-analysis | 3.1 3.2 | analysis audit | Reject stale trials and commit verified input once |
| views | workbook-dashboards | 1.0 1.1 1.2 2.1 2.2 3.1 3.2 | contract charts reports jobs | Keep personal filtering outside shared results |
| integration | server-workbook-calculation | 5.3 5.4 7.4 7.5 | connected views data trials | Reject late updates across cells, reports, drawings and views |
| module-limits | server-workbook-calculation | 8.6 7.6 7.7 | limits coverage integration manual-api | Repeat load, failure and recovery tests for each handler |

## Verify professional workflows and the separate collaboration checkpoint

| Step | Change | Tasks | Requires | Exit check |
| --- | --- | --- | --- | --- |
| decisions | workbook-review | 1.0 1.1 1.2 2.1 2.2 2.3 2.4 | contract metadata grants | Distinguish a decision from workbook delivery |
| review | workbook-review | 3.1 3.2 | decisions | Check interrupted delivery, retry, restrictions and comparisons |
| output | workbook-host-integration | 3.1 3.2 3.3 | display grants charts reports | Verify pagination and restricted summaries |
| shared | workbook-pro-modules | 4.1 | standalone output | Repeat bulk edit, template and disclosure checks |
| accounting | workbook-reconciliation | 1.1 1.2 1.3 2.1 2.2 2.3 3.1 3.2 3.3 | shared review data trials views coverage | Reconcile a period and retain ambiguous items |
| construction | workbook-construction-costs | 1.1 1.2 1.3 2.1 2.2 2.3 2.4 3.1 3.2 3.3 | shared review data trials views coverage | Revise a budget without counting a commitment twice |
| professional | workbook-pro-modules | 4.2 4.3 | accounting construction automation | Recheck approvals, retries and denied evidence |
| workloads | workbook-action-performance | 3.3 5.8 | charts reports trials review professional integration | Verify all single-user cases, retained work and disposal |
| host-checks | workbook-host-integration | 2.2 3.4 | formula-entry output professional integration | Verify conformance, delivery and cleanup |
| server-checks | server-workbook-calculation | 6.5 6.6 | module-limits workloads host-checks report-sources | Verify package, file, browser and evidence checks |
| single-user | workbook-pro-modules | 2.1 2.2 2.3 2.4 | professional server-checks | Test all single-user combinations with and without a server |
| readiness | workbook-pro-modules | 3.3 | feedback | Confirm hands-on acceptance and resolution of blockers |
| collaboration | workbook-collaboration | 1.1 1.1a 1.2 2.1 2.2 2.3 3.1 3.2 | readiness session contract standalone | Check convergence, history and recovery in two real sessions |
| combined | workbook-pro-modules | 3.4 | collaboration single-user | Repeat supported combinations with concurrent sessions |

This order coordinates implementation. It does not change archive order or authorize publication. For a blocked row, keep its checkboxes open. Continue with the next independent ready row.
