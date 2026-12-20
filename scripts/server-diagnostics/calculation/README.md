# Calculation trace

Test-side diagnostics for server task 8.3: dirty reasons, reuse, graph visits, formula work, and rejected or discarded results. See `openspec/changes/server-workbook-calculation/diagnostics.md`, cases 1 and 2, and the work check `quantity.manual`. No package imports this folder.

## Records

A trace (`createCalculationTrace`) keeps fixed codes, run-local ordinals, and bounded counts. It never keeps an address, a sheet name, a formula, a value, a result generation key, a digest, or a writer token. The bounds are 4,096 records or 1 MiB, with one record slot and the loss marker reserved. A page is 64 KiB or less. A full trace drops a record and counts it. A malformed record is refused and counted. In both cases the evidence is incomplete.

| Kind | Writer | Codes | Counts |
| --- | --- | --- | --- |
| `receipt` | host, harness | `accepted`, `duplicate`, `refused` | none |
| `graph` | harness | `cold`, `patch`, `rebuild` | `visits`, `formulas`, `references`, `retired` |
| `invalidate` | harness | dirty reasons (`DIRTY_REASONS`) | `dirty`, `invalidated` |
| `request` | host, harness | `explicit`, `reader`, `viewport`, `retry` | `invalidations` |
| `join` | host, harness | `proven-result`, `pending-run` | none |
| `prepared` | harness | run kinds of the calculation reply | the twelve reply counts |
| `reply`, `reply-failure` | decoded reply | run kinds, or failure codes | the twelve reply counts, or none |
| `publish` | host, harness | `accepted`, `rejected-stale`, `rejected-lease`, `discarded`, `cancelled` | `results` |
| `read` | host, harness | `proven`, `stale`, `pending`, `unavailable` | `results` |

## Observed and prepared counts

- **Observed**: `prepared` holds the counts that a trusted harness reads inside the worker from the prepared candidate (`observeCandidate`) before its commit.
- **Prepared on the wire**: `trace.reply(bytes, { request, causes })` decodes a calculation reply with `decodeCalculationReply`, and records the counts that the worker sent. Give the sequence number of the `prepared` record as the cause. Then the check compares the two sources (`reply-mismatch`).
- **Published or discarded**: give `publish` the reply or prepared record as its cause. The work of a run that is not accepted counts as discarded work.

## Use in a worker study

1. Create one trace for each instrumented process. Give it the supervisor clock if records need times.
2. For each accepted edit, record a `receipt` at the edit revision with the action of the edit.
3. For each explicit or reader request, record a `request` with its causes: the invalidations, or the accepted `publish` that it reads.
4. For each calculation reply, call `trace.reply`. For each end of a run, record a `publish`.
5. Collect with `collectTrace`. Then run `checkCalculation` and `compareQuantities(summarizeTrace(records, from), QUANTITY_MANUAL)`.

`runManualCase` runs the manual quantity case in process, as a control. Its faults are `duplicate-reader`, `repeat-unchanged`, and `edit-twice`. It returns private observations for an oracle in the test. These observations never enter the trace.

## Identity and handoffs

Use the writer generation, writer token, revision and result sequence together to identify a publication. The trace maps that tuple to a local number. It omits the private fields from the report. A repeated read of one publication uses the same number.

Link a graph patch to its accepted receipt and an invalidation to its graph. Link a calculation request to the invalidations and the preparation to the request. Link the reply to its preparation and the publication to the reply. A reader links its request and join to the same publication. A proven read names that request and join, or its own publication.

Collect from record zero. An earlier acknowledgement leaves a gap. The check rejects missing handoffs even when the work counts still match.

## Limits

- The in-process adapter does not observe cycles. `participants` is 0.
- A dirty reason comes from the boundary that knows the change. The trace checks only its code.
- The excess-evaluation rule compares a revision with its accepted result. A run that evaluates again after a loss of proof at that revision needs an `invalidate` record with a nonzero `invalidated` count first.
- The control has no worker process and no transport. Times and memory are outside its scope.
