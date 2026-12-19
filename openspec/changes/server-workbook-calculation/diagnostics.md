# Follow an edit through the server

Use the [shared action records](../workbook-action-performance/diagnostics.md) and [resource profile](design.md). Instrument each boundary when it first exists. Start with synthetic jobs in the supervisor. Add the writer, calculation and adapter checks as those components land.

## Three distinct audiences

- Core shows users pending, current, stale, unavailable and failed states with a safe reason and permitted actions.
- The optional audit module explains workbook dependencies to authorized users. Its checks enforce source permissions.
- Development tools explain execution cost on synthetic inputs. They require no audit module. Keep all detailed event capture and test controls outside ordinary builds. Production supervisors retain bounded operational counters, timings, peaks and reason codes for enforcement and recovery. Do not add a remote debugging interface, expose raw traces to clients or send telemetry automatically.

## Account for each boundary

| Boundary | Record at the owner | Evidence to inspect |
| --- | --- | --- |
| Client and transport | Input, draft paint, send, encoded bytes, acknowledgement, pending marker, decoded pages, invalidations, paint and next input | Delay before sending, queue delay and time to the first correct frame stay separate |
| Supervisor | Admission decision, limiting resource, active and idle reservations, queue depth, expiry, attempt and lease changes | Rejected bodies never enter the worker. A retry consumes the same job budget |
| Worker open | Compressed and expanded bytes, parsed elements, existing cells, page faults, temporary bytes and peak memory | No formula execution on open. Distinguish cold open, warm reuse and recovery |
| Writer | Validation visits, copied rows and bytes, affected owners, journal append, duplicate receipt, history retention and acknowledgement | An identical retry adds no transaction. Result publication does not advance edit history |
| Dependency index | Changed inputs, dirty reasons, interval hits, visited edges, dirty prerequisites, skipped branches, rebuild scope and fallback reason | Distinguish necessary fan-out from scanning unrelated formulas |
| Evaluator | Calls by registered operation class, work units, lookups, scans, iterations, temporary bytes, result shape, yields and cancellation checks | Distinguish repeated computation from reuse of a proven result |
| Optional jobs | Source reads, shared computations, grouped rows, spills, partitions, scratch bytes, output ownership and subscriber counts | A personal projection cannot mutate the canonical layer. A hidden panel issues no requests |
| Publication | Eligible generation, stale or discarded pages, late results, incomplete scopes, transfer bytes and pending readers | Count attempted and accepted publications separately. Never silently replace a newer result |
| Save and recovery | Pinned layers, cache writes, serialization passes, storage reservation, checkpoint, replay, recovery latency and released bytes | Reopen the accepted revision. Check the last durable file after a failed save |

## Correlation without authority

Use a fresh trace namespace for each test run. Map actual identities to run-local ordinals inside the trusted harness. Never export tenant identifiers, grants, writer tokens, receipt keys or workbook addresses. Derive labels from a fixed catalog. Group unknown functions into one category. A trace identifier cannot authorize work or influence routing, caching, retries or deduplication.

- Record input, edit, explicit calculation request, job, attempt, result generation and delivery as separate identities. A manual request links to its accumulated invalidations. Its preceding edit can finish with the correct stale display.
- Link every accepted edit to its receipt. A retry links to the original receipt and has its own transport attempt. Link superseded jobs to their replacements. Keep CPU already spent on the old job. Coalesced work records a bounded contributor set or a proven contiguous range with a count. Do not invent exact membership for a noncontiguous set. If attribution overflows, report incomplete evidence.
- For each handoff, record queue entry and exit on the same clock, plus explicit causal links between producers. Distinguish waiting, execution, serialization, blocked delivery, cancellation and cleanup. A client measures its own input-to-frame latency. Never estimate worker CPU by subtracting client times.
- A session can end while callbacks remain. Test late delivery after close, permission revocation and writer replacement. Keep old work attached to its original owner. Reject stale publication even when two actions share an edit revision.

## Explain invalidation and memory

For each dependency or cache owner, distinguish a changed value, formula, binding, format, visibility, source version, calculation setting, volatile input, restored part, lost proof and eviction. Report precise or conservative scope. Log the reason for a whole-workbook fallback. Count visited, invalidated, evaluated, reused, blocked and unchanged outputs separately. Verify each set against an independent synthetic oracle. Counts alone can hide a wrong dependency. A warm run after an unrelated edit must preserve eligible entries, including lookup and report indexes.

For each phase, compare reserved, charged, live, high-water and released bytes. Separate parsed data, graph edges, lookups, history, layers, transport, scratch storage and the recorder. Use the external process-group peak for containment. Do not add per-phase peaks or substitute sampled heap values. Track worker CPU, discarded CPU, supervisor cost, queue delay and the time to serve an unrelated small edit. Count pinned objects by owner and release reason. Verify retention across two pinned generations and 100 close cycles.

Use a proposed maximum of 4,096 event records or 1 MiB per instrumented process, whichever comes first. Charge buffers, links, encoding and scratch space within existing limits. Cap outbound diagnostic pages at 64 KiB. Use aggregate counters for high-cardinality work. Reserve enough space for an incomplete marker and a dropped-event count. Never allocate a record for each cell or edge. Keep enforcement counters independent from diagnostic sampling. A blocked recorder must never delay cancellation, receipt durability or reclaiming a worker.

The supervisor records the last confirmed phase and attempt independently. After abrupt loss, retain observed peaks, limit signals and cleanup counters. Mark absent worker data unavailable. Only attribute a hard memory failure to a confirmed limit event. A lost process alone proves no cause. A fault test may pass on external evidence of containment while its interrupted trace remains incomplete.

## Local cases and expected diagnoses

1. **Manual quantity.** Use the [two-line calculation](../workbook-pro-modules/acceptance.md). Warm the graph once. Edit B2. Expect one durable edit, zero immediate formula evaluations and a stale display. Explicit calculation evaluates D2 and D4 once each. D3 stays proven. Expect no graph rebuild and one accepted result generation. The fixture verifies 41 locally. The report exports only its outcome code. Verify that save does not alter edit history.
2. **Duplicate reader.** Attach a second consumer to a confirmed result. Count two requests and no second evaluation. Inject a duplicate evaluation. The report must identify both callers, the shared input and the first excess build.
3. **Overlapping edits.** Hold an old result before delivery. Commit a new input, calculate, then release the old page. Count one rejected obsolete delivery and zero stale paints. Count work for the obsolete request. Repeat with a selection move alone. It must not cancel a valid calculation.
4. **Queue and recovery.** Run the [burst and process-loss cases](validation.md). Reconcile accepted revisions, deduplicated receipts, retained invalidations, attempts and final visible results. Inject a full queue, expired request, worker loss, failed save and slow reader separately. Attribute each delay to its first blocked boundary. Prove a second workbook can still accept an edit.
5. **Recorder failure.** Exhaust the recorder, stop its reader and remove one handoff in separate runs. The diagnostic check reports incomplete evidence. Confirm unchanged workbook results and normal watchdog behavior. Put distinct synthetic secrets in inputs, malformed requests and error paths. Require zero disclosure across all outputs.
