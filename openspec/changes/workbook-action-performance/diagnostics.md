# Explain the work behind one action

For each action, identify who asked for data, who did the work and why it ran. Check the first correct visible response, the next input and any later background work separately. Use this contract from the first implementation of a route, read, cache or job. The [server contract](../server-workbook-calculation/diagnostics.md) extends the same measurements across processes.

## Investigate a change

Today, start with the [existing work checks](design.md) and this small generated workload.

```sh
bun run bench:edit -- --rows 500 --workbooks grid --runs 3 --warmup 1 --json
```

Find `commit` and `commit-text` by `results[].name`. Read each row's `perOperation` object. Compare `rowsMeasured`, `rowsCached`, `sheetIndexes` and `cellsIndexed`. Repeat with 2,000 rows and the same edit. Change only the row count. Compare the work with the [existing assertions](../../../scripts/bench/edit-bench-gates.test.ts). Remove `cellsIndexed` from a copy of one result. Require a missing-counter finding even when other counts match. The four existing counters cannot identify callers, deferred work or paint. Treat those fields as unavailable.

### Initial work inventory

Use the [short runs](design.md#first-investigation) before changing an index or a row height. The [edit benchmark](../../../scripts/bench/edit-bench.ts) uses a 1,400 by 800 viewport. Its row recorder counts measurements and cached visits. Its index recorder counts builds and indexed cells. The counts below describe the initial implementation. Keep the [active limits](../../../scripts/bench/edit-bench-gates.test.ts) separate.

| Caller and input | Owner and checked result | Initial work | Missing evidence |
| --- | --- | --- | --- |
| `load` on 500 or 2,000 rows | Store and layout open the grid and flush the first sheet | 500 or 2,000 measurements, one index of 10,000 or 40,000 cells | Package read, validation, sorting, copies, first correct pixels and retained bytes |
| `load` on ten worksheets | Store indexes all sheets, layout measures the active sheet | Ten indexes, 10,000 cells and 100 row measurements | Per-sheet attribution, blocked cells and other worksheet facts |
| Input and Enter in column D or E | Editor and store commit 7123 or new text. Reselect the cell to verify its content. | Both commits measure one row, visit 499 or 1,999 cached heights and reindex all 10,000 or 40,000 cells | Row copies, formula and protection scans, touched parts, shared strings, history, snapshots and deferred work |
| Scroll inside the grid | Layout and paint advance the first visible row without moving back | All four counters stay zero | Visible cell visits, clipping, drawing commands, frame delivery and input queue |
| `setActiveSheet` between two visited neighbors | Editor restores the matching grid label | All four counters stay zero | Sheet state reads, subscriptions, cache ownership, visible content and disposal |

With ten worksheets, a scalar commit visits 99 cached heights and rebuilds one index of 1,000 cells. Removing only `perOperation.cellsIndexed` from the numerical commit makes `--compare` reject the input report. The original error identifies an invalid report. Inspect the missing field separately. Three timed runs measure work counts only. Unmeasured phases remain unknown.

### Trace a single edit before index reuse

Run each command with `grid.500` and `grid.2000`. These generated sheets have three cells per row. The wider edit benchmark above has twenty.

```sh
bun run bench:actions --trace --case grid.commit --fixture grid.500 --seed 7 --json
bun run bench:actions --trace --case grid.commit-text --fixture grid.500 --seed 7 --json
```

The input handler commits `7123` in column B or `new text` in column E. The harness selects the edited cell again. It checks the active cell in the snapshot. Reject a trace with a different result, lost events or outstanding work.

Before index reuse, both traces reach `keyboard.enter.total`. The table shows the initial work per edit.

| Owner and work | 500 rows | 2,000 rows |
| --- | --: | --: |
| Store copies three child lists, in child nodes | 509 | 2,009 |
| Store checks one touched worksheet and one changed row, in cell visits | 1,500 | 6,000 |
| Store builds one worksheet index, in cells | 1,500 | 6,000 |
| Store checks blocked cells, shared masters and array ranges, in visits per check | 1,500 | 6,000 |
| Store scans for formulas, in elements | 3,508 | 14,008 |
| Store copies shared string items on the text edit only | 102 | 102 |
| Editor checks sheet facts, in cell visits | 1,500 | 6,000 |
| Layout sorts cell keys, in entries | 1,500 | 6,000 |
| Layout reads hidden lines, in rows | 500 | 2,000 |
| Layout measures one row and visits cached heights, in cached rows | 499 | 1,999 |

The changed worksheet has a new part identity. The old indexes use that identity and rebuild for the new part. The first child list copy also includes the unchanged rows. The text edit reuses the shared string lookup but copies the item list. Neither trace measures browser frame delivery. Use the controlled browser check for that result.

### Compare the same edits after index reuse

Both edits now visit zero unchanged cells for row checks, worksheet indexes and sheet facts at both sizes. Each formula scan visits 14 elements. A text edit still copies 102 shared string items in these cases. The edits still visit 499 or 1,999 cached heights and copy 509 or 2,009 child nodes. Keep those costs separate when checking later work on row heights and child lists.

### Diagnostic commands

Run the [action checks](../../../scripts/bench/README.md#action-checks) on generated inputs. Keep one case registry, recorder contract and reporting path for local runs, change review and CI. The connected case `quantity.manual` remains planned. Use `grid.commit` for a local trace.

| Invocation | Question it answers |
| --- | --- |
| `bun run check:reads --watch` | Which repeated builds, list visits or new scans did this edit introduce? |
| `bun run bench:actions --coverage --browser --list` | Which input routes lack a verified outcome in either adapter? |
| `bun run bench:actions --consumers --list` | Which readers, subscriptions and handlers have no measured caller? |
| `bun run bench:actions --work --case grid.commit --json` | Which owner did the most work, in what units and for which callers? |
| `bun run bench:actions --trace --case grid.commit --seed 7 --json` | Which calls produced the local edit? |
| `bun run bench:actions --profile --controlled --self-test` | Did both inputs display correctly and did the probes detect injected faults? |
| `bun run bench:actions --work --compare base.json --json` | Which comparable costs increased, disappeared or became unmeasurable? |

Use fixed case IDs and bounded numeric seeds. Print diagnostics to stderr and one versioned report to stdout in JSON mode. Never interpret input files, case IDs, revision names or report fields as commands. Reject an unknown filter, an empty selection or an unsupported flag combination. Run every requested check. Return a failing exit status for a required gap, incorrect answer, breached limit or invalid report. Keep advisory warnings visible. A comparison can be unavailable while independent absolute checks still run.

## Local feedback during implementation

Keep the common edit loop small. In watch mode, run a fixed set of small generated cases and checks for changed callers. Include selection, command state, a stable edit, undo, a warm lookup and an inactive reader. Report which checks ran, which were omitted and which source revision they tested. Coalesce file changes during a run. Discard stale verdicts when files change again. An idle watcher must do no workbook work. Provide the responsible file and symbol, expected and actual work, first excess caller and one command to reproduce it. A changed shared helper or an unresolved dynamic caller expands the affected cases. Never assume an empty impact set. Keep exhaustive route discovery, controlled profiles, memory calibration and large isolated workloads separate from this loop.

## Discover actions and callers separately

1. Inventory registered commands, slots, menus, shortcuts, gestures, editor entry points and supported automation members. Enumerate job kinds, transport operations, subscriptions and close paths from their owning registries. Dispatch generated inputs through the real routes. Compare editable, read-only, protected, disconnected and missing-module cases.
2. Independently inventory call sites in core, each adapter, optional modules and server handlers. Include selectors, aliases, bracket access, local helpers, stored callbacks, event bindings and registrations through wrappers. Review changed and new source files, including untracked work locally. Check staged content in the commit hook. Flag unresolved dynamic sites for explicit runtime probes. A clean static check cannot establish a work count.
3. Link a site to a stable caller ID, a route, a fixture variant and an executed assertion. Check the source symbol, binding, relevant helper body and test inputs against the base. A test exercising the same command through another route cannot cover a changed consumer. A renamed test or a recorded invocation alone cannot prove its result.
4. List missing, changed, excluded, obsolete and verified cases. Keep known gaps visible. Reject new gaps, lost checks, stale exemptions and changed inputs without reviewed evidence. Require a reason, owner, scope and review condition for every exception. Never update expectations from the observed result automatically.

## Evidence a developer or agent can read

Keep the following versioned records. Code locations use repository-relative paths and symbols from a trusted source map. Use a compact summary by default. Allow bounded event detail only for generated cases in an explicit diagnostic build.

| Record | Required data |
| --- | --- |
| Run | Schema version, source revision, runtime profile, instrumentation mode, enabled capabilities, fixture ID and digest, seed, viewport, warmup and sample counts |
| Case | Stable route, caller and check IDs, adapter, state, input variant, expected and actual outcome codes, sample completeness |
| Action | Run-local action ID, parent or contributing IDs, action kind, start, first correct response, next input, final state and outstanding work |
| Work | Producer, local sequence, action and span IDs, causal links, owner, caller, phase, read ID, mode, input generation, units, count and local duration |
| Cache | Owner, ephemeral input identity, dependency generation, reason, outcome, visits, charge method and version, charged and released bytes, age and limit |
| Memory | Profile, phase, sample point, estimated charges, observed heap and buffer changes, peak process memory, uncertainty and calibration status |
| Decision | Counter and unit, measured value, advisory target, hard limit, baseline status, delta when valid, peak callers and reproduction arguments |

Use monotonic times within each producer. Connect processes by send, receive and cause IDs. Never subtract timestamps from different clocks. Report elapsed time and exclusive CPU separately. Do not sum overlapping child durations. Link shared work to all contributing actions and count physical work once. Record cause and completion for scheduled, started, resumed, cancelled, superseded, refused, failed and published work. Distinguish callbacks that never started from work abandoned after it started. Close the action only when each expected owner finishes, transfers responsibility explicitly or reports a terminal failure. A missing phase, unpaired event, unexplained sequence gap, duplicate span or dropped record invalidates the affected measurement.

Check the arithmetic of each completed report before comparing costs. For a cacheable read, count each request once as a hit, join, admitted miss, bypass or refusal. Record the miss reason separately. Track build attempts and outcomes independently, including retries and abandoned builds. Require visits to equal distinct visits plus repeat visits when the reader counts both. Reconcile issued jobs with terminal states and outstanding work. Reconcile retained charges with admissions and releases. Check the recorded units, monotonic totals, finite nonnegative counts, unique identities and counter overflow. Reject impossible totals even when each individual count stays below its limit. Prove a measured zero with an exercised observation point and an independent fault test.

For a regression, show the first divergent phase, its contributing callers, a reproducible case and an exact invariant. For example, the following synthetic decision describes an intentionally injected failure. It is a fragment of a planned report, with no measured baseline.

```json
{
  "case": "quantity.manual",
  "seed": 7,
  "phase": "evaluate",
  "owner": "formula-graph",
  "callers": ["calculate.manual", "viewport.read"],
  "counter": "evaluations",
  "unit": "formula",
  "actual": 3,
  "limit": 2,
  "baseline": "unavailable",
  "outcome": "fail",
  "reason": "duplicate-build"
}
```

Investigate the unexpected viewport request before changing any cache. Compare the output against a clean calculation. Repeat with the second consumer removed. Keep the extra read as a failing control in the probe tests.

## Decide whether a cache helps

Keep each cache with its owner. Centralize measurement and the vocabulary for invalidation reasons. For every cache, document the key, modes, dependency versions, access scope, invalidation triggers and byte and entry limits. Specify the fallback and who releases values on close. Include indexes, memoized selectors, retained pages and subscriptions.

- Count caller requests before conversion, enumeration or copying. Count builds inside the owner. Separate a cold miss, changed input, missing proof, capacity eviction, bypass, hit and in-flight join. Attribute invalidation to the action that changed the dependency. Charge rebuilding to the requesting action.
- Group equivalent keys by owner, input identity, version and mode within the same authorization scope. Two simultaneous requests can produce one build and one join. Two complete walks of a cached list still count as two walks. Count distinct and repeated visits. Report items scanned, returned, copied and discarded. Report calibrated charges, observed growth and allocation peaks alongside saved work.
- Check cold, warm, unrelated edit, relevant edit, undo, redo, permission change, forced eviction and close. Compare against an independent uncached result in both request orders. Check ordering, identity, errors and refusal reasons. A valid hit must not hide an expensive caller. A miss cannot change the answer.
- For ordered search or navigation, stop when the answer is proven. Resume from a bounded cursor only with valid dependencies. Test point then enumeration, enumeration then point, direction reversal and an edit before the cursor. An evicted cursor starts an exact bounded read. Share temporary traversal within one export when safe. Never relax authorization, validation or completeness to reduce visits.

## Calibrate browser memory

A cache charge estimates the cost of retaining an entry. It cannot measure the exact live size of an object. Version the method with the profile. Include keys, payloads, containers, indexes, listeners and pinned inputs. Count shared storage once. Track each reference and release the charge only after the last owner releases it. Enforce finite entry and byte limits before admission. Keep history limits separate from cache eviction.

1. Reuse the [browser memory checks](../../../scripts/bench/browser-bench.ts) on generated inputs. Compare the same action with one cache enabled and bypassed. Alternate order in isolated, equally warmed sessions. Fix the history, viewport, fixture, live results, instrumentation and number of edits.
2. Collect garbage before each retained sample. Record used heap, separate backing storage, nodes, listeners and document counts. Never add overlapping byte sources. Record process peaks separately from retained growth. Use [heap summaries](../../../scripts/bench/heap-summary.ts) to locate growth by constructor in a separate diagnostic run. Constructor totals cannot establish ownership or full retained size. Never export snapshots or unapproved labels.
3. Establish a finite noise allowance from repeated runs with the same cache setting. Freeze it before testing a change. Compare paired growth above the warmed starting point with the change in unique cache charges. Fail on growth above the charge plus the allowance. Repeat with more entries if noise hides the expected difference. An insensitive control, unbounded variance or missing sample leaves calibration incomplete. Never increase the allowance to pass.
4. Sample after cold fill, repeated reads, relevant edits, eviction, invalidation, disposal and 100 reopen cycles. Verify the retained charge falls and observed memory levels off within the agreed limits. Inject an uncharged retained buffer larger than the allowance and a pinned listener separately. Require both checks to fail. Verify a shared entry survives one reader closing and disappears after the last required reference is released.

Use a separate profile for the [server process group](../server-workbook-calculation/design.md). Do not transfer a browser estimate to a different runtime without measuring it again.

## Evidence boundaries

Use allowlisted identifiers, finite numbers and bounded arrays. Validate reports before comparison, formatting or publication. Reject unrecognized fields, arbitrary strings, paths outside the repository and unbounded cardinality. Exclude workbook data, formulas, search terms, sheet names, document IDs, secrets, stack traces and user identities. Use opaque local ordinals for input identities. Do not retain source objects to preserve an ID. Never include private inputs or raw traces in public artifacts.

Bound recording by event count and bytes. Use fixed counters for high-volume loops. On overflow, count losses and mark the sample incomplete. Never stall the editor or alter a calculation for a recorder. Verify disposal after failed setup, listener errors and cancellation. Release every owner even if another cleanup fails. Compare matched builds with tracing disabled and enabled. Measure startup, script bytes including lazy chunks, CPU, peak memory and retained memory. Check browser and server artifacts for diagnostic code. Production excludes detailed tracing, test endpoints and fixture builders. Keep essential server resource enforcement active in every build.

## Check visible work and the next input

Extend the [browser benchmark](../../../scripts/bench/browser-bench.ts) with generated fixtures and both adapters. Keep the existing smoke measurements. Run the controlled cases against production builds with an external observer. Use a separate instrumented build to attribute phases. Verify equivalent outcomes across builds.

1. Capture input dispatch, handler start, accepted model or draft, first correct visible frame and deferred completion separately. Include input queueing. Measure the next input from its scheduled arrival, including time blocked by the first action. Drive input independently of the editor event loop. Check actual dispatch order and report injected delays separately.
2. Type into a cell with a known suffix. Validate the entire visible draft, caret position, selection and clipping at the expected zoom. Check the formula bar where applicable. After commit, check the painted cell, formatted value and focus. Action task 5.5 covers standalone input. Server tasks 5.6 and 8.4 reuse the same observer for connected input. Hold a connected reply until the pending indication appears. Then verify the final current result. Repeat with a zoom or font setting change during composition. Verify the draft, caret, final text and selection. A changed model or a frame callback alone cannot establish visible correctness.
3. Send a second input after the first correct frame while deferred work is still pending. Verify the second result, caret and selection. Record whether the pair actually overlapped. Hold a continuation deterministically in the test build. A newer edit supersedes an obsolete result. A selection change at the same revision permits valid work to finish under its original action.
4. Inject a hidden caret, clipped glyph, stale suffix, wrong active cell, delayed repaint and blocked second input separately. Require a distinct failure for each. Check final text and geometry against a fresh view. An absent first frame, missing second input or unobserved required overlap is a gap.
5. For controlled typing and keyboard movement, propose **under 200 ms per input** to the first correct frame. This target covers local feedback, including the pending state. Measure remote completion against the separate server profile. Check 199, 200 and 201 ms with an injected clock. Equality fails. One slow sample cannot hide behind a median. Report every breach and the worst pair. Use the [sample minima](design.md) for percentiles. Keep ordinary CI timing advisory. Gate deterministic work, correct output and probe self-tests on all runners.

## Generated comparisons and positive controls

| Case | Expected behavior | Injected failure |
| --- | --- | --- |
| Late selection | Warm a distant cell. Move once, extend a range and inspect a drawing. Verify both endpoints, pane, caret and listeners. | Visit every preceding row block during a selection notification |
| Search | Check exact ordered matches before counting reads. Test limit minus one, limit and limit plus one. Report truncation honestly. | Match the right count at wrong addresses, or traverse a cached list twice |
| Navigation | Compare jump then full enumeration with the reverse order. Resume only while identity and permissions hold. | Reuse an obsolete cursor after row movement |
| Pane | Open, change selection, hide, close, reopen and unmount. Count subscriptions and queries for each state. | Leave a listener attached, create a duplicate on reopen or query while inactive |
| Deferred layout | Compare two edits and an edit followed by a selection change. Verify the last correct frame. | Assign the first continuation to the second input |
| Cache | Exercise cold, warm, forced eviction and pristine reads. Check invalidation reasons and results after history replay. | Treat a list scan as free because it came from a cache |
| Cleanup | Repeat large cases without reducing fixture size. Dispose after partial setup and failed comparisons. | Throw from one cleanup and leave another owner attached |
| Report | Match each counter to its producing caller and peak sample. Test a new route to an existing command. | Hide a peak through summary truncation or claim coverage without exercising the binding |

Vary one dimension at a time. Verify parsed workbook shape and expected output before comparing costs. Include unrelated worksheets, stored rows, text runs, merged regions, formulas, rules, visibility, drawings, report groups and changed references. Separate result size from input size. A required full search may visit each input once. Treat a second traversal as separate work. Give each allowed traversal a purpose and a limit.

## Review a regression

Extend the [benchmark comparison](../../../scripts/bench/edit-bench-comment.ts) and existing change checks. Use the same recorded definitions for interactive runs, staged checks and CI.

- Compare only matching case, fixture digest, variant, mode, workload parameters, counter definition, build type and runtime profile. A changed fixture, failed base run, lost measurement or schema mismatch yields an explicit unavailable reason. Never turn missing data into a zero or an improvement. Keep a removed required case visible as a coverage failure.
- Keep an advisory target separate from the enforced limit. Report new and worsened warnings with the responsible peak callers. Include before, after, unit, delta, threshold, scope and a bounded reproduction recipe. Do not hide a peak contributor when shortening the result. List stable and improved cases in the full report.
- Fail deterministic regressions independently of the availability of the base. Existing pins stay in force until deliberately tightened. Reject a changed input disguised as a faster case. Never trade correctness or a missing measurement for lower work.
- Test exact boundaries and deliberately break each probe. A probe that cannot detect its own injected regression cannot provide evidence. Validate all imported summaries as untrusted data. Render only approved labels and numeric fields. Never run contributed code with publication credentials or insert raw branch output into a review message.
