## Why

A single edit can trigger work across an entire worksheet. Incremental calculation alone cannot fix that cost. The existing edit tests count row measurements and worksheet index builds. They do not measure every reader or caller. A repeated full scan can remain expensive even when every lookup hits a cache.

## What Changes

- Extend [existing work checks](../../../scripts/bench/edit-bench-gates.test.ts) with a development-only inventory of actions and reads.
- Count work from user input to the last dependent update. Keep timing, memory and work as separate checks.
- Provide [reproducible diagnostics](diagnostics.md) for developers and agents. Show causal links, cache decisions, excess work and missing evidence.
- Check the first correct frame and the next input. Test the checks with known rendering, scheduling and cache faults.
- Reduce commits that rebuild an unchanged worksheet index or visit every unchanged row.
- Require the same controls for the [server](../server-workbook-calculation/validation.md), [diagrams](../workbook-diagrams/design.md) and [pivot tables](../workbook-pivot-tables/design.md).
- Keep caches with the code that owns their inputs. Prove correctness against fresh reads before reuse.

## Capabilities

### New Capabilities

- `workbook-action-performance`: action coverage, work counters, bounded retention and incremental read verification.

### Modified Capabilities

None. Keep validation, calculation, save and rendering behavior intact.

## Impact

Start with generated workbooks and test instrumentation. Add each production optimization separately after measuring its cost. Keep production bundles free of profiling registries, fixture generators and retained diagnostic payloads.
