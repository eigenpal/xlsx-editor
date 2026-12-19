## Why

A user edits a quantity. The table, total and chart must agree after calculation. A large workbook can make the browser unresponsive. A single expensive edit can also exhaust a shared server. We need a server that calculates affected cells, reports progress and preserves the last safe workbook.

## What Changes

- Plan a private ESM package, `@xlsx-editor.dev/server`, under the EigenPal Pro License.
- Move the planned read-only engine in [workbook-formulas](../workbook-formulas/proposal.md) into that package. Its first function set is a milestone. The [inventory](functions.md) defines the wider target.
- Add an optional server session for typed edits, calculation, save and recovery. Keep standalone editing and stored values available without a server.
- Render cells, tables and DrawingML charts on the client. Send bounded changes for visible data and watches.
- Require resource limits, process isolation and [local acceptance tests](validation.md) before enabling automatic calculation.
- Trace each [server boundary](diagnostics.md) in development. Separate queue delay, work, reuse, delivery, discarded results and cleanup.

## Capabilities

### New Capabilities

- `server-workbook-calculation`: server editing, incremental results, client feedback, calculation coverage, safe save and resource control.

### Modified Capabilities

- `workbook-cell-values`: extend D3 of `typed-ooxml-workbook-editor` for connected results and verified saves. Keep standalone rules unchanged. Apply this delta after the production change establishes the base capability.

Archive `typed-ooxml-workbook-editor`, `workbook-structure-editing` and `workbook-formulas` before this change. The isolated formula tests use a separate input contract. Connected sessions require proof for every reused result.

## Impact

The server depends on one peer copy of `@xlsx-editor.dev/core`. Core provides typed operations, validation, snapshots and shared client behavior. The adapters share that behavior.

Automation uses the existing workbook model. There is no automatic upload, calculation on open, collaboration protocol or execution of embedded code. This proposal adds no runtime support. [Tasks](tasks.md) list the delivery order.
