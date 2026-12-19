## Package map

Core keeps everyday operations available locally. Advanced professional workflows use optional modules under the EigenPal Pro License. The separate server package executes worksheet formulas and expensive jobs. It uses the same license. Start with the [implementation guide](execution.md) and follow the [task dependencies](sequence.md).

All paths starting with `./` below are proposed exports of `@xlsx-editor.dev/pro`. The corresponding source directories live under `packages/pro/src/`. Do not create standalone diagrams or pivots packages. Use the EigenPal Pro License for all these modules and for the separate server package.

| Entry | Client responsibility | Server responsibility |
| --- | --- | --- |
| [Core](../workbook-everyday-editing/proposal.md) | Open, preview, basic edits, [table controls](../workbook-table-editing/proposal.md), sorting, filtering, local save | Apply the same typed operations for connected edits |
| [`./diagrams`](../workbook-diagrams/proposal.md) | Read, write and edit charts, diagrams, series and layouts | Validate edits and compute source values and fitted data |
| [`./pivots`](../workbook-pivot-tables/proposal.md) | Create and edit reports, fields, groups, filters and layout | Build shared caches, aggregate, refresh and resolve report reads |
| [`./data`](../workbook-data-preparation/proposal.md) | Design and preview repeatable data transformations | Execute bounded plans against authorized snapshots |
| [`./analysis`](../workbook-analysis/proposal.md) | Scenarios, target search, constraints, sampling and forecasts | Run isolated trials and return verified candidates |
| [`./audit`](../workbook-analysis/design.md) | Explore dependencies, watches, errors and calculation steps | Trace authorized dependencies and evaluate diagnostic requests |
| [`./dashboards`](../workbook-dashboards/proposal.md) | Compose linked views, filters, indicators and drill paths | Produce coherent, authorized view data |
| [`./review`](../workbook-review/proposal.md) | Note authoring, discussions, revision comparison and review decisions | Authorize changes, persist review state and compute differences |
| [`./collaboration`](../workbook-collaboration/proposal.md) | Presence, selections, concurrent input and reconciliation | Order durable changes, recover and coordinate calculation |
| [Server](../server-workbook-calculation/proposal.md) | Host connection through a bounded client contract | Own canonical connected edits, recalculation, storage, jobs and recovery |

Keep the existing automation object model under the EigenPal Pro License. Add supported operations to that model only. Keep the planned paginated output package independent. Reuse the same layout and paint pipeline.

See the [host contract](../workbook-host-integration/design.md) for versioned input, disclosure checks and output. Compose [professional workflows](professional-workflows.md) from these capabilities. Do not fork the grid or calculation engine by industry.

## Data flow

The arrows show data flow. They do not add package dependencies.

```mermaid
flowchart TD
  A[Core preview and editing] --> B{Connected session?}
  B -->|No| C[Local typed edits and stored previews]
  B -->|Yes| D[Authorized server writer]
  E[Optional authoring modules] -->|Typed intent| A
  D --> F[Durable edit revision]
  F --> G[Calculate affected source cells]
  G --> H{Report refresh authorized?}
  H -->|Yes| I[Refresh affected reports]
  H -->|No| J[Keep unresolved reports stale]
  I --> K[Evaluate dependent readers]
  J --> K
  K --> L[Prepare authorized chart and dashboard data]
  L --> M[Publish consistent result generation]
  M -->|Visible data only| A
  M --> N[Validate and save a pinned copy]
```

A manual calculation waits at the committed revision until requested. A stale report blocks only its dependent readers. Independent results remain eligible. An explicit stale save follows the [save policy](../server-workbook-calculation/design.md).

## Composition

1. A host selects imports explicitly. No root import registers every feature. Importing a module performs no upload or connection.
2. Require one compatible peer core. Use one editor-scoped registration and disposal per capability. Reject duplicate handlers, unknown protocol versions and conflicting operation ownership.
3. Put shared public contracts and generic preview primitives in core. Keep licensed implementation outside core. Pure typed planners can run in either host. Separate browser controls from server-only code. Never import the server into a browser. Never load a plugin or handler from workbook content.
4. Calculate available actions from installed capabilities, authorized server features, workbook restrictions and current selection. Use `CHROME_GROUPS`, stable `ChromeSlotId` and `toolbarCommandState` for both adapters. Hide unavailable modules or show an explicit reason. Always recheck authorization before execution.
5. The host can preview an unsupported object without modifying it. Preserve its parts and relationships on unrelated safe edits. Refuse edits when a missing module prevents proof of safety. Never silently convert a report to values.
6. On disconnect, keep pending input separate from committed data. Disable unsupported remote operations. Do not silently fork a connected workbook or display stale data as current.
7. Dispose of subscriptions, jobs, temporary state and retained data on close or permission change. Keep the shared base usable when an optional module fails.

## Connected consistency

Use one publication identity containing session generation, writer token, logical edit revision and result generation. Include authorized source versions and report generations for each contributing object. A single writer accepts typed operations. Local user edits, automation batches and remote changes follow the same validation rules. Never serialize in-memory inverse nodes or arbitrary client code across a trust boundary.

Calculate source formulas, refresh eligible reports, evaluate downstream readers and prepare chart and dashboard data in dependency order. A report with manual refresh remains stale. Block readers that require a fresh report. Detect mixed cycles across formula, table, report and query boundaries before publication. Refuse an unsupported mixed cycle. Independent components can complete with explicit unresolved states for other components. A resource failure publishes no partial result for the affected job. Only replace a connected view after its authorized dependencies agree. Offscreen consumers receive version invalidations.

Use immutable result layers for derived values. Apply typed cache writes only on a disposable save copy. Reject a save that combines incompatible revisions or exposes unauthorized cached data. Distinguish a normal workbook save from an explicit restricted projection. A projection must never replace its source.

## Delivery milestones

Use the [task order](sequence.md) for prerequisites. Each milestone below has a separate observable result.

1. Establish [work measurement](../workbook-action-performance/design.md), package guards and preservation fixtures.
2. Verify the isolated formula engine and bounded server failure handling. Measure single-cell edits before increasing scale.
3. Change a quantity, calculate only its dependents, save, reopen and recover the same value. Verify everyday edits independently.
4. Deliver diagram and pivot authoring as separate modules. Connect chart data and shared report refresh only after source proof.
5. Add data preparation, analysis and auditing. Build dashboards from proven source contracts.
6. Deliver review, reconciliation and construction workflows. Start collaboration only after the hands-on checkpoint.
7. Verify every combination through the applicable evidence, security, performance and release checks.

## Work evidence across modules

Use the [work checks](work-checks.md) with the first implementation of every reader and action. Keep the [diagnostic record format](../workbook-action-performance/diagnostics.md) independent of optional modules. Join [connected operations](../server-workbook-calculation/diagnostics.md) by cause, even when they share an edit revision. Test one module alone, paired consumers and missing capabilities. Count shared physical work once. Measure the additional requests, listeners and retained bytes for each consumer. Repeat after hiding, closing, revoking and reopening the module. Verify idle work and release of retained state. No module may depend on a diagnostic build for correctness, resource enforcement or permission checks.

## Local integration checks

Test core alone, each optional export alone with core, all exports together and no server. Repeat with a connected host, a missing handler, a version mismatch, denied access and a dropped connection. Inspect built bundles and runtime identity. Verify zero optional code in standalone core and zero evaluators in all browser builds. Ensure a chart-only client can preview a stored report without importing the report editor. Run one scenario from source edit through report, chart, dashboard, undo, save, reopen and recovery. Use deterministic source versions, delayed replies and revoked access. Check one visible generation at each step. Apply the [performance checks](../workbook-action-performance/design.md) to cold import, idle controls, active use and disposal.
