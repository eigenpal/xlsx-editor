## Why

Workbook preview, local edits, advanced tools and server calculation need clear ownership. A host should install only the features it needs. Losing a module must never lose workbook content.

Consider a quantity edit in a cost sheet. The user must see the new quantity immediately. Until calculation finishes, the editor must show which totals can be out of date. In the [first connected case](acceptance.md), the total changes from 31 to 41. Only the changed line and the grand total need calculation. A second reader must reuse the answer. Save, reopen and recovery must preserve the accepted edit.

This proposal coordinates the implementation. The [support matrix](../../../docs/site/data/support-matrix.ts) describes current behavior.

## What Changes

- Keep [everyday editing](../workbook-everyday-editing/design.md), preview, sorting and filtering in core.
- Plan independent entry points in `@xlsx-editor.dev/pro` under the EigenPal Pro License.
- Use `@xlsx-editor.dev/server` under the EigenPal Pro License for updates, recalculation and expensive jobs.
- Keep the existing automation package independent. Use a single shared core instance.
- Use [host integration](../workbook-host-integration/design.md) for authorized sources, bulk jobs and controlled output.
- Track missing workflows, evidence and implementation order in the [feature inventory](features.md).
- Give each step a [measurable case and a fault to inject](work-checks.md). Check each new consumer with its first implementation.

## Capabilities

### New Capabilities

- `workbook-pro-modules`: optional feature registration, capability discovery, isolation and safe fallback.

### Modified Capabilities

None. Keep existing core features and package exports available.

## Impact

The new module entry points and the calculation service are proposals. This plan changes no package exports or workbook behavior. Keep local editing available without a connection. Do not start collaboration until core editing passes its hands-on checkpoint.

## Review the plan

| Question | Where to look | What to verify |
| --- | --- | --- |
| What stays in core? | [Feature inventory](features.md) and [package map](design.md) | Open, preview, edit, filter and save without a server or optional module. |
| What runs on the server? | [Calculation design](../server-workbook-calculation/design.md) and [function register](../server-workbook-calculation/function-register.md) | Check affected inputs, result freshness, undo and save. Distinguish tested signatures from planned and inert entries. |
| Can we explain a slow edit? | [Action diagnostics](../workbook-action-performance/diagnostics.md) and [server diagnostics](../server-workbook-calculation/diagnostics.md) | Find the requesting caller, repeated work, invalidated cache, queue delay and first correct visible response. |
| What happens under load? | [Resource and failure cases](../server-workbook-calculation/validation.md) | Bound memory and CPU, cancel obsolete work, recover durable edits and keep another workbook responsive. |
| How do reports and drawings interact? | [Pivot tables](../workbook-pivot-tables/design.md), [diagrams](../workbook-diagrams/design.md) and [integrated cases](acceptance.md) | Keep previews available. Publish compatible results across cells, reports, charts and dashboards. |
| Which complete workflows matter? | [Professional workflows](professional-workflows.md), [reconciliation](../workbook-reconciliation/design.md) and [construction costs](../workbook-construction-costs/design.md) | Trace a difference, approve one change, retry safely and verify the exported totals. |
| How does implementation resume? | [Implementation guide](execution.md), [task order](sequence.md) and [work checks](work-checks.md) | Identify the first ready task, its prerequisites, its expected result and a fault its checks must detect. |
