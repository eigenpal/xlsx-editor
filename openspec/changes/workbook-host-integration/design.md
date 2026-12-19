## Authorized inputs

Preserve file declarations as data. Use ECMA-376 Part 1, 18.12.2, `x:queryTable` (`CT_QueryTable`), 18.13.1, `x:connection` (`CT_Connection`), 18.14.7, `x:externalBook` (`CT_ExternalBook`), and 18.14.8, `x:externalLink` (`CT_ExternalLink`). Never follow a stored address, execute a query or start a refresh on open.

1. Accept an explicit host grant for a named source, scope, operation and expiry. Use an opaque snapshot ID, immutable version, schema, column identities, types, units, row identities, digest and work limits. Keep credentials and source locations outside the workbook, job messages, diagnostics and cached views.
2. Use bounded reads over authorized snapshots for external workbook ranges, query results, regional data and linked fields. For multidimensional sources, identify relationships, cardinality, hierarchies, measures, time rules and missing members. Check key uniqueness, unmatched rows, many-to-many expansion and cross-source cycles before aggregation. Use [data preparation](../workbook-data-preparation/design.md) for transforms and [pivot tables](../workbook-pivot-tables/design.md) for grouping.
3. Stage each replacement under a new version. Validate complete pages, schema, permissions, digest and cost before switching. Preserve the old snapshot on failure. Mark affected readers stale when the underlying version changes. Invalidate only dependent formulas, reports, plans, views and approvals. Refuse publication against an obsolete version.
4. Calculate canonical results under the writer's authority. Apply disclosure checks to sources and every derived payload. Require explicit permission for approved aggregates. Refuse unauthorized detail, comparisons and combinations that expose restricted values. Personal dashboard filters never change the workbook result layer.
5. The host owns retention, access revocation, encryption keys, audit retention and delivery destinations. Release pins, caches, pages and temporary outputs on termination. Retain accepted edits through the documented recovery window. Check expiry and revocation at admission, each delivery and final publication. Test two tenants with identical source names and different grants. Never reuse results across those tenants.

## Automation

Use `XlsxEditor.createServer(bytes)`, `XlsxEditor.createBrowser(editor)` and the existing runtime batch model. Keep session transport separate from workbook members. Server automation alone never authorizes an upload or calculation. Use the [manifest](../../../packages/editor-api/compat/manifest.json) and conformance fixtures to verify each supported subset.

- Cover collections, ranges, names, tables, formulas, validation, sorting, filters, charts, reports and events as their owners land. [Server task 5.2](../server-workbook-calculation/tasks.md) owns calculation members.
- Verify signatures, enums, object lifetimes, collection order, null objects, unloaded values, read-only properties and mode-specific refusals. Queue operations in order. Check `load()` and `context.sync()` against ordered reads, writes and calculation boundaries. Reject unsupported combinations explicitly. Never expose a private cache operation through a public batch.
- Reuse typed edits, validation, protection, history, receipts and refusal reasons. Test a failed middle edit in one atomic group. Preserve earlier independent accepted groups. Emit one ordered event per accepted change. Remove listeners after disposal. Suppress duplicate retry events.
- For bulk runs, isolate each file and bound concurrent jobs, intermediate storage and queued output. Return one receipt per accepted file. Distinguish cancellation, refusal, retry and stale source. Retry only authorized pending work. Never publish another file's output under a reused job key.

## Output and delivery

- Core owns [page setup and preview](../workbook-everyday-editing/design.md) and delimited exchange. The output package reuses layout, fonts, clipping, page breaks, drawing geometry and accessible descriptions. Render selected ranges, named print areas or explicit sheets. Support page ranges and bounded image output. Test empty areas, hidden rows, wrapped text, large drawings, header repetition, page numbering and permitted font embedding.
- Pin one source revision, result generation and authorization scope for the entire job. Distinguish a preserved workbook save, a printable view and a new restricted projection. Never remove unknown parts from the original to create a distribution copy.
- Permit an original download only when the viewer may read its full contents. Build a restricted copy from an explicit allowlist into a new identity. Exclude all unverified content. Check hidden data, formulas, links, images, notes, metadata, relationships, report records, shared strings and cached points. Fail closed if any output cannot be verified. Include accessible descriptions in the disclosure checks.
- Apply the [server budgets](../server-workbook-calculation/design.md) to rendering, compression, spool files and delivery. Cap pages, pixels, embedded bytes, decoded images, font work and outstanding writes before allocation. Validate staged bytes before release. Cancel and discard unpublished output on lost permission or resource failure. Keep a delivery receipt distinct from approval and workbook history. An export never sends a notification by itself.

## Local acceptance

- Bind two readers to source A and one to B. Replace A during a calculation. Reject its late result, invalidate both A readers and reuse B only with unchanged proof.
- Use three files. Accept one, refuse one malformed file and cancel one before acceptance. Retry all three under the same job identity. Verify one event for the accepted edit and distinct outcomes.
- Set one repeated heading and a manual break. Check two pages with matching preview and output geometry. Reconcile page subtotals of 20 and 21 to a total of 41. Check a missing font and a cancelled render.
- Seed a restricted marker separately in every nonvisible location listed above. Inspect decoded output, relationships, extracted text and accessible descriptions. Check visual content with a synthetic reference. Expect no marker in a permitted summary. Revoke access before delivery and require zero released bytes. Verify the source is unchanged in both cases.
