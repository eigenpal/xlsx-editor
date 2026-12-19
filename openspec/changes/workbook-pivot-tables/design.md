## Roles

Core displays stored output cells. A stored range alone does not establish that the pivot table is current. Keep markup, relationships and cached source data on safe saves. Keep existing structural refusals for unsupported cases. Show a stale indicator after a relevant edit. Do not infer the contents of a missing report from the visible cells.

Place the report model, field controls, commands and typed write planners in `packages/pro/src/pivots/`. Expose them through `@xlsx-editor.dev/pro/pivots`. Keep report controls independent of `@xlsx-editor.dev/pro/diagrams`. The [server](../server-workbook-calculation/design.md) consumes the pure report plan. It performs all heavy computation. The [diagrams module](../workbook-diagrams/design.md) receives only the chart data and permissions it needs. Use one peer core. Never send the entire source cache to a browser to render totals.

## Format map

Use ECMA-376 Part 1 and the Transitional schema.

| Subject | Subclauses | Elements and types |
| --- | --- | --- |
| Workbook and cache | 18.2.17, 18.10.1.67, 18.10.1.68 | `x:pivotCache` (`CT_PivotCache`), `x:pivotCacheDefinition` (`CT_PivotCacheDefinition`), `x:pivotCacheRecords` (`CT_PivotCacheRecords`) |
| Source | 18.10.1.7, 18.10.1.95 | `x:cacheSource` (`CT_CacheSource`), `x:worksheetSource` (`CT_WorksheetSource`) |
| Typed records | 18.10.1.3, 18.10.1.90, 18.10.1.77, 18.10.1.97 | `x:cacheField` (`CT_CacheField`), `x:sharedItems` (`CT_SharedItems`), `x:r` (`CT_Record`), `x:x` (`CT_Index`) |
| Report | 18.10.1.73, 18.10.1.49, 18.10.1.74 | `x:pivotTableDefinition` (`CT_pivotTableDefinition`), `x:location` (`CT_Location`), `x:pivotTableStyleInfo` (`CT_PivotTableStyle`) |
| Fields | 18.10.1.69, 18.10.1.81, 18.10.1.14, 18.10.1.62 | `x:pivotField` (`CT_PivotField`), `x:rowFields` (`CT_RowFields`), `x:colFields` (`CT_ColFields`), `x:pageField` (`CT_PageField`) |
| Measures and filters | 18.10.1.22, 18.10.1.8, 18.10.1.33 | `x:dataField` (`CT_DataField`), `x:calculatedItem` (`CT_CalculatedItem`), `x:filter` (`CT_PivotFilter`) |
| Report reads | 18.17.7.137, 18.3.1.40 | `GETPIVOTDATA` in `x:f` (`CT_CellFormula`) |

## Report lifecycle

1. Index workbook cache IDs, relationships, source ranges, defined names, tables, cache fields, report owners and output locations. Validate reference bounds, actual record lengths, shared item indices and field identity. Never allocate from declared counts. Preserve caches without records, deleted items, unknown extensions, unavailable sources and external connection metadata.
2. On open, preview saved output only. Distinguish missing output, stored values, stale data and confirmed results. Preserve refresh preferences. Never start a query, refresh, recalculation or source upload from a file flag.
3. Create, move, duplicate, rename or delete a report through a typed transaction. Choose shared or independent caches explicitly. Delete only unreferenced parts. Check sheet protection, merged ranges, tables, other reports, spills, existing content and grid bounds.
4. Treat a source edit as an invalidation. Invalidate all reports that share the cache and their readers. In manual refresh mode retain the last report with a stale mark. Automatic refresh requires explicit host configuration. A calculation request alone never refreshes an external source. A report layout change can reuse a proven cache.
5. Calculate dirty source formulas for a pinned revision. Build one source cache per source version and schema. Preserve item identity across reordering. Remap filters and field indexes by verified identity. Refuse an ambiguous rename or missing mandatory field. Detect loops from source formulas back to report outputs.
6. Aggregate and lay out a new report privately. Verify the complete output footprint before superseding the old output in the result layer. Mask obsolete output only where ownership is certain. Never erase adjacent notes or user data. Stage all reports sharing a refreshed cache together. A failure leaves every prior report intact and visibly stale.
7. Update `GETPIVOTDATA`, direct cell readers, conditional formatting and charts from the same published generation. Use the [server save copy](../server-workbook-calculation/design.md) for derived results. Checkpoint explicit refresh intent and authorized source versions. Preserve report definitions in edit history. Reject partial cache, report, relationship or chart updates. Reopen without recomputing.

## Advanced behavior

- Place, reorder and remove row, column, filter and value fields. Support repeated values with distinct captions and aggregation settings.
- Support sum, count, numeric count, mean, minimum, maximum, product, sample and population variance and standard deviation. Handle blanks, missing values, errors, dates, numeric text, booleans and duplicate captions separately. Require a separate exact implementation and memory budget for distinct counts.
- Support grand totals, subtotals, running totals, differences, percentage differences, percentages by row, column, parent and total, rank and index. Compute totals from underlying records. Do not average averages or sum distinct counts.
- Group dates by calendar intervals, numbers by bounds and step, and selected members by explicit sets. Test ungroup, out-of-range values, overlapping names, fiscal boundaries and both date systems.
- Support compact, outline and tabular layouts, repeated labels, blank lines, expand and collapse, empty members and subtotal placement. Preserve number formats, widths, indentation, banding, headers, conditional formatting and print options.
- Support manual order, label and value sorting, top and bottom filters, date filters, search and multi-selection. Link visual member filters and date intervals across compatible reports. Keep report-local filters independent.
- Add calculated fields, calculated items and evaluation order through the bounded formula engine. Track unsupported cube hierarchies, relationships, measures and external models separately. Never silently flatten them.
- Permit detail extraction only with explicit source-row permission. Reauthorize after filtering or reconnect. Do not expose hidden source records, retained items or detail rows through aggregate payloads, errors, logs or exports. Refuse full workbook downloads for viewers without permission to receive embedded cache data.

## Bounded execution

Stream input blocks. Encode repeated field values once. Aggregate only observed group keys. Use checked arithmetic before estimating the row and column product, measures, totals, labels and output bytes. Limit cardinality, grouping depth, distinct values, retained member lists, partitions, disk and work per run. Partition to scoped temporary storage when needed. Merge partitions in stable order. Stop before any limit. Reuse a cache for compatible reports. Apply row changes incrementally only when the old contribution can be removed exactly. Rebuild an affected group for noninvertible measures or changed membership. Compare with a full refresh. Use the same isolation, queue, cancellation and recovery rules as server calculation.

## Local acceptance

Use rows `(East,A,10)`, `(East,B,30)` and `(West,A,20)`. Put region on rows and product on columns. Expect East 40, West 20, A 30, B 30 and total 60. The missing West/B combination remains empty. Filter to A in another report sharing the cache. Expect 30. Change East/A to 25. Before refresh expect stale output. After refresh expect East 55, West 20, A 45, B 30 and total 75. The filtered report returns 45. A report lookup for East/A returns 25. Verify one cache build and consistent chart data. Undo, refresh, redo, refresh, save and reopen. Check both reports and all dependent formulas.

Repeat with an occupied destination, missing cache, invalid shared index, duplicate field, protected sheet and interrupted refresh. Load one million source rows in the paged profile. Compare low-cardinality groups with exact expected sums. Use a separate high-cardinality case whose dense output exceeds the grid. Require refusal before allocation. Verify retention limits, denial of detail reads, zero network access, schema validity, repair records and reference PDFs.

## Refresh and history

Use [server publication rules](../server-workbook-calculation/design.md) for all result generations. An explicit refresh replaces derived results without entering edit history. Undo and redo act on source or definition edits. In the worked case, undo restores 10, refresh restores 60, redo restores 25 and a final refresh restores 75. The connected read layer serves both report lookups and ordinary references to report output. Reserve the proposed region against tables, spills, query output and other reports before publishing.

Preserve `refreshOnLoad` without executing it. For `x:pivotCacheDefinition` (`CT_PivotCacheDefinition`, 18.10.1.67), write `invalid="1"` on the save copy after a source change without verified refresh. Clear it only after verified refresh. Respect `saveData="0"` by omitting records from the saved cache. If records are absent, require a proven in-memory result or an authorized source for regrouping. Otherwise refuse. A missing or incompatible handler always leaves the existing report intact.

## Standalone and connected saves

Core owns a narrow typed cache invalidation operation. Use it for both standalone and connected saves. After a source edit set the affected cache's `invalid` flag even when the report editor is absent. When a binding is uncertain, invalidate all potentially affected caches or refuse the unsafe edit. On reopen inspect that flag before showing the output region, direct readers, report lookups and bound charts. Keep stale output visibly stale. An unresolved report alone permits an incomplete save with prior safe caches. Follow the [effective cell ownership rules](../server-workbook-calculation/design.md) for a changing report footprint.

The pivots planner owns the narrow rename of `c:pivotSource` (`CT_PivotSource`, 21.2.2.144). Update the verified name in the same transaction without requiring the diagrams editor. Keep all other chart authoring in the diagrams module. Refuse an ambiguous relationship.
