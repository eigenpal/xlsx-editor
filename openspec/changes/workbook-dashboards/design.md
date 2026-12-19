## Composition

Support cell-based layouts, report views, charts, miniature charts, numeric indicators, comparisons, thresholds, linked captions, legends, date intervals, member selectors, navigation targets and accessible table alternatives. Bind by stable worksheet, object, field and source identity. Never identify a report by caption alone. Reuse [chart bindings](../workbook-diagrams/design.md) and [report ownership](../workbook-pivot-tables/design.md). Do not embed a second evaluator or aggregation engine.

Represent supported worksheet objects through their native typed operations. Keep host-only layouts and saved personal filters in separate versioned metadata with explicit export limits. Distinguish a personal filter from a shared workbook edit. Never persist one as the other. Use client controls for arrange, align, distribute, lock, resize, reorder, undo, keyboard navigation and alternative descriptions. A missing optional module preserves stored output and exposes the missing capability.

## Update contract

1. Resolve one authorized view manifest. Name required sources, dependent widgets, filter scope and visible bounds. Reject circular filter routes and incompatible field mappings. Allow independent filters on unrelated sources.
2. Coalesce filter gestures. Cancel superseded work without cancelling an accepted workbook edit. Bind the request to view version, access version, edit revision and source versions.
3. Reuse personal projections only for equivalent filters, sources and permissions. Compute dependent charts and indicators from one report generation. Limit cardinality, pages and bytes.
4. Publish one coherent group of affected widgets. Keep the prior group visibly stale until ready. Never combine old totals with updated categories. Distinguish no rows, missing data, errors, stale and denied access. Handle late replies, offline recovery and deleted fields without discarding the user's configuration.
5. Apply visibility and permissions before returning values, labels, tooltips, drill paths or exports. Remove revoked results immediately. Never include hidden detail in a chart payload or accessible label.
6. Render only visible widgets. Unsubscribe closed views. Preserve focus and reading order across updates. Export a pinned authorized snapshot with visible filter context and stale indicators, or refuse a current-only export.

## Local checks

Use the two reports in the pivot plan. Add a total, a chart and an independent table. Change the filter twice and deliver replies in reverse order. Verify one final total, chart and report generation. Keep the independent table unchanged. Test a denied source, deleted field and absent chart editor. Simulate 100 offscreen widgets. Verify that hidden widgets create no chart layout or detail subscriptions.

## Personal and shared state

A personal filter creates a viewer-specific projection over authorized data. It never changes the canonical layer, worksheet formulas, shared report, result generation or workbook save. Use a separate view version to discard superseded projections. Persist a shared filter only through an explicit report definition edit with one history entry. Follow that edit with derived refresh under the report refresh policy.
