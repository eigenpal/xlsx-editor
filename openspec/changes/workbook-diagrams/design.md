## Package boundary

Core owns worksheet geometry, anchors, clipping, viewport selection, stored preview data and generic drawing primitives. Keep `packages/core/src/layout/drawings.ts` responsible for anchor placement. Leave the existing structural blockers and package preservation in core. Core alone must display a supported chart from stored series or a safe embedded fallback. Use a labelled placeholder when neither is available. Report missing preview separately from a blank data series. Never fetch a linked picture or evaluate data on open. Do not silently flatten a drawing into an image on save.

The diagrams module uses one peer core. It supplies the full read model, editable objects, chart bindings, advanced visual layout, hit testing, accessible controls and typed operation planners. Keep pure model and serialization code usable on the server without a document or window. Register capabilities per editor instance. Use the same typed operations for a connected session and a local editor. Connected hosts must install the matching operation handler before accepting a diagrams edit. Refuse missing handlers or incompatible versions before changing the workbook. Never accept arbitrary XML, executable handlers or part paths from a client. Keep browser controls out of the server import graph. Keep the evaluator out of both preview and diagrams bundles.

## Format map

Use ECMA-376 Part 1 and the corresponding Transitional schemas.

| Subject | Subclauses | Elements and types |
| --- | --- | --- |
| Drawing anchors | 20.5.2.1, 20.5.2.24, 20.5.2.33 | `xdr:absoluteAnchor` (`CT_AbsoluteAnchor`), `xdr:oneCellAnchor` (`CT_OneCellAnchor`), `xdr:twoCellAnchor` (`CT_TwoCellAnchor`) |
| Object links | 20.5.2.16, 21.2.2.26 | `xdr:graphicFrame` (`CT_GraphicalObjectFrame`), `c:chart` (`CT_RelId`) |
| Chart model | 21.2.2.29, 21.2.2.27, 21.2.2.145 | `c:chartSpace` (`CT_ChartSpace`), `c:chart` (`CT_Chart`), `c:plotArea` (`CT_PlotArea`) |
| Series | 21.2.2.167 through 21.2.2.174 | `c:ser` with `CT_ScatterSer`, `CT_AreaSer`, `CT_RadarSer`, `CT_BarSer`, `CT_LineSer`, `CT_PieSer`, `CT_SurfaceSer` or `CT_BubbleSer` |
| Bindings | 21.2.2.65, 21.2.2.123, 21.2.2.201 | `c:f` (`xsd:string`), `c:numRef` (`CT_NumRef`), `c:strRef` (`CT_StrRef`) |
| Stored points | 21.2.2.120, 21.2.2.199 | `c:numCache` (`CT_NumData`), `c:strCache` (`CT_StrData`) |
| Diagram links and content | 21.4.2.22, 21.4.2.10, 21.4.2.16 | `dgm:relIds` (`CT_RelIds`), `dgm:dataModel` (`CT_DataModel`), `dgm:layoutDef` (`CT_DiagramDefinition`) |
| Diagram appearance | 21.4.4.3, 21.4.5.7 | `dgm:colorsDef` (`CT_ColorTransform`), `dgm:styleDef` (`CT_StyleDefinition`) |

## Load, edit and save

1. Resolve internal relationships by owner and type. Guard cycles, missing parts, duplicate IDs and invalid targets. Preserve alternate content, extension lists, chart sheets, style parts, embedded workbooks and unknown siblings. Keep external and embedded data inert. Bound frame count, series, sparse points, text and pixels.
2. Read stored positions and point indices without expanding count attributes. Keep gaps distinct from zero or empty text. Prefer one complete preview source. Never combine unrelated stored and current generations.
3. Build the editable model lazily. Preserve axis IDs, order, point formatting, source text and sheet identities. Represent diagram nodes and connections separately from their layout and drawing fallback.
4. Plan the smallest typed changes. Submit one `WorkbookDocumentStore.transact` per user gesture. Allocate collision-free part names and relationship IDs. Clone shared parts before changing one owner. Remove a part only when the last owner disappears. Check every touched part and relationship atomically.
5. On sheet rename, insertion, deletion, move, copy or paste, update all proven bindings and anchors together. Preserve the original structural refusal when an unknown reference could move. Undo and redo restore every affected part.
6. Track series by worksheet, table, defined name, spill or report identity. Send only bounded source changes. A source edit invalidates its chart. Use a single verified revision for title, categories, series and labels. Keep old values visibly stale until data arrives. Never claim that calculation has refreshed an external source.
7. For save, apply derived chart caches on the server save copy through typed operations. Persist direct authoring edits in the live history. Refuse an inconsistent cache rewrite. Preserve stale originals when the format permits. Report unresolved charts on save and reopen. Require a separate completion check for chart data. Worksheet calculation flags alone cannot certify chart caches.

## Coverage by object

- Cartesian charts include horizontal bars, columns, area, line, stacking, percentage stacking, scatter, bubbles and combinations.
- Other chart families include pie, split pie, doughnut, radar, stock, surface and three-dimensional variants.
- Track histogram, cumulative frequency, box plots, waterfall, funnel, hierarchy, geographic and other extension charts separately. Require a fixture for each extension before authoring. Never request map data from a workbook.
- Support primary and secondary axes, date and text categories, tick intervals, scale, log base, bounds, crossing and reversal. Include gridlines, legends, titles, data tables, labels from cells, number formats and multi-level categories.
- Cover markers, line smoothing, gradients, patterns, transparency, theme colors, per-point formatting, gap width and overlap. Include hidden rows, missing data policy, negative values, error bars, trend lines, confidence bands and equation labels. The server computes fitted values and statistics. The client places and paints them.
- Cover diagram lists, processes, cycles, trees, organization charts, matrices, pyramids, networks and picture layouts. Support node text, hierarchy, direction, ordering, assistants, connectors, alignment, spacing, theme and manual overrides. Bound graph traversal and constraint passes. Refuse destructive conversion when a layout is unknown.
- Cover selection, keyboard navigation, resize handles, snapping, grouping, stacking order, copy, move, deletion and alternative text. Provide accessible data tables and descriptions. Keep row and column resizing consistent with anchor behavior.
- Treat inline miniature charts, pivot charts and chart sheets as separate surfaces. Test clipping, zoom, frozen panes and print bounds.

## Local acceptance

Build synthetic fixtures with open fonts. Require measured preview and edited reference PDFs for each rendering family. Check both adapters with and without the package. Verify preview-only bundles exclude all optional implementation code. Use two charts sharing a source. Edit a series, move one chart, change one source value and undo each change. Verify independent ownership, sparse point identities, axis pairs, source references and history after reopen. Repeat with a linked pivot report, a stale reply, a malformed relationship, a cyclic diagram and a huge point index. Check the unmodified parts, schema, repair record, fidelity, cancellation, peak memory and visible-only paint.

## Preview freshness and access

Use [server result generations](../server-workbook-calculation/design.md) for connected chart data. Treat saved caches as stored previews on open. Never label them current without proof. A source edit or a source sheet or workbook stale flag invalidates the displayed preview. Check workbook and sheet stale flags, calculation completion and report validity on reopen. Stored points alone remain unverified. Never substitute fresh values for individual cached points. Rebuild a complete verified series or keep the previous preview marked stale. An unresolved binding retains the old cache and a diagnostic. Never follow references to external workbooks. For a new standalone chart, construct a complete cache from verified literal inputs or omit the optional cache. If neither produces a valid object, refuse. Never calculate a formula to fill a missing point.

For `c:plotVisOnly` (`CT_Boolean`, 21.2.2.146) and `c:dispBlanksAs` (`CT_DispBlanksAs`, 21.2.2.42), check hidden rows, filters, gaps and zero values separately. Preserve `c:pivotFmts` (`CT_PivotFmts`, 21.2.2.143). Use the shared report rename operation to update `c:pivotSource` (`CT_PivotSource`, 21.2.2.144) when a report changes name. Refuse removal or rename when a dependent chart cannot be updated safely. Regenerate a diagram fallback after a node edit or remove it only when optional and independently owned. Update its relationship atomically. Refuse the edit when fallback safety is uncertain. Check source authorization before returning caches, images, tooltips, labels, accessible tables or saved bytes. Use a neutral placeholder for denied data. Never deliver restricted old points as stale previews.
