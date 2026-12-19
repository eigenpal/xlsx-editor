## Why

A workbook can contain several pivot tables that share one cache. Users need to inspect saved reports, change fields and refresh totals without losing filters or source data.

## What Changes

- Core previews stored cells and styles. It preserves unfamiliar report parts. It never refreshes on open.
- Add advanced pivot table reading, creation, writing and editing to `@xlsx-editor.dev/pro/pivots` under the EigenPal Pro License.
- Use `@xlsx-editor.dev/server` for source evaluation, grouping, aggregation, refresh and dependent calculations.
- Connect pivot charts through `@xlsx-editor.dev/pro/diagrams`. Keep reports usable without chart authoring.

## Capabilities

### New Capabilities

- `workbook-pivot-tables`: cache ownership, report editing, bounded refresh, report previews, formula dependencies and recovery.

### Modified Capabilities

None. Keep existing structural refusals until typed changes can prove that all affected references remain valid.

## Impact

Use one workbook store and the existing edit revision. Keep analysis on the server and controls on the client. Report preservation, preview, editing, server refresh and external data access require separate evidence.
