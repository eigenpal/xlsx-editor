## Why

Users need to sort records, filter rows and edit tables without breaking references.

## What Changes

- Keep basic tables, range sorting, filters and validation controls in core.
- Use the server for large connected operations and formula-dependent results.
- Keep advanced pivot tables, report controls and repeatable transformations optional.

## Capabilities

### New Capabilities

- `workbook-table-editing`: typed table edits, row order, filter visibility and input validation.

### Modified Capabilities

None. Keep all existing preservation and refusal rules until the relevant replacement passes its checks.

## Impact

Follow the [package boundaries](../workbook-pro-modules/design.md) and [action checks](../workbook-action-performance/design.md). This plan adds no runtime support.
