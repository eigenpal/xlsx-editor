## Why

Users need repeatable imports and transformations with a clear source, preview and rollback.

## What Changes

- Put preparation controls in `@xlsx-editor.dev/pro/data` under the EigenPal Pro License.
- Execute typed transformations in the server package against authorized, versioned inputs.
- Preserve existing connections and query definitions without automatic execution.

## Capabilities

### New Capabilities

- `workbook-data-preparation`: bounded import, transformation, refresh and destination updates.

### Modified Capabilities

None. Keep all existing preservation and refusal rules until the relevant replacement passes its checks.

## Impact

Follow the [package boundaries](../workbook-pro-modules/design.md) and [action checks](../workbook-action-performance/design.md). This plan adds no runtime support.
