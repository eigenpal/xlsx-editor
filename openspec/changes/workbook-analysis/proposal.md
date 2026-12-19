## Why

Users need to explore alternatives and explain results without changing the live workbook during a trial.

## What Changes

- Add `@xlsx-editor.dev/pro/analysis` and `@xlsx-editor.dev/pro/audit` under the EigenPal Pro License.
- Keep basic formula input, error display, calculation status and stale indicators available without these modules.
- Use isolated server trials, authorized traces and explicit acceptance of changes.

## Capabilities

### New Capabilities

- `workbook-analysis`: scenario comparison, numerical analysis and formula diagnostics.

### Modified Capabilities

None. Keep all existing preservation and refusal rules until the relevant replacement passes its checks.

## Impact

Follow the [package boundaries](../workbook-pro-modules/design.md) and [action checks](../workbook-action-performance/design.md). This plan adds no runtime support.
