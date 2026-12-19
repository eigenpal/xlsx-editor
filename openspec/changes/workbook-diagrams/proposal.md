## Why

A chart can survive a save while the grid omits it. Users need an accurate preview before editing. An edit must preserve data bindings, caches, unknown drawings and relationships.

## What Changes

- Keep basic read-only preview in core. Keep existing cell editing, image and shape support.
- Put `packages/pro/src/diagrams/` behind `@xlsx-editor.dev/pro/diagrams` under the EigenPal Pro License.
- Put full chart and diagram reading, creation, writing, editing and advanced layout in this optional module.
- Give the [server](../server-workbook-calculation/design.md) responsibility for calculated data and expensive analysis.
- Connect [pivot tables](../workbook-pivot-tables/design.md) through versioned report data.
- Keep a single client paint path. Never install a second workbook store.

## Capabilities

### New Capabilities

- `workbook-diagrams`: stored previews, full chart and diagram models, transactional editing, data bindings and visual evidence.

### Modified Capabilities

None. Extend the existing drawing pipeline through optional capabilities. Keep unsupported objects intact.

## Impact

No chart editor exists in core to relocate. Keep the existing safety checks there. Move the planned authoring work out of core and server into the diagrams module. Track preview and editing separately in the support matrix as each feature ships.
