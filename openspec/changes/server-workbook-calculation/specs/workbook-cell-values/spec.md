## MODIFIED Requirements

### Requirement: Stored values only

The system SHALL show the value that the file stores for each cell type of the schema, and SHALL NOT evaluate a formula on open.

After an edit or explicit request, a connected view SHALL use verified results for its current revision. It SHALL fall back to marked stored values when proof expires. Standalone views SHALL retain stored values.

#### Scenario: A formula shows its cached result

- **WHEN** a cell opens with `x:f` and a cached `x:v`
- **THEN** the cell shows the cached value through its number format, and no formula is evaluated

#### Scenario: A shared string index out of range

- **WHEN** a cell of type `s` holds an index past the end of the shared string table
- **THEN** the cell shows no text, the problem is recorded with the cell reference, and the store keeps the cell unchanged

### Requirement: Stale formula results are visible

A value or structural edit with remaining formulas SHALL set `x:calcPr/@fullCalcOnLoad`. Undo SHALL NOT clear it. Standalone snapshots SHALL mark all formulas stale for that flag or the affected sheet for `x:sheetCalcPr/@fullCalcOnLoad`. Derived cache writes on a save copy SHALL NOT count as input edits. Connected views MAY narrow staleness with current revision proof. A server save SHALL clear each flag only on its save copy after verifying the entire corresponding scope.

#### Scenario: Undo keeps the stale state

- **WHEN** a standalone host edits a value and then undoes the edit
- **THEN** the value is restored and `fullCalcOnLoad` is still `1`

#### Scenario: A value edit makes results stale

- **WHEN** a standalone host edits a value in a workbook that has formulas
- **THEN** the snapshot reports the formula cells as stale and the adapters show the stale state

#### Scenario: A shown sheet with no formula cell

- **WHEN** the workbook sets `fullCalcOnLoad` and the shown sheet holds no formula cell
- **THEN** the snapshot reports `stale` as false for that sheet, so the adapters show no stale notice, and the saved workbook keeps `fullCalcOnLoad`

#### Scenario: Save after an edit

- **WHEN** the standalone editor saves the workbook after a value edit
- **THEN** the saved workbook part has `fullCalcOnLoad="1"` on `x:calcPr`

#### Scenario: Reopen a saved edit

- **WHEN** a workbook saved with pending results is opened again
- **THEN** every formula cell shows its cached value with the stale state, because `fullCalcOnLoad` is `1`

#### Scenario: A formula with no cached value

- **WHEN** a formula cell opens with no `x:v`
- **THEN** the cell shows no value and the stale state

#### Scenario: A format edit and a call to CELL

- **WHEN** `A1` holds `=CELL("format",B1)`, and the user makes `B1` bold, clears the formats of `B1`, or pastes another cell format on `B1`
- **THEN** the cached results are marked stale, because `CELL("format")` reads the cell format, and the saved workbook asks for a full calculation on load

#### Scenario: A format edit with no call to CELL or GET

- **WHEN** no cell formula or defined name calls `CELL` or a macro function `GET.*`, and the user makes a cell bold
- **THEN** the cached results stay current, because no function result depends on the cell format

#### Scenario: A column width and a call to CELL

- **WHEN** a cell formula calls `CELL`, and the user sets the width of a column
- **THEN** the cached results are marked stale, because `CELL("width")` reads the width, and the saved workbook asks for a full calculation on load

#### Scenario: A row height and a call to GET.CELL

- **WHEN** a defined name calls `GET.CELL`, and the user sets the height of a row
- **THEN** the cached results are marked stale, because `GET.CELL` can read the row height, and the saved workbook asks for a full calculation on load

#### Scenario: A row height and a call to CELL only

- **WHEN** a cell formula calls `CELL`, no formula calls a macro function `GET.*`, and the user sets the height of a row
- **THEN** the cached results stay current

#### Scenario: Partial calculation on save

- **WHEN** one worksheet completes calculation and another contains an unsupported result
- **THEN** the save copy clears only the completed worksheet flag and marks the workbook incomplete
- **AND** the connected view can identify verified results until its revision changes

#### Scenario: Verified save

- **WHEN** the server saves a fully verified workbook
- **THEN** the save copy records completed calculation and clears the applicable stale flags
- **AND** the live store retains its edit revision and undo history

## ADDED Requirements

### Requirement: Metadata-dependent invalidation

When formulas remain, format or width changes SHALL set the workbook stale flag for `CELL` or `GET.*` readers. Height changes SHALL do so for `GET.*` readers. Check cell formulas and defined names without executing macros. Include format clears, pasted formats and cell format index changes.

#### Scenario: A pasted format

- **WHEN** a defined name calls `CELL` and a paste changes a format
- **THEN** the workbook retains the stale flag until verified calculation

### Requirement: Worksheet identity changes

Deleting a sheet SHALL mark remaining formulas stale. Adding, renaming or moving sheets SHALL do so for unreadable references and for readers of sheet identity. These include `INDIRECT`, `CELL`, `INFO`, `_xlfn.SHEET`, `_xlfn.SHEETS`, `_xlfn.FORMULATEXT` and `GET.*`. Include defined names and newly resolved sheet names.

#### Scenario: A sheet name starts resolving

- **WHEN** an added or renamed worksheet supplies a previously missing referenced name
- **THEN** the workbook marks results stale even when no formula text changes
