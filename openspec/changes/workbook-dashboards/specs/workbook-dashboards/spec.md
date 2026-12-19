## Purpose

Users need linked charts, reports and indicators that show consistent data after edits and filtering.

## ADDED Requirements

### Requirement: Shared filters

The dashboard SHALL apply a linked filter only to compatible authorized targets.

#### Scenario: Unrelated report

- **WHEN** a user filters one report group
- **THEN** independent groups keep their prior selection and data

#### Scenario: Personal filter

- **WHEN** a viewer filters a private dashboard view
- **THEN** the shared report, worksheet readers, saved workbook and other viewers remain unchanged

### Requirement: Consistent output

The dashboard SHALL publish linked values together or mark the group stale.

#### Scenario: Reordered updates

- **WHEN** a superseded result arrives after a newer filter result
- **THEN** all visible linked widgets retain the newer values

### Requirement: Detail access

The dashboard SHALL limit data, accessible labels and exports to authorized content.

#### Scenario: Revocation

- **WHEN** a viewer loses access to a source
- **THEN** the client clears affected values and cancels outstanding requests

### Requirement: Native selector preservation

The editor SHALL preserve unsupported selector extensions, associated relationships and drawing fallbacks. It SHALL require committed evidence before changing any linked binding.

#### Scenario: Unknown date selector

- **WHEN** a table resize could invalidate a date selector with unverified bindings
- **THEN** the editor refuses the resize and preserves the selector and its fallback
