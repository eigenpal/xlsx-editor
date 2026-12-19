## Inputs and permissions

ECMA-376 Part 1, 18.12.2 defines `x:queryTable` (`CT_QueryTable`). Part 1, 18.13.1 defines `x:connection` (`CT_Connection`). Preserve those parts, credentials references, refresh preferences and unknown expressions without running them. Never take network destinations, credentials or executable plans from workbook data. Use host-selected input snapshots. Require a separate authorized host action to obtain a new version. The calculation worker has no network access. Keep secrets out of the workbook, job messages, diagnostics and logs.

## Preparation steps

1. Accept an explicitly selected worksheet range, table, bounded delimited file, structured record file or authorized snapshot. Detect encoding, delimiters, quoting, headers and line endings. Require confirmation for ambiguous types. Preserve leading zeroes, long identifiers, decimal separators, dates, time zones, missing values and literal text.
2. Profile data with distinct counts, nulls, invalid conversions, ranges and example errors. Show sample size and truncation. Never claim that a preview establishes validity of every row.
3. Represent steps as a typed acyclic plan. Select, reorder, rename, duplicate and remove columns. Trim, normalize, split, merge, replace, fill, deduplicate, filter, sort, cast and derive columns. Support grouped aggregates, reshape between rows and columns, append, inner and outer joins, anti joins and explicit key policies. Record lineage, parameters, source versions, null semantics, errors and schema expectations at every step.
4. Type-check expressions against the safe evaluator. Block host code, external calls and unapproved custom transformations. Estimate input bytes, key cardinality, join output, sort storage and work. Enforce limits during execution too. Stream projections. Partition large joins and groupings under the server disk budget. Stop before unbounded expansion.
5. Present a bounded difference preview. Bind approval to the plan digest, input versions, output target and edit revision. Reject changed schemas, ambiguous column mappings, missing keys and occupied destinations unless the user resolves them.
6. Apply accepted output as one typed edit. Replace only owned cells. Keep unaffected formulas, table identities and user columns. Schedule calculation according to the workbook mode. Keep pending readers stale in manual mode. Invalidate dependent reports and charts. Undo restores the previous output and bindings. Record accepted normalized outputs for recovery without fetching the source again.
7. For repeat use, store the approved plan in host metadata keyed by workbook identity. Never write an invented file dialect. Preserve unsupported native queries. Export values separately with formula injection protection. Keep the last successful result on cancellation or partial failure. Show the data version and reason.

## Local checks

Join keys [1, 2, 2] with [2, 2, 3]. Expect four matching pairs in the inner join. Test blank keys, quoted line breaks, mixed date formats, invalid numbers and text beginning with formula operators. Repeat the same plan and verify equal results and stable ordering. Change a column name before approval and require refusal. Exercise an oversized many-to-many join, disk exhaustion, a cancelled load and revoked access during delivery. Verify no network requests on open, safe delimited output, one undo step and unchanged unrelated parts.

## History

A preview or background computation is a derived job. It never mutates the live workbook. Every accepted materialization into editable cells, including a repeat import, is one undoable typed edit. A changed plan or input version requires a fresh preview and approval. Core owns one-time delimited input, safe export, splitting and duplicate removal.

Mark imported cells as editable. Track prior output only to detect replacements and destination overlap. A repeat import must highlight user changes since the last accepted import. Require approval before overwriting them. Never apply a new result over an intervening edit without a fresh preview.

## Shared professional input case

Use one typed parser for [both workflows](../workbook-pro-modules/professional-workflows.md). Keep source text beside the conversion rule and the normalized value. With explicit source conventions, normalize `(15.00)` and `15.00-` to negative 15. Use separate column policies for `15,50` and `15.50`. Both represent 15.50 in their declared conventions. Refuse ambiguous `1,234` without a convention. Preserve `000123` and `123` as distinct identifiers. Convert 5 feet and 6½ inches to 66.5 inches. Resolve declared `m²` and `m2` aliases to the same area unit. Reject undeclared or incompatible units. Never substitute zero for a parse failure.

Repeat period and holiday cases with both date systems. Use ECMA-376 Part 1, 18.2.28, `x:workbookPr` (`CT_WorkbookPr`) and 18.17.4.1 for date conversion. The same calendar dates must yield the same outcomes despite different serial values.
