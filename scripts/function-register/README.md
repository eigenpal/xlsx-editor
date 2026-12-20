# Function register

Run `bun run check:server-functions` to check the [inventory](../../openspec/changes/server-workbook-calculation/function-register.md) and its evidence. Add `--json` for the status, owner, tested cases and gaps of each reviewed mode. The check runs the cited unit tests. It withholds the report if any proof fails reconciliation.

The server keeps the 17 investigations and two storage helpers separate from the 535 identifiers. Only `verified` counts toward coverage. The register grants no execution rights.

| Status | Meaning |
| --- | --- |
| `planned` | No test has passed for this entry. |
| `partial` | At least one test passed. A signature, mode or case still needs review. |
| `input-required` | An unverified entry needs a snapshot, context or report. |
| `prohibited` | The server must preserve the expression and refuse execution. |
| `verified` | All reviewed signatures and modes have complete evidence. No case failed or skipped. |

## Check input spelling

The same command checks new calls and the reference changes in copied calls. It checks each standard name in two cases. It checks the refusal of unverified extensions, stored helpers and prefixed calls. A change to a reviewed spelling or alias must pass the input check.

These checks use one reference argument to test spelling. Calculation evidence covers argument counts, missing values and results separately. The browser uses only the static syntax in core.

## Add evidence

1. Read the applicable subclause or the committed evidence for an extension.
2. Add the signature in `packages/server/src/function-register/signatures.ts`. Check argument counts and omitted arguments against the written grammar.
3. Record the spelling, aliases, argument kinds, evaluation order, shape, dependencies, volatility and cost bounds. Use `review: null` for an unresolved signature. Give each mode an owner if its task differs from the family task.
4. Test each mode with ordinary, boundary, error, coercion, array or reference and save cases. Check missing inputs for authorized reads. Test both omitted and empty arguments at each optional position. Test refusal and preservation for each prohibited operation.
5. Under `evidence/`, record each case with its exact literal test title, file path and reviewed SHA-256. Use a unique title in the file. The test must run and make an assertion. Unbound evidence counts only toward partial coverage.
6. For a bound case, save the reviewed `signatureKey` as a literal. Do the same for each reviewed exception in `INAPPLICABLE`. Only boundary, error, coercion and array or reference cases permit an exception.
7. Run the check. Review each affected case before changing a digest or a signature key.

## Change the inventory

1. Edit the register table. Run `bun scripts/function-register/build.ts` to list the differences.
2. Review each difference. Regenerate with `--version` and the next number.
3. Append the approved digest to the ledger in `check.ts`. Keep earlier entries intact.
4. Run `bun scripts/function-register/build.ts --check` and `bun run check:server-functions`.
