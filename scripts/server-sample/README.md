# Try server calculation

Use this example to check a quantity edit, a formula result and the saved copy.
The server uses the EigenPal Pro License. Run it only for evaluation.

From the repository root, install the dependencies once and start the sample.

```sh
bun install --frozen-lockfile
bun run demo:calculate
```

Open [the local sample](http://127.0.0.1:5350/calculate/).
The command builds the page and starts the server on the loopback interface.
You do not need containers or a worker profile. Stop it with Ctrl+C.

1. Check that the stored quantity in B2 is 2 and the total in D4 is 31.
2. Choose **4**. This single action requests a new total.
3. The server sets B2 to 4, evaluates the three formulas and saves a new copy.
4. Check that D2 shows 20 and D4 shows 41. Select D4 to inspect `=SUM(D2:D3)` in the formula bar.
5. Select **Download**. Reopen the copy and check the same cells.
6. Select **Stored sheet** to return to the original workbook.

The page uses the [standard editor layout](../../examples/vite/src/) in view mode, so the editing controls are disabled.
Use the File menu to restore the stored sheet or download the calculated copy.
F6 moves the focus between the quantities, the menus, the toolbar, the formula bar, the grid and the footer.
Short windows omit the toolbar. The sheet controls and any message then share one row below the grid.
On a narrow, short screen, a screen reader can still announce selection totals. Enlarge the window to see them.

The grid is read-only. The server accepts seven fixed quantities for one synthetic workbook.
It never accepts files, formulas or cell addresses. The server opens each copy without calculation.
Only the quantity buttons ask it to evaluate formulas. The saved workbook uses manual calculation.

The sample runs in one process. Do not extend it to other input.
Use the [isolated example](../server-connected/README.md) for free entry, undo, and separate worker checks.

Run `bun test ./scripts/server-sample/` to check the input limits, the stored values and the saved results.
Install the [test browser](../../CONTRIBUTING.md#browser-tests) once.
With the sample running, use `bun scripts/server-sample/verify.ts` in another terminal.
This checks keyboard input, the sheet controls, both themes, small screens, canceled requests, retries and a downloaded copy.
