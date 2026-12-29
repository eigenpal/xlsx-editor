# Connected workbook example

This example starts a temporary server and one client on the loopback interface. The writer and calculation worker use the EigenPal Pro License. The example only opens the synthetic Items workbook. It does not accept uploads. It builds the workbook in memory and checks its digest before it starts a session.

Use a clean checkout with every change committed. Install the pinned workspace dependencies and build the packages. The [host checks](../server-isolation/live-probe.ts) require delegated cgroup v2 controllers, a user service manager and a rootless container runtime. Use the runtime version specified by the host checks. Supply the approved system call profile, its expected digest and the expected worker profile digest from the operator. Keep the profiles and approval records outside the browser.

```sh
bun install --frozen-lockfile
bun run build:packages
bun run demo:connected \
  --seccomp "$WORKER_PROFILE" \
  --seccomp-sha256 "$WORKER_PROFILE_SHA256" \
  --profile-sha256 "$CONNECTED_PROFILE_SHA256"
```

Open one of the two printed addresses. The client uses port 5348. The server uses port 5349. The session expires after ten minutes. Select **End session** to stop it earlier. Wait for cleanup before starting another run. If startup fails, check the ports and the host prerequisites.

1. Use the row and column headings to find B2 and D4. Check that D4 shows the stored total of 31. Change B2 from 2 to 4.
2. Wait for confirmation. The previous total disappears. Select **Calculate** twice. Both runs show 41.
3. Enter `=B2*11` in H10000 and `=H10000+1` in D500000. Select **Calculate**.
4. Check that D500000 shows 45. The watched total should still show 41.
5. Clear B2:C2 and calculate. The total becomes 21. Undo and calculate. The total returns to 41.
6. Select **Save copy**. Open the copy separately and verify the edited cells and their results.
7. End the session. Repeat with the other client.

The header shows the total in the number format of D4. The cell and the saved copy keep the full number.
The header uses the cell, row or column format. It ignores conditional number formats.
A number locale change takes effect when the header next updates. The client still supplies the raw value.

A session accepts cell values, formulas, clears, undo and redo. If you resize, insert or delete a row or column from its heading, the editor refuses the command and shows the reason. The workbook does not change.

If the server refuses an edit for its size, the page shows the edit as refused and keeps its input. The session stays online. Enter fewer cells at a time or a shorter text, or dismiss the local copy. If a short entry in one cell or a clear does not fit, the session is full. A refusal makes the total stale. Select **Calculate** again before **Save copy**. The copy holds only the confirmed edits.

This example starts each new session with the original workbook. It has no file picker. To continue with the saved copy, open it in an editor that accepts files.

If the server does not answer, the page shows the edit as unconfirmed. Select **Retry** to check it. You can also select **End session** while the page waits.

The page shows one edit at a time. When another edit is refused or the connection stops, the edit in view stays and the count changes. Select **Next** to see the other edits. When the edit in view leaves the list, the page shows the edit after it, or the last one. **Dismiss** removes only the edit in view. The question names its action and its cells. Select **Cancel** to keep every edit. **Previous** and **Next** keep the keyboard focus at each end of the list. If the page stops the editor for a moment, the focus returns to it, unless you moved the focus first.

The editor does not evaluate formulas when it opens a workbook. A supported formula can depend on an unresolved formula. In that case the example hides the total and warns before an incomplete save. Save the incomplete copy separately. The original workbook can still contain an older stored value.

For the transport and display checks without a live worker, run `bun test ./scripts/server-connected`.

## Measure connected input

Run `bun run bench:connected` for a JSON report from a mounted editor with an in-memory executor. The report separates pending layout, edit confirmation, calculation, transfer, result layout and the next input. The test holds an old page until a later result appears. It checks that the editor discards the old page without changing the displayed value. Layout times do not measure screen presentation. Use the live example to check the displayed results in each adapter.

Run `bun run bench:connected --joined` to add the transport, admission and worker records. The check links each accepted edit to the journal and its confirmation. It matches each result to the revision, calculation and view that requested it. The report uses local numbers for these identities.

Compare action, send, handler and delivery times on the client clock in this in-memory run. Admission and operation records use a separate test clock. Its second calculation holds the worker for 17 ms while another key changes the selection. The admission queue stays empty. Never use these intervals to estimate processor time.

Run `bun test ./scripts/bench/input-connected/` for the queue and disposal checks. Two reads share a worker. The second waits 17 ms for admission while the first runs. Other tests close sessions with pending deliveries and reject an unverified worker cleanup.

Run `bun scripts/bench/input-connected/browser/verify.ts` with the browser test dependencies installed. Add `react` or `vue` to run one adapter. The test builds the connected page with a bridge to the in-memory session. It checks the caret, the pending quantity, the new selection during calculation and the totals 31, 41 and 51. A delayed page with 41 must leave 51 visible. The test also delivers the page after close.

The browser report links each observed frame to its action. Times start at the observer before each input or release. The first matching sample includes delivery to the observer. Sampling can miss intermediate frames. Use the live example to test the separate worker and network.
