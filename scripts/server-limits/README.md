# Server failure harness

This folder holds the local harness for server-workbook-calculation task 1.4. The harness checks memory containment, CPU termination, cancellation, queue refusal, service to a second session, cleanup, refusal without isolation and worker capacity.

## Parts

| Module | What it does |
| --- | --- |
| `profile.ts` | The pinned acceptance profile, with `PROFILE_ID` and `profileSha256()` |
| `cases.ts` | `CASE_IDS`, the owner of each case and the checks of each case |
| `producer.ts` | `runLimitsProducer`: the live queue, capacity, refusal and cleanup cases |
| `node-deps.ts` | `createNodeProducerDeps`: the real host of the producer, for the study entry |
| `part.ts` | `buildPart`, `resultRows` and `mergeParts` for evidence parts |
| `case-check.ts` | The checks of each case, pin, preflight and diagnostic summary. A study entry can bundle it |
| `merge.ts` | The command that joins a study and its launcher report, or parts, into one evidence file |
| `evidence.ts` | The fail-closed check of the full evidence file, with the task 1.3 probe reports |
| `synthetic.ts` | In-process scenarios with negative controls. They never count as live evidence |
| `run.ts` | The local orchestrator |

## Live producer

The study entry of the envelope runner calls the producer inside `<ns>-sup.scope`:

```ts
const deps = createNodeProducerDeps({ executor, storePath, commit });
const result = await runLimitsProducer(deps.value);
const part = buildPart(result, { profile, pins }); // copied from the study configuration
const rows = resultRows(part, requestedCases);
```

Each case opens its own executor and store, and closes both. The producer reads every value: sinks, events and counters of the supervisor, executor counters, cgroup files read from outside the worker groups, the bytes that the transport pulled from each body, and the SHA-256 of each pinned file. `buildPart` sets each outcome from the same checks as the evidence check.

The capsule payload must keep the synthetic behavior: revisions 1 and 5 return at once, revision 2 waits until it is cancelled, and checkpoint and restore work.

## Run the isolated checks

Run `bun run test:server-limits` for the synthetic checks without a worker. The result includes `accepted: false` until a live run supplies the evidence.

For live checks use a clean checkout on a quiet host with delegated cgroup v2 controllers. The host needs a rootless container runtime, a user service manager and Node.js 24. The [host prerequisites](../server-isolation/live-probe.ts) list the tools and the socket. Supply a reviewed system call profile and its expected SHA-256 digest. Do not take the expected digest from an unverified input file.

```sh
bun scripts/server-limits/qualify.ts \
  --seccomp "$WORKER_PROFILE" --seccomp-sha256 "$WORKER_PROFILE_SHA256" \
  --profile-sha256 6f2897e4c63f2e32e4fe9e83e0dc5446fc6dd8016161cf01cad66fdf77128141
```

This command takes the user study lock. It runs the three isolation probes and the nine failure cases. Each launch checks its resource limits. All four launches must use the same commit, runtime, image and system call profile. The runner also checks each probe against its own bundle digests. It holds one additional image tag during the run, then verifies removal before the study can pass.

The final record must show `accepted: true`, `pass: true` and no live gaps. Exit code 3 means the host is busy or its prerequisites are unavailable. A deferred run proves nothing. The launcher keeps the reports and the merged evidence under `local/triage/server-isolation/`. Use the following commands to check saved evidence separately on the same clean revision.

## Modes

```sh
bun scripts/server-limits/run.ts --mode pure
bun scripts/server-limits/merge.ts --study <evidence.json> --report <report.json> --out <evidence>
bun scripts/server-limits/merge.ts --part <part> --reap <launcher reap> [--part <part> --reap <launcher reap>] --out <evidence>
bun scripts/server-limits/run.ts --mode accept --evidence <evidence> \
  --probe-report <test report.json> --probe-report <echo report.json> \
  --probe-report <synthetic report.json>
```

- `pure` runs the synthetic scenarios and their negative controls in process. It never claims acceptance.
- `merge.ts --study` takes the evidence file of one limits study and the `report.json` of the launcher for that run. It refuses unless the header names the current profile and well formed pins, the two parts are one of each owner with the same profile and pins, and the report shows the `limits` kind in a fresh namespace, every study guard true (the six host guards and `idle`), the same profile and all six pins, both envelope groups verified, a zero supervisor exit, exactly the nine cases in order and all passed, the evidence read, the store removed, no unexpected output, no error, and a clean reap of the namespace and of exactly its `u` sibling. The full launcher reap then goes to the part merge, which checks it again. Every merged case must then pass its own checks.
- `merge.ts --part` checks each reap file in every field, never `clean` alone, and its sibling reaps when it names them. It refuses the whole merge on any gap: an unreadable part or reap report, an unknown or repeated owner, a case of another owner, different pins, a pin that does not match its reading, an unclean reap or a bad preflight.
- `accept` checks the merged evidence and the three probe reports of task 1.3. It passes only with zero gaps. The evidence must name the current commit, and tracked files must not differ from that commit.

`merge.ts` never overwrites its output, and writes nothing when it refuses. The exit code is 0 for a pass, 1 for a gap or a failure and 2 for a usage error.

## Evidence

A part is a partial `server-limits-evidence/1` document with an `owner`, the profile and pins of the study configuration, `pinCheck`, `supervisorReap`, an optional `preflight` and the cases of its owner. The merged file adds `runs`, one for each owner, with both reaps and any lowered preflight.

The top-level preflight comes from the limits producer and must equal the design profile. The failure producer runs workers with a lower hard memory limit, from 64 MiB to 1 GiB, and must give its own preflight. Each of its rows also records the steps of its run and the limits of each worker group, read from outside. The steps must be exactly the steps of the producer for that case, in order, and every step must pass. Every reading must equal the worker limits of that preflight exactly. There is one reading for each worker group that the producer checks: exactly two for the second session, and exactly one for each other case. A second reading is a gap. No worker memory peak of this producer may exceed its lowered limit. The memory case's own limit reading must name the same memory limit.

A missing, skipped, repeated or unknown case is a gap. A missing probe report, or a probe report with another commit, system call profile, image or Node.js version, is a gap. The check computes each probe verdict again from its rows. The launcher fields of the report must also agree with a pass:

- a fresh namespace, and every host guard true;
- no error, and the results read;
- a passing check that matches the rows;
- the store removed, and a zero supervisor exit;
- all six pins well formed;
- a reap with every clean field, not `clean` alone. The recorded `outcome` never replaces the checks. A memory case needs an increase of the outside `oom_kill` count. Diagnostic completeness is a separate gap and never decides containment.

A diagnostic summary is complete only when it passed, is complete and declassified, both projections are complete, nothing was lost, refused, dropped, interrupted or unavailable, every traced operation is counted, has an elapsed record and ran on a worker, and the trace, the export and the worker memory peak are present and inside their bounds. Each case also measures the fixed operations of its producer on the worker clock. A checkpoint and a restore are worker operations too. Every producer except memory runs no other worker operation. Its count is exact, and one more is a gap. No idle checkpoint can add one. The residency sweep evicts only a session idle for five minutes, and these producers wait far less. The memory case lowers that idle period so that its first checkpoint runs. A slow outside reading can let a second one run, so its count is a minimum:

| Case | Measured operations |
| --- | --- |
| memory | at least 7: the change, its idle checkpoint, the restore, the check after it, the restore of the recovery, the check after it, the next edit |
| cpu | exactly 2: the held edit with the unread reply, and the recovered edit |
| cancel-ack | exactly 2: the cancelled operation and the next edit |
| cancel-timeout | exactly 0: its only operation is the interrupted one |
| second-session | exactly 2: the warm edit and the edit during the failure |
| queue | exactly 10: each accepted edit of the batch, the held upload and the next edit |
| capacity | exactly 8: two stalled calculations, five eviction checkpoints and the restore |
| cleanup | exactly 2 for each cycle, so 200 for 100 cycles |

The CPU case holds exactly the reply of its held edit unread: `bufferedReplyBytes` must equal `HELD_REPLY_BYTES` (256, `cases.ts`), the fixed edit body of the producer. After the kill, the second open must recover the session (mode `recover`). One edit on it must then complete, with exactly one reply whose bytes equal the sent body. Otherwise the `recover` step fails.

Some case values are exact because the producer fixes them:

- queue: the ninth edit of one turn is refused for the edit batch limit (`edit-batches`). The second calculation is `coalesced` and ends `expired`, or is refused at once (`workbook-pending`) and ends `refused`. Seven edits wait in the queue at the peak. Two calculation requests count at the peak when one joins the other, and one when the second is refused.
- capacity: both residents, both resident workers, both slots and both worker groups are in use at the peak. Five checkpoints are durable, one for each eviction (`CAPACITY_CHECKPOINTS`). The storage peak holds two active and four idle reservations: three quarters of the total storage in the producer limits.

Each measured worker operation has exactly a start and an end record, and an interrupted one only its start. Without work units, the worker records are exactly that count. The trace holds at least the worker, supervisor, residency and elapsed records. A complete summary must have no `interruption` field. For the memory and cancel-timeout cases, the worker may also leave no worker records at all. The summary then names exactly `worker-records-absent`, and every other check still applies. Missing worker clocks never erase the supervisor count: the trace still counts the measured operations of the case and the lost one. That is at least 8 for memory and exactly 1 for cancel-timeout.

A fault case can pass on outside evidence while its trace stays incomplete (diagnostics.md, "Explain invalidation and memory"). The evidence states this explicitly. Each case verdict has a `diagnostics` state: `complete`, `interrupted`, `none` (refusal) or `gap`. Only the memory, CPU, cancel-timeout and second-session cases can be `interrupted`, and only when every condition holds:

- The summary fails and is incomplete, for one reason only. Its only finding is `worker-interrupted`, with exactly one interrupted worker operation. That operation is also the only worker operation without an elapsed time. It names nothing unsupported, and all other summary checks hold.
- The row has an `interruption` record from `describeInterruption(bridgeResult)` (schema `server-limits-interruption/1`). The record shows exactly one finding, none past a cap, one interrupted operation and exactly one started job without worker evidence.
- That job's end cause equals the case's `endCause`, and outside records prove the exit:

  | Case | End cause | Proven exit | Exact outside proof |
  | --- | --- | --- | --- |
  | memory | `memory-limit` | `memory-limit` | `oomKillDelta` ≥ 1, attribution `memory-limit`, reservations released |
  | cpu | `cpu-limit` | `cpu-budget` | outside CPU at or above the budget, budget within the profile, kill `cpu-budget`, reader blocked, held reply bytes equal to `HELD_REPLY_BYTES`, next job completed |
  | cancel-timeout | `terminated`, `lost` | `cancel-timeout` | kill `cancel-timeout`, group gone, reservations released |
  | second-session | `memory-limit` | `memory-limit` | failure and attribution `memory-limit`, `oomKillDelta` ≥ 1, group gone, reservations released, other edit completed |

- The case's own checks still apply in full. A second session that names a memory limit as its failure needs that same outside proof in its case check too.

Only the memory and cancel-timeout cases may leave no worker records (`worker-records-absent`). CPU and second-session runs must show exactly one interrupted job. Their producers stop a worker during that job. A complete trace contradicts that step. Any other incomplete summary is a gap. This includes a lost worker without a proven exit, a second finding, a dropped record and a missing isolation projection.

Study entries import `case-check.ts` or `part.ts`, never `evidence.ts`. `evidence.ts` imports the task 1.3 probe and the bundle builder, which a bundled study cannot load.
