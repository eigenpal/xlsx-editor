<p align="center">
  <a href="https://www.xlsx-editor.dev/">
    <picture>
      <source media="(prefers-color-scheme: dark)" srcset="https://raw.githubusercontent.com/eigenpal/xlsx-editor/main/.github/assets/readme-logo-dark.svg" />
      <source media="(prefers-color-scheme: light)" srcset="https://raw.githubusercontent.com/eigenpal/xlsx-editor/main/.github/assets/readme-logo-light.svg" />
      <img src="https://raw.githubusercontent.com/eigenpal/xlsx-editor/main/.github/assets/readme-logo-light.svg" alt="XLSX Editor by EigenPal" width="320" height="90" />
    </picture>
  </a>
</p>

# @xlsx-editor.dev/server

The server side of XLSX Editor. It runs on Node.js only. It uses the EigenPal Pro License. See [License](#license).

## Status

The package entry exports nothing yet. It does not open, edit, or calculate a workbook. The browser packages show the value that the file stores, with or without this package.

## Host access

The host registers documents and sources. A grant names a tenant, a principal, a document, its allowed operations and an expiry time. A connection or external reference in a file cannot grant access.

The server checks the grant again before it publishes or delivers a result. A job keeps the source versions it used. If a source changes, the server refuses publication from the old version. A separate delivery check can still authorize a previous output. It reports whether the inputs remain current.

## Worker checks

The supervisor checks the session owner, queue capacity and resource limits before it accepts a command body. Each active workbook has a separate worker. The supervisor checks limits outside that worker and stops it if cancellation fails. Without verified isolation, the supervisor refuses work.

The following checks use synthetic jobs. Run them from the repository root.

```sh
bun test ./packages/server/src ./scripts/server-isolation
```

The live checks require a Linux host with delegated cgroup v2 controllers and a rootless container runtime. Supply an approved system call profile and its expected SHA-256 digest. The repository does not supply that profile. Run one check at a time.

```sh
for payload in test echo synthetic
do
  bun scripts/server-isolation/live-probe.ts \
    --seccomp "$WORKER_PROFILE" --seccomp-sha256 "$WORKER_PROFILE_SHA256" --payload "$payload" || exit 1
done
```

The checks cover the worker limits, message delivery, cancellation and cleanup. A deferred run gives no evidence. See [the resource profile](../../openspec/changes/server-workbook-calculation/design.md#6-resource-limits-and-failure-containment) for the limits.

## Install

The package is private: it is not published to npm. Import it from a workspace of this repository, after you build the packages with `bun run build:packages`.

`@xlsx-editor.dev/core` is a peer dependency. The server, the adapters, and `@xlsx-editor.dev/editor-api` share one copy of the engine.

## Browser builds

The export map refuses the `browser` condition and each runtime without the `node` condition. A browser or browser worker build that imports this package, directly or through a lazy import, fails to resolve it. `bun run check:server-boundaries` builds the browser demos of both adapters and refuses a module or a reference of this package in their initial and deferred chunks.

## Formula checks

Run `bun run bench:calc-graph --mode work` for small synthetic examples. Each example must finish at its expected work count and stop one unit below that count. This command makes no timing claim.

Use the [isolated checks](../../scripts/server-limits/README.md) to verify limits, recovery and cleanup first. Run the full calibration only in a clean checkout on that host. Supply the same approved profile and digest as for the worker checks.

```sh
CALC_SHA256=$(bun -e "import {profileSha256} from './scripts/bench/calc-graph/profile.ts'; console.log(profileSha256())")
bun scripts/server-isolation/study.ts --kind formula \
  --seccomp "$WORKER_PROFILE" --seccomp-sha256 "$WORKER_PROFILE_SHA256" \
  --profile-sha256 "$CALC_SHA256"
```

Set `RUN` to the output directory from this run. Check both records before using the results.

```sh
bun run bench:calc-graph --mode accept \
  --evidence "$RUN/evidence.json" --report "$RUN/report.json"
```

The study builds three graphs and runs five calculations. Each workload reaches its own limit. The study measures each workload at one CPU and at one quarter of a CPU. Only the normal pass has a 250 ms target. Repeated operations measure the slowdown. Input preparation and answer checks stay outside the measured operation.

## License

This package uses the EigenPal Pro License. See [LICENSE.md](LICENSE.md). Evaluation is permitted. Production use requires a commercial agreement. Contact [licensing@eigenpal.com](mailto:licensing@eigenpal.com).
