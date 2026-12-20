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
    --seccomp "$PROFILE" --seccomp-sha256 "$PROFILE_SHA256" --payload "$payload" || exit 1
done
```

The checks cover the worker limits, message delivery, cancellation and cleanup. A deferred run gives no evidence. See [the resource profile](../../openspec/changes/server-workbook-calculation/design.md#6-resource-limits-and-failure-containment) for the limits.

## Install

The package is private: it is not published to npm. Import it from a workspace of this repository, after you build the packages with `bun run build:packages`.

`@xlsx-editor.dev/core` is a peer dependency. The server, the adapters, and `@xlsx-editor.dev/editor-api` share one copy of the engine.

## Browser builds

The export map refuses the `browser` condition and each runtime without the `node` condition. A browser or browser worker build that imports this package, directly or through a lazy import, fails to resolve it. `bun run check:server-boundaries` builds the browser demos of both adapters and refuses a module or a reference of this package in their initial and deferred chunks.

## Worker checks

Run `bun run test:server-limits` to test the supervisor with synthetic jobs and deliberate failures. This command reports live evidence as absent. It starts no workers. Use the [isolated checks](../../scripts/server-limits/README.md) to verify worker limits, recovery and cleanup on a supported host.

## License

This package uses the EigenPal Pro License. See [LICENSE.md](LICENSE.md). Evaluation is permitted. Production use requires a commercial agreement. Contact [licensing@eigenpal.com](mailto:licensing@eigenpal.com).
