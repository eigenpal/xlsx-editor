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

The package holds the package boundary only. Its entry exports nothing yet. It does not open, edit, or calculate a workbook. The browser packages show the value that the file stores, with or without this package.

## Install

The package is private: it is not published to npm. Import it from a workspace of this repository, after you build the packages with `bun run build:packages`.

`@xlsx-editor.dev/core` is a peer dependency. The server, the adapters, and `@xlsx-editor.dev/editor-api` share one copy of the engine.

## Browser builds

The export map refuses the `browser` condition and each runtime without the `node` condition. A browser or browser worker build that imports this package, directly or through a lazy import, fails to resolve it. `bun run check:server-boundaries` builds the browser demos of both adapters and refuses a module or a reference of this package in their initial and deferred chunks.

## License

This package uses the EigenPal Pro License. See [LICENSE.md](LICENSE.md). Evaluation is permitted. Production use requires a commercial agreement. Contact [licensing@eigenpal.com](mailto:licensing@eigenpal.com).
