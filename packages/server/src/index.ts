/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The server side of XLSX Editor. It runs on Node.js only.
 *
 * This entry is the package boundary. It exports nothing yet. It does not open, edit, or
 * calculate a workbook. The export map refuses resolution for a browser or a browser worker, so
 * a browser build that imports this package fails. `@xlsx-editor.dev/core` is a peer, so the
 * server, the adapters, and `@xlsx-editor.dev/editor-api` share one copy of the engine.
 *
 * @packageDocumentation
 */
export {};
