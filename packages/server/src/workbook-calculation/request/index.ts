/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The connected calculation request path (server task 3.4). Internal to the server. These modules
 * validate, plan, encode and identify a request. They connect to nothing: the facade, the
 * supervisor and the worker handler call them at the hook points below.
 *
 * Hook points, in the order of one request:
 * 1. Facade (`workbook-access`, next to `saves.ts`): `validateCalculationRequest(input, limits)`
 *    before any grant decision; a refusal is `invalid-request` at admission (`too-many-areas` is
 *    `limit-exceeded`). Then the facade pre-checks as a save does: `request.revision` must be the
 *    revision that the facade delivered last (`stale-revision`), and one session runs one save or
 *    calculation at a time (`busy`). The grant needs `workbook.calculate` and `workbook.read`; a
 *    `save` job is part of a calculate-and-save, which already admits `CALCULATE_SAVE_OPERATIONS`.
 * 2. Supervisor (`supervisor/command-plan.ts`, a plan like `savePlan`): the body is
 *    `encodeCalculationCommand({ request, writerToken, generation })`, at most
 *    `CALCULATION_COMMAND_MAX_BYTES`; like a save, it counts as request metadata, because
 *    admission requires a calculation to declare no body. `calculationIdentity(content)` gives
 *    the admission `content` (`contentDigest`, 64 characters, below `MAX_CONTENT_CHARS`) and the
 *    coalescing key. Admission joins requests of one numeric `scope` only, so the supervisor
 *    must give one scope number to each coalescing key of a session (for example a bounded map
 *    from key to a number above the fixed `SCOPE` codes), never one number to every
 *    calculation: requests with other targets, another job or another mode would join one run.
 *    `revision` is `request.revision`. Admission already refuses an older revision than the
 *    pending or running run (`stale-revision`) and moves a pending run to the newest revision.
 * 3. Worker (the writer handler of a new `calculate` command kind): `decodeCalculationCommand`
 *    refuses any non-canonical body. The handler compares the generation and the writer token
 *    with its session (`lease-lost`), compares the revision with the session revision, reads the
 *    settings of `x:calcPr` (ECMA-376 Part 1, 18.2.2) at that revision, and calls
 *    `resolveCalculationPlan(request, settings, approvals)`. A coalesced run plans the request
 *    of its key at the run revision: every contributor gets the same plan or the same refusal
 *    (a `mode-changed` refusal after a committed mode change sends each caller back to read).
 *    `approvals` comes from the host configuration, never from a request: automatic work stays
 *    refused until server task 6.4 passes.
 *
 * Old views. A run publishes a new result generation for its revision (design section 2, steps 5
 * and 6). A view query and its cursor carry the generation and the revision (`ViewQuery`,
 * `ViewCursor` of `workbook/protocol.ts`; today every generation is `NO_GENERATION`). After a
 * publication the worker must refuse a query or a cursor of an older generation, and the reader
 * discards its partial pages and reads again at the new one: pages of two results never combine.
 * A coalesced caller gets the revision of the run in the reply, which can be newer than the one it
 * asked for; the host binds its later reads to that revision. Excluded readers (data tables in
 * `autoNoTable`, dirty readers outside a scoped request) keep their stale flag in the new
 * generation: a scoped run never labels them current.
 */
export * from './types';
export * from './validate';
export * from './plan';
