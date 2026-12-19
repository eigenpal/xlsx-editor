// The action inventory: an independent list of the routes that start actions and of the sites
// that read workbook and editor state, with a coverage comparison against executed checks. A
// development check of workbook-action-performance (tasks 1.2, 1.3 and 5.3). It reads source
// text and never runs it. The outer command, watch mode, CI and the staged hook import this file.

export { compareCoverage, subjectsOf, verify, type CoverageInput } from './coverage.ts';
export {
  parseEvidence,
  parseExemptions,
  validDate,
  MAX_EXEMPTIONS,
  MAX_RECORDS,
  type Parsed,
} from './evidence.ts';
export { affectedSubjects, subjectsInPaths, type Impact } from './impact.ts';
export { buildInventory, type BuildOptions, type FactCache } from './inventory.ts';
export { DEFAULT_ROUTE_STATES, type LinkOptions } from './link.ts';
export { DEFAULT_READERS } from './readers.ts';
export { safeDigest, safeId, safePath, safeToken } from './redact.ts';
export {
  analyzedPath,
  DEFAULT_LIMITS,
  memoryTree,
  PATHSPECS,
  revisionTree,
  safeRevision,
  stagedTree,
  workingTree,
  type SourceTree,
  type TreeLimits,
} from './source-tree.ts';
export * from './types.ts';
