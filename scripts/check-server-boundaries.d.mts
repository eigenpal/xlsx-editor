// Types for check-server-boundaries.mjs, for the TypeScript tests.
import type { BrowserBuild, BrowserBuildReport, BrowserBuildRules } from './lib/browser-graph.mjs';

export const ROOT: string;
export function scopeProblems(): string[];
export function sourceProblems(): string[];
export function installedRoot(name: string, fromDir: string): string | null;
export function coreIdentityProblems(): string[];
export function artifactProblems(): string[];
export function recordBrowserBuild(config: Record<string, unknown>): Promise<BrowserBuild[]>;
export function serverRules(): Required<Omit<BrowserBuildRules, 'packageOf' | 'canonical'>>;
export function bundleProblems(label: string, report: BrowserBuildReport): string[];
/** One report per demo build, or the error of a demo that failed to build. */
export type DemoReport =
  | { label: string; report: BrowserBuildReport; error?: undefined }
  | { label: string; report?: undefined; error: string };
export function browserBundleReports(): Promise<DemoReport[]>;
export function writeLazyServerFixture(): string;
export function negativeControlProblems(): Promise<string[]>;
