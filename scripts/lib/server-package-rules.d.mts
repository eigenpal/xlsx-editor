// Types for server-package-rules.mjs, for the TypeScript tests.
export interface PackageManifest {
  name: string;
  private?: boolean;
  license?: string;
  type?: string;
  sideEffects?: unknown;
  files?: string[];
  engines?: { node?: string };
  exports?: Record<string, unknown>;
  dependencies?: Record<string, string>;
  optionalDependencies?: Record<string, string>;
  bundleDependencies?: string[] | boolean;
  bundledDependencies?: string[] | boolean;
  peerDependencies?: Record<string, string>;
  devDependencies?: Record<string, string>;
}

export const ROOT_SCOPE_SENTENCE: string;
export const SERVER_REFERENCE: RegExp;
export function proManifestProblems(
  manifest: PackageManifest,
  reference: PackageManifest
): string[];
export function serverExportProblems(manifest: PackageManifest): string[];
export function scopedLicenseProblems(
  text: string,
  referenceText: string,
  directory: string
): string[];
export function rootScopeProblems(rootLicense: string): string[];
export function licenseBanner(headerText: string): string;
export function packedFileProblems(
  name: string,
  files: string[],
  manifest: PackageManifest
): string[];
export function inlinedInputProblems(name: string, metafile: { inputs?: object }): string[];
export function isServerModule(id: string, serverRoot: string): boolean;
export function browserSourceProblems(file: string, content: string): string[];
