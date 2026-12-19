// Types for browser-graph.mjs, for the TypeScript tests.
export interface GraphModule {
  isEntry: boolean;
  imported: string[];
  dynamic: string[];
}
export interface GraphChunk {
  fileName: string;
  code: string;
  isEntry: boolean;
  imports: string[];
  dynamicImports: string[];
}
export interface BrowserBuild {
  kind: 'main' | 'worker';
  modules: Map<string, GraphModule>;
  chunks: GraphChunk[];
  assets: { fileName: string; source: string }[];
}
export type Reach = 'initial' | 'deferred';
export interface BrowserBuildReport {
  kind: 'main' | 'worker';
  modules: { id: string; reach: Reach; chain: string[] }[];
  references: { file: string; reach: Reach | 'asset' }[];
  instances: Map<string, string[]>;
  duplicates: { package: string; file: string; ids: string[] }[];
  initialBytes: number;
  deferredBytes: number;
  chunks: number;
  deferredChunks: number;
}
export interface PackageLocation {
  name: string;
  root: string;
}
export interface BrowserBuildRules {
  forbiddenModule?: (id: string) => boolean;
  forbiddenPackages?: string[];
  canonical?: (path: string) => string;
  forbiddenReference?: RegExp;
  instancesOf?: string[];
  packageOf?: (path: string, cache: Map<string, PackageLocation | null>) => PackageLocation | null;
}

export function browserGraphRecorder(): {
  main: object;
  worker: () => object[];
  builds: BrowserBuild[];
};
export function modulePath(id: string): string;
export function suppliesData(id: string): boolean;
export function moduleReach(modules: Map<string, GraphModule>): {
  reach: Map<string, Reach>;
  chainTo: (id: string) => string[];
};
export function chunkReach(chunks: GraphChunk[]): (fileName: string) => Reach;
export function packageOfPath(
  path: string,
  cache?: Map<string, PackageLocation | null>
): PackageLocation | null;
export function analyzeBrowserBuild(
  build: BrowserBuild,
  rules?: BrowserBuildRules
): BrowserBuildReport;
