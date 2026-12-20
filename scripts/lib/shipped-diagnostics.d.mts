export interface RecorderState {
  readonly file: string;
  readonly recorder: string;
  readonly state: readonly string[];
}
export function packageSources(root: string): string[];
export function topLevelNames(code: string, fileName?: string): Set<string>;
export function recorderState(root: string): RecorderState[];
export function stackCaptures(code: string, fileName?: string): string[];
export function shippedDiagnostics(
  code: string,
  recorders: readonly RecorderState[],
  fileName?: string
): string[];
