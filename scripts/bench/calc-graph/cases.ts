// The fixed case catalog of the formula benchmark study (workbook-formulas task 7.1, design D6,
// "Target": "Record the timings at normal speed and with a fourfold CPU slowdown").
// Development-only. Each case is one pass with a new executor and one resident worker.
export const CASE_IDS = ['normal', 'slowdown-4x'] as const;
export type CaseId = (typeof CASE_IDS)[number];
