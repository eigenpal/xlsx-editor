// The interactive example is independent of every release study. It never
// contributes to automatic calculation eligibility.
export const CASE_IDS = ['connected-manual'] as const;
export const SCHEMA = 'server-connected-session/1';
export const UI_PORT = 5348;
export const API_PORT = 5349;
export const ORIGIN = 'http://127.0.0.1:' + UI_PORT;
export const BASE = 'http://127.0.0.1:' + API_PORT;
export const SESSION_MS = 600_000;
