// Connected watches on the client side (server task 5.1, opt-in): the typed messages of the host's
// audit endpoint, their checks, and the client of one authorized audit page.

export { createWatchClient, MAX_WATCHES, type WatchClient } from './client.ts';
export { watchHostMessage } from './validate.ts';
export type * from './types.ts';
