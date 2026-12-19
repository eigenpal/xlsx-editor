// The release rules of the route checks: every owner that a step creates is released, in order,
// whatever fails before or during the release, and a failed release fails the step. A release
// error never hides the error of the work, and the work's error never hides a release error.
// The runner (`run.ts`) and the page server (`server.ts`) use these helpers; `release.test.ts`
// checks them with fake owners, with no browser and no port.

/** One release of one owner. */
export type Release = () => unknown;

/** Runs every release in order. Returns the errors of the releases that failed. */
export async function releaseAll(releases: readonly Release[]): Promise<unknown[]> {
  const errors: unknown[] = [];
  for (const release of releases) {
    try {
      await release();
    } catch (error) {
      errors.push(error);
    }
  }
  return errors;
}

/** Throws the one error, or an `AggregateError` of several. Does nothing for none. */
function throwAll(errors: readonly unknown[], message: string): void {
  if (errors.length === 1) throw errors[0];
  if (errors.length > 1) throw new AggregateError(errors, message);
}

/**
 * Runs `work`, then every release that `releases()` names at that time, also when `work`
 * failed. Rejects with the work's error and each release error together.
 */
export async function withRelease<T>(
  work: () => Promise<T>,
  releases: () => readonly Release[]
): Promise<T> {
  let value: T | undefined;
  const errors: unknown[] = [];
  try {
    value = await work();
  } catch (error) {
    errors.push(error);
  }
  errors.push(...(await releaseAll(releases())));
  throwAll(errors, 'the work or a release failed');
  return value as T;
}

/** An owner that listens and closes, as a page server does. */
export interface Listener {
  listen(): Promise<unknown>;
  close(): Promise<unknown>;
}

/** Starts `server`. When the listen fails, closes it before the rejection. */
export async function listenOrClose<S extends Listener>(server: S): Promise<S> {
  try {
    await server.listen();
    return server;
  } catch (error) {
    const errors = [error, ...(await releaseAll([() => server.close()]))];
    throwAll(errors, 'the server did not listen, and its close failed');
    throw error;
  }
}

/** Waits for every task to settle. Then returns every value, or rejects with every error. */
export async function settleAll<T>(tasks: readonly Promise<T>[]): Promise<T[]> {
  const settled = await Promise.allSettled(tasks);
  const errors = settled.flatMap((s) => (s.status === 'rejected' ? [s.reason] : []));
  throwAll(errors, 'more than one task failed');
  return settled.map((s) => (s as PromiseFulfilledResult<T>).value);
}
