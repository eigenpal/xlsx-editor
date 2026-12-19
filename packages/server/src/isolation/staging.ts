/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Scoped staging of the pinned files (server-workbook-calculation, design section 6: "Grant only
 * scoped file handles").
 *
 * The executor reads each pinned file once, checks its SHA-256 and writes the checked bytes to a
 * directory that it creates for its namespace. The worker mounts that copy read-only, so a later
 * change of the original path cannot reach a worker. The executor removes only the entries that
 * it created.
 */
import { createHash } from 'node:crypto';
import { constants } from 'node:fs';
import { chmod, lstat, mkdir, open, readdir, rmdir, unlink } from 'node:fs/promises';

/** File access for staging. A test supplies a fake. No method throws. */
export interface StagingFiles {
  /** Read a regular file without following a final symbolic link. `null` on failure or above the cap. */
  readPinned(path: string, maxBytes: number): Promise<Uint8Array | null>;
  /** Create a new directory. Fails when it exists. */
  makeDir(path: string, mode: number): Promise<boolean>;
  /** Create a new file with the bytes. Fails when it exists. */
  writeNew(path: string, bytes: Uint8Array, mode: number): Promise<boolean>;
  setMode(path: string, mode: number): Promise<boolean>;
  exists(path: string): Promise<boolean>;
  /** Names in a directory, or `null`. */
  list(path: string): Promise<readonly string[] | null>;
  removeFile(path: string): Promise<boolean>;
  removeDir(path: string): Promise<boolean>;
}

export function sha256Hex(bytes: Uint8Array): string {
  return createHash('sha256').update(bytes).digest('hex');
}

/** The staged layout of one namespace below the state directory. */
export interface StagedLayout {
  readonly root: string;
  readonly client: string;
  readonly bundle: string;
  readonly gate: string;
  readonly payload: string;
  readonly seccomp: string;
}

export function stagedLayout(stateDir: string, namespace: string): StagedLayout {
  const root = `${stateDir}/${namespace}`;
  return {
    root,
    client: `${root}/client`,
    bundle: `${root}/bundle`,
    gate: `${root}/bundle/gate.mjs`,
    payload: `${root}/bundle/payload.mjs`,
    seccomp: `${root}/seccomp.json`,
  };
}

/** Write the checked bytes. The bundle directory ends read-only and readable by the worker user. */
export async function stage(
  files: StagingFiles,
  layout: StagedLayout,
  bytes: { gate: Uint8Array; payload: Uint8Array; seccomp: Uint8Array }
): Promise<boolean> {
  return (
    (await files.makeDir(layout.root, 0o700)) &&
    (await files.makeDir(layout.client, 0o700)) &&
    (await files.makeDir(layout.bundle, 0o700)) &&
    (await files.writeNew(layout.gate, bytes.gate, 0o444)) &&
    (await files.writeNew(layout.payload, bytes.payload, 0o444)) &&
    (await files.writeNew(layout.seccomp, bytes.seccomp, 0o400)) &&
    (await files.setMode(layout.bundle, 0o555)) &&
    (await files.setMode(layout.root, 0o711))
  );
}

/**
 * Remove a staged layout. Only the known entries are removed. A directory that holds anything
 * else is left in place and the call returns false.
 */
export async function unstage(files: StagingFiles, layout: StagedLayout): Promise<boolean> {
  if (!(await files.exists(layout.root))) return true;
  await files.setMode(layout.root, 0o700);
  if (await files.exists(layout.bundle)) {
    await files.setMode(layout.bundle, 0o700);
    for (const f of [layout.gate, layout.payload])
      if (await files.exists(f)) await files.removeFile(f);
    if (!(await files.removeDir(layout.bundle))) return false;
  }
  if (await files.exists(layout.seccomp)) await files.removeFile(layout.seccomp);
  if (await files.exists(layout.client)) {
    const entries = await files.list(layout.client);
    if (entries === null || entries.length > 0 || !(await files.removeDir(layout.client)))
      return false;
  }
  return files.removeDir(layout.root);
}

/** `StagingFiles` over the real file system. */
export function createNodeStagingFiles(): StagingFiles {
  return {
    async readPinned(path, maxBytes) {
      let handle;
      try {
        handle = await open(path, constants.O_RDONLY | constants.O_NOFOLLOW);
      } catch {
        return null;
      }
      try {
        const st = await handle.stat();
        if (!st.isFile() || st.size > maxBytes) return null;
        const buf = Buffer.alloc(maxBytes + 1);
        let used = 0;
        while (used < buf.length) {
          const { bytesRead } = await handle.read(buf, used, buf.length - used, null);
          if (bytesRead === 0) break;
          used += bytesRead;
        }
        return used > maxBytes ? null : new Uint8Array(buf.subarray(0, used));
      } catch {
        return null;
      } finally {
        await handle.close().catch(() => undefined);
      }
    },
    async makeDir(path, mode) {
      try {
        await mkdir(path, { mode });
        return true;
      } catch {
        return false;
      }
    },
    async writeNew(path, bytes, mode) {
      let handle;
      try {
        handle = await open(
          path,
          constants.O_WRONLY | constants.O_CREAT | constants.O_EXCL | constants.O_NOFOLLOW,
          0o600
        );
      } catch {
        return false;
      }
      try {
        await handle.writeFile(bytes);
        await handle.chmod(mode);
        return true;
      } catch {
        return false;
      } finally {
        await handle.close().catch(() => undefined);
      }
    },
    async setMode(path, mode) {
      try {
        if ((await lstat(path)).isSymbolicLink()) return false;
        await chmod(path, mode);
        return true;
      } catch {
        return false;
      }
    },
    async exists(path) {
      try {
        await lstat(path);
        return true;
      } catch {
        return false;
      }
    },
    async list(path) {
      try {
        return await readdir(path);
      } catch {
        return null;
      }
    },
    async removeFile(path) {
      try {
        await unlink(path);
        return true;
      } catch {
        return false;
      }
    },
    async removeDir(path) {
      try {
        await rmdir(path);
        return true;
      } catch {
        return false;
      }
    },
  };
}
