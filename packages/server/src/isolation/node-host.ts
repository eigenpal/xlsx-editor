/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Node.js implementations of `HostRunner` and `CgroupFs` (server-workbook-calculation, design
 * section 6). Tools start through `execFile` and `spawn` with an argument array: no shell, a
 * fixed environment, a timeout, a kill signal and an output cap.
 */
import { execFile, spawn } from 'node:child_process';
import { constants as fsConstants } from 'node:fs';
import { open, stat } from 'node:fs/promises';
import type { CgroupFs, ReadOutcome } from './cgroup';
import type { LinuxExecutorConfig } from './config';
import {
  type AttachedWorker,
  type HostOp,
  type HostOutput,
  type HostRunner,
  hostCommand,
  toolEnvironment,
  toolPath,
} from './host';
import { CONTAINER_ID_PATTERN } from './naming';
import type { Clock, Scheduler } from './watchdog';

export function createNodeHostRunner(config: LinuxExecutorConfig): HostRunner {
  return {
    run(op: HostOp): Promise<HostOutput> {
      let command;
      try {
        command = hostCommand(op);
      } catch {
        return Promise.resolve({ ok: false, failure: 'refused' });
      }
      return new Promise((resolve) => {
        try {
          execFile(
            toolPath(command.tool, config),
            [...command.args],
            {
              env: { ...toolEnvironment(command.tool, config) },
              timeout: command.timeoutMs,
              killSignal: 'SIGKILL',
              maxBuffer: command.maxOutputBytes,
              encoding: 'utf8',
              shell: false,
              windowsHide: true,
            },
            (error, stdout) => {
              if (!error) return resolve({ ok: true, stdout: String(stdout) });
              const e = error as NodeJS.ErrnoException & { killed?: boolean; code?: unknown };
              if (e.code === 'ERR_CHILD_PROCESS_STDIO_MAXBUFFER')
                return resolve({ ok: false, failure: 'output-too-large' });
              if (e.killed) return resolve({ ok: false, failure: 'timeout' });
              if (typeof e.code === 'string') return resolve({ ok: false, failure: 'spawn' });
              resolve({ ok: false, failure: 'exit' });
            }
          );
        } catch {
          resolve({ ok: false, failure: 'spawn' });
        }
      });
    },

    attach(containerId: string): AttachedWorker | null {
      if (!CONTAINER_ID_PATTERN.test(containerId)) return null;
      let child;
      try {
        child = spawn(
          toolPath('container', config),
          ['container', 'start', '--attach', '--interactive', containerId],
          {
            env: { ...toolEnvironment('container', config) },
            stdio: ['pipe', 'pipe', 'pipe'],
            shell: false,
            windowsHide: true,
          }
        );
      } catch {
        return null;
      }
      let inputOpen = true;
      let exited = false;
      const exitListeners: (() => void)[] = [];
      const finish = (): void => {
        if (exited) return;
        exited = true;
        inputOpen = false;
        for (const l of exitListeners.splice(0)) l();
      };
      child.once('exit', finish);
      child.once('error', finish);
      child.stdin.on('error', () => {
        inputOpen = false;
      });
      return {
        write(data: string | Uint8Array, done?: () => void): boolean {
          if (!inputOpen) return false;
          return child.stdin.write(
            data,
            done ? (e?: Error | null) => (e ? undefined : done()) : undefined
          );
        },
        get closed(): boolean {
          return !inputOpen;
        },
        onDrain(listener) {
          child.stdin.on('drain', listener);
        },
        endInput(): void {
          if (!inputOpen) return;
          inputOpen = false;
          child.stdin.end();
        },
        onStdout(listener) {
          child.stdout.on('data', (chunk: Buffer) => listener(chunk));
        },
        onStderr(listener) {
          child.stderr.on('data', (chunk: Buffer) => listener(chunk));
        },
        onExit(listener) {
          if (exited) listener();
          else exitListeners.push(listener);
        },
        stopClient(): void {
          if (!exited) child.kill('SIGKILL');
        },
      };
    },
  };
}

/** `CgroupFs` over the real file system. Reads stop at the cap; content beyond it is refused. */
export function createNodeCgroupFs(): CgroupFs {
  return {
    async read(path: string, maxBytes: number): Promise<ReadOutcome> {
      let handle;
      try {
        handle = await open(path, 'r');
      } catch (e) {
        return (e as NodeJS.ErrnoException).code === 'ENOENT'
          ? { kind: 'missing' }
          : { kind: 'error' };
      }
      try {
        const buf = Buffer.alloc(maxBytes + 1);
        let used = 0;
        while (used < buf.length) {
          const { bytesRead } = await handle.read(buf, used, buf.length - used, null);
          if (bytesRead === 0) break;
          used += bytesRead;
        }
        if (used > maxBytes) return { kind: 'too-large' };
        return { kind: 'text', text: buf.subarray(0, used).toString('utf8') };
      } catch (e) {
        return (e as NodeJS.ErrnoException).code === 'ENOENT' ||
          (e as NodeJS.ErrnoException).code === 'ENODEV'
          ? { kind: 'missing' }
          : { kind: 'error' };
      } finally {
        await handle.close().catch(() => undefined);
      }
    },
    /**
     * Write-only open: `cgroup.kill` is write-only (mode 0200), so a read-write open fails. No
     * create and no truncate, and a final symbolic link is refused.
     */
    async write(path: string, text: string): Promise<boolean> {
      let handle;
      try {
        handle = await open(path, fsConstants.O_WRONLY | fsConstants.O_NOFOLLOW);
      } catch {
        return false;
      }
      try {
        await handle.writeFile(text);
        return true;
      } catch {
        return false;
      } finally {
        await handle.close().catch(() => undefined);
      }
    },
    async exists(path: string): Promise<boolean> {
      try {
        await stat(path);
        return true;
      } catch {
        return false;
      }
    },
  };
}

/** Monotonic milliseconds of the process. */
export const nodeClock: Clock = { now: () => performance.now() };

/** Timers of the process. */
export const nodeScheduler: Scheduler = {
  after(ms, fn) {
    const t = setTimeout(fn, ms);
    return { cancel: () => clearTimeout(t) };
  },
};
