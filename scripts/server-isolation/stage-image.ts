#!/usr/bin/env bun
// Stage the build context of the worker image (server-workbook-calculation, task 1.3). The image
// holds one executable, the given Node.js 24 binary, at `/opt/node/bin/node`, and the shared
// libraries that the binary loads, copied from this host. It has no shell, no package manager, no
// certificate store and no user database. It runs as user and group 65534. Nothing is fetched:
// the base is `scratch`.
//
//   bun scripts/server-isolation/stage-image.ts <node-binary> <out-dir>
//
// Then build it with the container runtime and pin the printed image ID in the executor
// configuration. The executor checks the image before each run.
import { execFileSync } from 'node:child_process';
import {
  chmodSync,
  copyFileSync,
  existsSync,
  mkdirSync,
  readdirSync,
  realpathSync,
  utimesSync,
  writeFileSync,
} from 'node:fs';
import { dirname, isAbsolute, join, resolve } from 'node:path';

// All probes of one study must pin the same image bytes across separate, clean builds.
// Fix the context mtimes and image creation time independently of the host clock.
export const IMAGE_EPOCH = 946684800;

export const CONTAINERFILE = `FROM scratch
COPY rootfs/ /
USER 65534:65534
WORKDIR /scratch
ENV HOME=/scratch NODE_OPTIONS=
ENTRYPOINT ["/opt/node/bin/node"]
`;

/** Library paths that the dynamic loader resolves for a binary, from `ldd` output. */
export function parseLdd(text: string): string[] {
  const out: string[] = [];
  for (const line of text.split('\n')) {
    const arrow = /=>\s+(\/\S+)\s+\(0x[0-9a-f]+\)/.exec(line);
    const loader = /^\s*(\/\S+)\s+\(0x[0-9a-f]+\)/.exec(line);
    const path = arrow?.[1] ?? loader?.[1];
    if (path && isAbsolute(path) && !path.includes('..')) out.push(path);
  }
  return out;
}

export function stageImage(nodeBinary: string, outDir: string): { files: string[] } {
  if (existsSync(outDir)) throw new Error('The output directory exists. Choose a new one.');
  const node = realpathSync(nodeBinary);
  const version = execFileSync(node, ['--version'], { encoding: 'utf8', env: {} }).trim();
  if (!/^v24\.\d+\.\d+$/.test(version))
    throw new Error('Node.js 24 is required for the worker image');
  const rootfs = join(outDir, 'rootfs');
  mkdirSync(join(rootfs, 'opt/node/bin'), { recursive: true, mode: 0o755 });
  mkdirSync(join(rootfs, 'scratch'), { mode: 0o755 });
  copyFileSync(node, join(rootfs, 'opt/node/bin/node'));
  chmodSync(join(rootfs, 'opt/node/bin/node'), 0o555);
  const files = ['/opt/node/bin/node'];
  const libs = parseLdd(
    execFileSync('ldd', [node], { encoding: 'utf8', env: { PATH: '/usr/bin:/bin' } })
  );
  for (const lib of libs) {
    const target = join(rootfs, lib);
    mkdirSync(dirname(target), { recursive: true, mode: 0o755 });
    copyFileSync(realpathSync(lib), target);
    // The kernel needs execute permission on the program interpreter. Libraries get the same mode.
    chmodSync(target, 0o555);
    files.push(lib);
  }
  // The process umask can remove the search bit that the worker user needs. Set each directory
  // mode explicitly; chmod does not apply the umask.
  const walk = (dir: string): void => {
    chmodSync(dir, 0o755);
    for (const e of readdirSync(dir, { withFileTypes: true })) {
      const entry = join(dir, e.name);
      if (e.isDirectory()) walk(entry);
      else utimesSync(entry, IMAGE_EPOCH, IMAGE_EPOCH);
    }
    utimesSync(dir, IMAGE_EPOCH, IMAGE_EPOCH);
  };
  walk(rootfs);
  writeFileSync(join(outDir, 'Containerfile'), CONTAINERFILE, { mode: 0o644 });
  return { files };
}

if (import.meta.main) {
  const [node, dir] = process.argv.slice(2);
  if (!node || !dir) {
    console.error('usage: bun scripts/server-isolation/stage-image.ts <node-binary> <out-dir>');
    process.exit(2);
  }
  console.log(JSON.stringify(stageImage(node, resolve(dir)), null, 1));
}
