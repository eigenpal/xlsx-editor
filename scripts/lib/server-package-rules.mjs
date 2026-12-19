// The rules of `scripts/check-server-boundaries.mjs` that read one manifest, one text, or one
// list, so a unit test can hold each rule without a build. The scope rules compare a private
// EigenPal Pro License package with `packages/editor-api`, the first one, so a later Pro package
// can reuse them with its own directory.

const CORE = '@xlsx-editor.dev/core';
/** The directory phrase of section 1 of `packages/editor-api/LICENSE.md`. */
const REFERENCE_SCOPE = '“packages/editor-api/”';
/** The sentence of the root `LICENSE` scope notice that leaves a Pro package directory out. */
export const ROOT_SCOPE_SENTENCE =
  'A package directory that holds its own LICENSE.md file is licensed under the\nterms in that file, and the Apache License below does not apply to it.';
/** The export conditions of a server entry, in this order. Others would match a browser. */
const SERVER_CONDITIONS = ['browser', 'types', 'node', 'default'];

/**
 * Problems of a private Pro package manifest, against the reference manifest of `editor-api`:
 * the license, privacy, Node.js range, files, and side effects match it, and core is a peer, so
 * each consumer resolves one copy of the engine.
 */
export function proManifestProblems(manifest, reference) {
  const problems = [];
  const name = manifest.name;
  if (manifest.private !== true) problems.push(`${name} must stay private: set "private": true.`);
  for (const field of ['license', 'sideEffects', 'type'])
    if (manifest[field] !== reference[field])
      problems.push(`${name} ${field} must be ${JSON.stringify(reference[field])}.`);
  if (manifest.engines?.node !== reference.engines?.node)
    problems.push(`${name} engines.node must match ${reference.name}: ${reference.engines?.node}.`);
  if (JSON.stringify(manifest.files) !== JSON.stringify(reference.files))
    problems.push(
      `${name} files must match ${reference.name}: ${JSON.stringify(reference.files)}.`
    );
  if (manifest.peerDependencies?.[CORE] !== reference.peerDependencies?.[CORE])
    problems.push(
      `${name} must take ${CORE} as a peer, ${reference.peerDependencies?.[CORE]}, as ${reference.name} does.`
    );
  if (manifest.devDependencies?.[CORE] !== 'workspace:*')
    problems.push(`${name} must build against the workspace ${CORE}: "workspace:*".`);
  // Each field that installs a package for a consumer. Only a peer shares the consumer's copy.
  const installed = {
    dependencies: Object.keys(manifest.dependencies ?? {}),
    optionalDependencies: Object.keys(manifest.optionalDependencies ?? {}),
    bundleDependencies: [manifest.bundleDependencies ?? []].flat(),
    bundledDependencies: [manifest.bundledDependencies ?? []].flat(),
  };
  for (const [field, names] of Object.entries(installed))
    for (const dependency of names)
      if (String(dependency).startsWith('@xlsx-editor.dev/'))
        problems.push(
          `${name} lists ${dependency} in ${field}. Make it a peer, so one copy resolves.`
        );
  return problems;
}

/**
 * Problems of a server export map: each code entry refuses the `browser` condition first, has a
 * `node` target, and ends with `"default": null`, so a browser, a browser worker, and every
 * runtime without the `node` condition fail to resolve it.
 */
export function serverExportProblems(manifest) {
  const problems = [];
  for (const [subpath, target] of Object.entries(manifest.exports ?? {})) {
    // The metadata subpath resolves for a browser too, so it must name the manifest exactly.
    if (subpath === './package.json') {
      if (target !== './package.json')
        problems.push(`${manifest.name} ./package.json must map to "./package.json" only.`);
      continue;
    }
    const keys = target && typeof target === 'object' ? Object.keys(target) : [];
    if (JSON.stringify(keys) !== JSON.stringify(SERVER_CONDITIONS)) {
      problems.push(
        `${manifest.name} ${subpath} must have the conditions ${SERVER_CONDITIONS.join(', ')}, in that order.`
      );
      continue;
    }
    if (target.browser !== null || target.default !== null)
      problems.push(`${manifest.name} ${subpath} must map "browser" and "default" to null.`);
    if (typeof target.node !== 'string' || typeof target.types !== 'string')
      problems.push(`${manifest.name} ${subpath} must map "types" and "node" to built files.`);
  }
  if (!manifest.exports?.['.']) problems.push(`${manifest.name} must export its "." entry.`);
  return problems;
}

/**
 * Problems of a scoped Pro license: the text of `packages/editor-api/LICENSE.md` with only the
 * directory of section 1 changed to `directory`.
 */
export function scopedLicenseProblems(text, referenceText, directory) {
  if (!referenceText.includes(REFERENCE_SCOPE))
    return [`packages/editor-api/LICENSE.md no longer names ${REFERENCE_SCOPE}. Update this rule.`];
  const expected = referenceText.replace(REFERENCE_SCOPE, `“${directory}/”`);
  return text === expected
    ? []
    : [
        `${directory}/LICENSE.md must be packages/editor-api/LICENSE.md with ${REFERENCE_SCOPE} changed to “${directory}/”.`,
      ];
}

/** Problems of the root `LICENSE`: its scope notice leaves each Pro package directory out. */
export function rootScopeProblems(rootLicense) {
  return rootLicense.includes(ROOT_SCOPE_SENTENCE)
    ? []
    : ['LICENSE lost the scope sentence for a package directory with its own LICENSE.md.'];
}

/** The `/*!` banner that tsup writes from a package's `license-header.txt`. */
export function licenseBanner(headerText) {
  return `/*!\n${headerText.trim()}\n*/`;
}

/**
 * Problems of the files `npm pack` would include: the README, the license, the notices, the
 * manifest, and every export target are in it; source, source maps, metafiles, and an Apache
 * `LICENSE` are not.
 */
export function packedFileProblems(name, files, manifest) {
  const problems = [];
  const required = ['package.json', 'README.md', 'LICENSE.md', 'THIRD_PARTY_NOTICES.md'];
  const targets = (value) =>
    typeof value === 'string'
      ? [value]
      : value && typeof value === 'object'
        ? Object.values(value).flatMap(targets)
        : [];
  for (const target of targets(manifest.exports))
    if (target.startsWith('./')) required.push(target.slice(2));
  for (const file of required)
    if (!files.includes(file)) problems.push(`${name} would pack without ${file}.`);
  for (const file of files)
    if (
      file === 'LICENSE' ||
      /\.map$|(?:^|\/)metafile-[^/]*\.json$/.test(file) ||
      file.startsWith('src/') ||
      (/\.tsx?$/.test(file) && !/\.d\.ts$/.test(file))
    )
      problems.push(`${name} would pack ${file}.`);
  return problems;
}

/**
 * Problems of a bundler metafile: each input is a source of the package itself, so the build
 * inlines no other package, core included.
 */
export function inlinedInputProblems(name, metafile) {
  return Object.keys(metafile?.inputs ?? {})
    .filter((input) => !/^src\//.test(input))
    .map((input) => `${name} dist inlines ${input}. Keep it external and a peer.`);
}

/** A module id or request of the server package, as a browser graph names it. */
export function isServerModule(id, serverRoot) {
  const path = id.replace(/^\0+/, '').replace(/[?#].*$/, '');
  return (
    path === '@xlsx-editor.dev/server' ||
    path.startsWith('@xlsx-editor.dev/server/') ||
    /[\\/]node_modules[\\/]@xlsx-editor\.dev[\\/]server(?:[\\/]|$)/.test(path) ||
    path === serverRoot ||
    path.startsWith(`${serverRoot}/`) ||
    path.startsWith(`${serverRoot}\\`)
  );
}

/** A reference to the server package in emitted browser code. */
export const SERVER_REFERENCE = /@xlsx-editor\.dev\/server(?![\w-])/;

/**
 * Problems of a browser source file: it must not name the server package or reach into its
 * directory. `file` is repository-relative.
 */
export function browserSourceProblems(file, content) {
  const problems = [];
  if (SERVER_REFERENCE.test(content)) problems.push(`${file} names @xlsx-editor.dev/server.`);
  if (/['"`](?:\.\.\/)+(?:packages\/)?server\//.test(content))
    problems.push(`${file} imports a file of packages/server.`);
  return problems;
}
