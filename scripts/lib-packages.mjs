// Copied from pptx-editor/scripts/lib-packages.mjs at e22f3f3b (EigenPal).
// This version lists the six workbook packages and adds `PUBLISHED_PACKAGES`.
// The related package list is in docx-editor/scripts/lib/packages.mjs at adf0e178 (EigenPal).
//
// API reports, notices and release checks use all packages with public entry points.
// They include the private packages `@xlsx-editor.dev/editor-api` and `@xlsx-editor.dev/server`.
// Checks that install tarballs use `PUBLISHED_PACKAGES` to exclude private packages.
export const PACKAGES = [
  {
    name: '@xlsx-editor.dev/i18n',
    root: 'packages/i18n',
    slug: 'i18n',
    entries: ['index', 'en', 'zh-CN'],
  },
  {
    name: '@xlsx-editor.dev/core',
    root: 'packages/core',
    slug: 'core',
    entries: ['index', 'contracts', 'store', 'cascade', 'layout', 'automation', 'output', 'editor'],
  },
  { name: '@xlsx-editor.dev/react', root: 'packages/react', slug: 'react', entries: ['index'] },
  { name: '@xlsx-editor.dev/vue', root: 'packages/vue', slug: 'vue', entries: ['index'] },
  {
    name: '@xlsx-editor.dev/editor-api',
    root: 'packages/editor-api',
    slug: 'editor-api',
    entries: ['index'],
    private: true,
  },
  {
    name: '@xlsx-editor.dev/server',
    root: 'packages/server',
    slug: 'server',
    entries: ['index'],
    private: true,
  },
];

/**
 * The packages that npm publishes: each entry of `PACKAGES` that is not `private`. The consumer
 * checks install only these. `scripts/__tests__/lib-packages.test.ts` keeps `private` equal to
 * each manifest.
 */
export const PUBLISHED_PACKAGES = PACKAGES.filter((pkg) => pkg.private !== true);
