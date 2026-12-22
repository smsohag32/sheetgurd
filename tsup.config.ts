import { copyFileSync, mkdirSync } from 'node:fs';
import { defineConfig } from 'tsup';

const shared = {
  format: ['esm', 'cjs'] as ('esm' | 'cjs')[],
  dts: true,
  sourcemap: true,
  treeshake: true,
  splitting: false,
  target: 'es2022',
  external: ['xlsx', 'exceljs', 'react', 'react/jsx-runtime'],
};

export default defineConfig([
  // Server-safe core, template, and exporter bundles (no 'use client' directive).
  {
    ...shared,
    clean: true,
    entry: {
      index: 'src/index.ts',
      'template/index': 'src/template/index.ts',
      'exporter/index': 'src/exporter/index.ts',
    },
  },
  // Client-only React hooks and UI bundles marked with 'use client' for Next.js App Router.
  // Rollup tree-shaking strips module-level directives, so rely on esbuild directly here.
  {
    ...shared,
    treeshake: false,
    clean: false,
    entry: {
      'react/index': 'src/react/index.ts',
      'ui/index': 'src/ui/index.ts',
    },
    banner: {
      js: "'use client';",
    },
    async onSuccess() {
      mkdirSync('dist/ui', { recursive: true });
      copyFileSync('src/ui/styles.css', 'dist/ui/styles.css');
    },
  },
]);
