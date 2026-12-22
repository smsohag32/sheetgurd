import { defineConfig } from 'tsup';

const shared = {
  format: ['esm', 'cjs'] as ('esm' | 'cjs')[],
  dts: true,
  sourcemap: true,
  treeshake: true,
  splitting: false,
  target: 'es2022',
  external: ['xlsx', 'exceljs', 'react'],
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
  // React hooks bundle marked with 'use client' for Next.js App Router compatibility.
  // Rollup tree-shaking strips module-level directives, so rely on esbuild directly here.
  {
    ...shared,
    treeshake: false,
    clean: false,
    entry: {
      'react/index': 'src/react/index.ts',
    },
    banner: {
      js: "'use client';",
    },
  },
]);
