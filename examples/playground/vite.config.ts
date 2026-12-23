/**
 * Vite configuration for the SheetGuard Interactive Playground & Developer Guide.
 *
 * Aliases `sheetguard` subpath imports directly to the root package's `src/`
 * TypeScript modules so developers editing the library get instant HMR without
 * rebuilding `dist/` first.
 */

import path from 'node:path';
import react from '@vitejs/plugin-react';
import { defineConfig } from 'vite';

const rootSrc = path.resolve(__dirname, '../../src');

export default defineConfig({
  base: process.env.VITE_BASE_PATH ?? '/',
  plugins: [react()],
  resolve: {
    alias: [
      { find: 'sheetguard/ui/styles.css', replacement: path.join(rootSrc, 'ui/styles.css') },
      { find: 'sheetguard/ui', replacement: path.join(rootSrc, 'ui/index.ts') },
      { find: 'sheetguard/react', replacement: path.join(rootSrc, 'react/index.ts') },
      { find: 'sheetguard/template', replacement: path.join(rootSrc, 'template/index.ts') },
      { find: 'sheetguard/exporter', replacement: path.join(rootSrc, 'exporter/index.ts') },
      { find: 'sheetguard', replacement: path.join(rootSrc, 'index.ts') },
    ],
  },
  server: {
    port: 5178,
    open: false,
  },
});
