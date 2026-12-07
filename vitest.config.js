import path from 'node:path';
import { defineConfig } from 'vitest/config';

export default defineConfig({
  resolve: {
    alias: {
      pptxgenjs: path.resolve('vendor/pptxgenjs/src/pptxgen.ts'),
    },
  },
  test: {
    environment: 'jsdom',
    globals: true,
  },
});
