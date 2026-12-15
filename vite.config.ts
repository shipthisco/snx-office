import { defineConfig } from 'vite';
import { resolve } from 'node:path';

export default defineConfig({
  root: '.',
  server: { port: 5310 },
  build: {
    lib: { entry: resolve(__dirname, 'src/index.ts'), formats: ['es'], fileName: () => 'snx-office.js' },
    rollupOptions: { external: [] },
    target: 'es2022',
    sourcemap: true,
  },
  test: { environment: 'jsdom', include: ['src/**/*.test.ts'], testTimeout: 20000 },
});
