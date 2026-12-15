import { defineConfig } from '@playwright/test';
export default defineConfig({
  testDir: 'tests/e2e',
  timeout: 60000,
  use: { baseURL: 'http://localhost:5310', headless: true },
  webServer: { command: 'npx vite --port 5310', port: 5310, reuseExistingServer: true },
});
