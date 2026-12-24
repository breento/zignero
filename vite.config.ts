import { defineConfig } from 'vitest/config';
import devCerts from 'office-addin-dev-certs';
export default defineConfig(async ({ command }) => ({
  server: command === 'serve' && !process.argv.some((arg) => arg.includes('vitest')) ? { https: await devCerts.getHttpsServerOptions(), host: 'localhost', port: 3001, strictPort: true } : undefined,
  test: { environment: 'node' },
  build: { rollupOptions: { input: { taskpane: 'index.html', preview: 'preview.html' } } }
}));
