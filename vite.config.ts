import { defineConfig } from 'vitest/config';
import devCerts from 'office-addin-dev-certs';
export default defineConfig(async ({ command }) => ({
  server: command === 'serve' && !process.argv.some((arg) => arg.includes('vitest')) ? { https: await devCerts.getHttpsServerOptions(), host: '0.0.0.0', port: 3000 } : undefined,
  test: { environment: 'node' },
  build: { rollupOptions: { input: { taskpane: 'index.html', preview: 'preview.html' } } }
}));
