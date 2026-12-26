import { defineConfig, loadEnv } from 'vite';

export default defineConfig(({ mode }) => {
  const env = loadEnv(mode, process.cwd(), 'VITE_');
  const publicOrigin = env.VITE_PUBLIC_ORIGIN || 'https://localhost:3001';
  const redirectUri = env.VITE_NAA_REDIRECT_URI || `brk-multihub://${new URL(publicOrigin).host}`;
  const eventDiagnostics = process.env.ZIGNERO_EVENT_DIAGNOSTICS === '1';

  return {
    publicDir: false,
    define: {
      'import.meta.env.VITE_PUBLIC_ORIGIN': JSON.stringify(publicOrigin),
      'import.meta.env.VITE_NAA_REDIRECT_URI': JSON.stringify(redirectUri),
      'import.meta.env.VITE_EVENT_DIAGNOSTICS': JSON.stringify(String(eventDiagnostics))
    },
    build: {
      outDir: 'dist',
      emptyOutDir: false,
      lib: { entry: 'src/outlook/launch-event.ts', name: 'ZigneroLaunchEvent', formats: ['iife'], fileName: () => 'launch-event.js' },
      rollupOptions: { output: { extend: true } }
    }
  };
});
