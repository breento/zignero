import { defineConfig } from 'vite';

export default defineConfig({
  publicDir: false,
  build: {
    outDir: 'dist',
    emptyOutDir: false,
    lib: { entry: 'src/outlook/launch-event.ts', name: 'ZigneroLaunchEvent', formats: ['iife'], fileName: () => 'launch-event.js' },
    rollupOptions: { output: { extend: true } }
  }
});
