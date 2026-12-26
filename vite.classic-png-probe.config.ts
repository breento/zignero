import { defineConfig } from 'vite';

export default defineConfig({
  publicDir: false,
  build: {
    target: 'es2015',
    outDir: 'publish/classic-png-probe',
    emptyOutDir: true,
    lib: {
      entry: 'src/classic-diagnostics/png-codec-probe.ts',
      name: 'ZigneroClassicPngProbe',
      formats: ['iife'],
      fileName: () => 'launch-event.js'
    }
  }
});
