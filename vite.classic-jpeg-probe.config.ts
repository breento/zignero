import { defineConfig } from 'vite';

export default defineConfig({
  publicDir: false,
  build: {
    outDir: 'publish/classic-jpeg-probe',
    emptyOutDir: true,
    lib: {
      entry: 'src/classic-diagnostics/jpeg-codec-probe.ts',
      name: 'ZigneroClassicJpegProbe',
      formats: ['iife'],
      fileName: () => 'launch-event.js'
    }
  }
});
