import { defineConfig } from 'vite';

export default defineConfig({
  publicDir: false,
  build: {
    outDir: 'public/classic-diagnostics',
    emptyOutDir: false,
    lib: {
      entry: 'src/classic-diagnostics/launch-event.ts',
      name: 'ZigneroClassicDiagnostic',
      formats: ['iife'],
      fileName: () => 'launch-event.js'
    }
  }
});
