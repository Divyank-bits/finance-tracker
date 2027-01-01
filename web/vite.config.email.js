// Bundles email/main.js into the one file Apps Script needs.
import { defineConfig } from 'vite';

const RUN = ['preview', 'start', 'stop', 'checkBankEmails'];

export default defineConfig({
  publicDir: false,
  build: {
    outDir: 'email/dist',
    minify: false,
    lib: { entry: 'email/main.js', formats: ['iife'], name: 'River', fileName: () => 'Code.js' },
    // Apps Script only sees plain top-level functions
    rollupOptions: { output: { footer: RUN.map((f) => `function ${f}() { River.${f}(); }`).join('\n') } },
  },
});
