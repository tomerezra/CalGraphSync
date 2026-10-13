// Build of the file-only version, for a SharePoint folder (npm run build:sharepoint).
import react from '@vitejs/plugin-react';
import { defineConfig } from 'vite';

export default defineConfig({
  root: 'client',
  // Relative addresses: the files work from whatever folder they are uploaded to.
  base: './',
  plugins: [react()],
  build: {
    outDir: '../dist-files',
    emptyOutDir: true,
    // One script and one stylesheet, so they can be folded into a single HTML file.
    cssCodeSplit: false,
    assetsInlineLimit: 100_000_000,
    rolldownOptions: { output: { codeSplitting: false } },
  },
});
