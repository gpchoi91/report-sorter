import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';
import { resolve } from 'path';

// GitHub Pages: https://<user>.github.io/report-sorter/
export default defineConfig({
  root: __dirname,
  base: './',
  plugins: [react()],
  resolve: { dedupe: ['react', 'react-dom'] },
  server: { fs: { allow: [resolve(__dirname, '..')] } },
  build: { outDir: resolve(__dirname, '../web-dist'), emptyOutDir: true, chunkSizeWarningLimit: 2000 }
});
