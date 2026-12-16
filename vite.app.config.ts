import { defineConfig } from 'vite';
import { resolve } from 'path';

// Eigener, kleiner Build für die einfache Handy-App unter /app/.
// Wird nach dem Hauptbuild ausgeführt: `npm run build:app`.
const base = (process.env.BASE_URL || '/').replace(/\/?$/, '/');

export default defineConfig({
  root: resolve(__dirname, 'app'),
  base: `${base}app/`,
  publicDir: false,
  build: {
    outDir: resolve(__dirname, 'dist/app'),
    emptyOutDir: true,
    target: 'es2022',
  },
});
