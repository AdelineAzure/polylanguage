import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';
import { cloudflare } from '@cloudflare/vite-plugin';

export default defineConfig(({ command }) => ({
  plugins: command === 'serve' ? [react()] : [react(), cloudflare()],
  server: {
    host: '0.0.0.0',
  },
}));
