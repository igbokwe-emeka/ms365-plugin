import { defineConfig } from 'vite';
import react from '@vitejs/plugin-react';
import { resolve } from 'path';
import fs from 'fs';

function getHttpsConfig() {
  if (process.env.GEMINI_AGENT_HTTPS !== '1') return undefined;
  const certPath = resolve(__dirname, '../certs/localhost.pem');
  const keyPath = resolve(__dirname, '../certs/localhost-key.pem');
  if (fs.existsSync(certPath) && fs.existsSync(keyPath)) {
    return {
      cert: fs.readFileSync(certPath),
      key: fs.readFileSync(keyPath),
    };
  }
  return undefined;
}

const BACKEND_PORT = process.env.GEMINI_AGENT_BACKEND_PORT || '8787';

export default defineConfig({
  plugins: [react()],
  server: {
    port: process.env.GEMINI_AGENT_HTTPS === '1' ? 3000 : 5173,
    https: getHttpsConfig(),
    headers: {
      'Access-Control-Allow-Origin': '*',
      'Access-Control-Allow-Private-Network': 'true',
    },
    proxy: {
      '/api': {
        target: `http://127.0.0.1:${BACKEND_PORT}`,
        changeOrigin: true,
      },
      '/auth': {
        target: `http://127.0.0.1:${BACKEND_PORT}`,
        changeOrigin: true,
      },
      '/ws': {
        target: `ws://127.0.0.1:${BACKEND_PORT}`,
        ws: true,
      },
    },
  },
  build: {
    outDir: 'dist',
    rollupOptions: {
      input: {
        main: resolve(__dirname, 'index.html'),
        taskpane: resolve(__dirname, 'taskpane.html'),
        commands: resolve(__dirname, 'commands.html'),
      },
    },
  },
});
