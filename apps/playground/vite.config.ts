import { clippyIdleSprite } from './clippy-idle-plugin';
import tailwindcss from '@tailwindcss/vite';
import react from '@vitejs/plugin-react';
import { defineConfig } from 'vite';

const srcDir = decodeURIComponent(new URL('./src/', import.meta.url).pathname);

export default defineConfig({
  plugins: [clippyIdleSprite(), react(), tailwindcss()],
  optimizeDeps: {
    include: [
      'ai',
      '@ai-sdk/anthropic',
      '@ai-sdk/google',
      '@ai-sdk/openai',
      '@anthropic-ai/sdk',
      'openai',
      'openai/lib/responses/ResponseInputItems',
      'langchain',
      '@langchain/core/messages',
      '@langchain/core/tools',
      '@langchain/openai',
      '@google/adk',
      'clippyjs',
      'clippyjs/agents/clippy',
    ],
  },
  resolve: {
    alias: [{ find: /^@\//, replacement: srcDir }],
  },
  build: {
    rollupOptions: {
      input: {
        main: decodeURIComponent(new URL('./index.html', import.meta.url).pathname),
        vanilla: decodeURIComponent(new URL('./vanilla.html', import.meta.url).pathname),
      },
    },
  },
  server: {
    port: 4173,
  },
  preview: {
    port: 4173,
  },
});
