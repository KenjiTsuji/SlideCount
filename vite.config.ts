import { readFileSync } from 'node:fs'
import { defineConfig } from 'vitest/config'
import react from '@vitejs/plugin-react'
import { viteSingleFile } from 'vite-plugin-singlefile'
export default defineConfig({
  plugins: [react(), viteSingleFile()],
  base: './',
  define: {
    __EXAMPLE__: JSON.stringify(readFileSync('public/SlideCount-Example.pptx').toString('base64')),
  },
  build: { target: 'es2020', chunkSizeWarningLimit: 1600 },
  test: { include: ['tests/**/*.test.ts'], environment: 'node' },
})
