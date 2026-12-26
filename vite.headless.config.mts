import { defineConfig } from 'vite'

/** Builds dist/headless.js, which PPTB's MCP server runs (in Node, without a page) when an AI assistant calls the tool. */
export default defineConfig({
  publicDir: false,
  build: {
    emptyOutDir: false,
    target: 'node20',
    lib: { entry: 'src/headless.ts', formats: ['cjs'], fileName: () => 'headless.js' },
  },
})
