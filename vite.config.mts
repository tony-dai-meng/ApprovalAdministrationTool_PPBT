import react from '@vitejs/plugin-react'
import type { Plugin } from 'vite'
import { defineConfig } from 'vitest/config'

/** PPTB runs the page's script as a plain script, so it must not be a module and must come after the page's content. */
function classicScript(): Plugin {
  return {
    name: 'classic-script',
    apply: 'build',
    enforce: 'post',
    transformIndexHtml(html) {
      const scripts: string[] = []
      return html
        .replace(/\s*<script[^>]*\ssrc="([^"]+)"[^>]*><\/script>/g, (_, src: string) => {
          scripts.push(`<script src="${src}"></script>`)
          return ''
        })
        .replace(/<link([^>]*?) crossorigin/g, '<link$1')
        .replace('</body>', () => `  ${scripts.join('\n  ')}\n</body>`)
    },
  }
}

export default defineConfig(({ mode }) => ({
  plugins: [react(), classicScript()],
  base: './',
  build: {
    sourcemap: mode === 'development',
    modulePreload: false,
    rollupOptions: { output: { format: 'iife', inlineDynamicImports: true } },
  },
  test: { environment: 'jsdom', include: ['tests/**/*.test.{ts,tsx}'] },
}))
