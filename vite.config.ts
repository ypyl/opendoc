import react from '@vitejs/plugin-react'
import { defineConfig, lazyPlugins } from 'vite-plus'

// https://vite.dev/config/
export default defineConfig(({ command }) => ({
  base: command === 'build' ? './' : '/',
  plugins: lazyPlugins(() => [react()]),
  build: {
    outDir: 'dist-demo',
  },
  test: {
    environment: 'jsdom',
    include: ['src/**/*.test.{ts,tsx}'],
    setupFiles: ['./src/test-setup.ts'],
  },
  fmt: {
    singleQuote: true,
    semi: false,
    ignorePatterns: [
      '.agents/**',
      '.github/**',
      '.tmp/**',
      'adr/**',
      'dist/**',
      'dist-demo/**',
      'fixtures/**',
      'node_modules/**',
      'openspec/**',
      'scripts/**',
      'AGENTS.md',
      'CHANGELOG.md',
      'CONVENTIONS.md',
      'LICENSE',
      'README.md',
      'REPO-FACTS.md',
    ],
  },
  lint: {
    ignorePatterns: [
      '.agents/**',
      '.tmp/**',
      'adr/**',
      'dist/**',
      'dist-demo/**',
      'fixtures/**',
      'node_modules/**',
      'openspec/**',
      'scripts/**',
    ],
    plugins: ['react', 'typescript', 'oxc'],
    rules: {
      'react/rules-of-hooks': 'error',
      'react/only-export-components': ['warn', { allowConstantExport: true }],
      'vite-plus/prefer-vite-plus-imports': 'error',
    },
    options: {
      typeAware: true,
      typeCheck: true,
    },
    jsPlugins: [
      {
        name: 'vite-plus',
        specifier: 'vite-plus/oxlint-plugin',
      },
    ],
  },
}))
