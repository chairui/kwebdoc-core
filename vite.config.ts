import { defineConfig } from 'vite'
import { copyFileSync, readFileSync } from 'node:fs'
import { fileURLToPath, URL } from 'node:url'

const pkg = JSON.parse(readFileSync(fileURLToPath(new URL('./package.json', import.meta.url)), 'utf8'))

export default defineConfig({
  define: {
    __KWEBDOC_META__: JSON.stringify({
      name: pkg.name,
      version: pkg.version,
      license: pkg.license,
      author: `${pkg.author.name} <${pkg.author.email}>`,
      repository: pkg.repository?.url ?? '',
    }),
  },
  plugins: [{
    name: 'kwebdoc-core-dts',
    closeBundle() {
      copyFileSync(
        fileURLToPath(new URL('./src/index.d.ts', import.meta.url)),
        fileURLToPath(new URL('./dist/index.d.ts', import.meta.url)),
      )
    },
  }],
  build: {
    outDir: 'dist',
    emptyOutDir: true,
    lib: {
      entry: 'src/index.ts',
      formats: ['es', 'cjs'],
      fileName: (format) => format === 'es' ? 'index.js' : 'index.cjs',
    },
    rollupOptions: {
      external: ['jszip'],
    },
  },
})
