import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'
import { viteSingleFile } from 'vite-plugin-singlefile'

// Set SINGLEFILE=true only for standalone offline bundle distribution.
// For production deployments (Vercel, Netlify, Cloudflare), standard modular bundles
// allow strict CSP with 'script-src self' without requiring 'unsafe-inline'.
const isSingleFile = process.env.SINGLEFILE === 'true'

export default defineConfig({
  plugins: [react(), ...(isSingleFile ? [viteSingleFile()] : [])],
  build: {
    target: 'es2020',
    chunkSizeWarningLimit: 1500,
    sourcemap: false,
    ...(isSingleFile
      ? {}
      : {
          rolldownOptions: {
            output: {
              manualChunks(id) {
                if (id.includes('node_modules')) {
                  if (id.includes('xlsx-js-style')) return 'vendor-xlsx'
                  if (id.includes('@supabase/supabase-js')) return 'vendor-supabase'
                  if (id.includes('/react/') || id.includes('\\react\\') || id.includes('react-dom')) {
                    return 'vendor-react'
                  }
                }
              },
            },
          },
        }),
  },
  server: { host: '0.0.0.0', port: 5173 },
  preview: { host: '0.0.0.0', port: 5173 },
})
