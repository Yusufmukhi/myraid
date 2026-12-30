import { ComponentType, lazy } from 'react'

const CHUNK_RELOAD_KEY = 'examcalc.chunk_reload_at'

export function isChunkLoadError(err: unknown): boolean {
  const msg = String((err as any)?.message || err || '').toLowerCase()
  return (
    msg.includes('failed to fetch dynamically imported module') ||
    msg.includes('importing a module script failed') ||
    msg.includes('error loading dynamically imported module') ||
    msg.includes('dynamically imported module') ||
    msg.includes('failed to load module script') ||
    msg.includes('expected a javascript') ||
    msg.includes('mime type') ||
    msg.includes('text/html') ||
    msg.includes('unable to preload') ||
    msg.includes('chunkloaderror') ||
    msg.includes('loading chunk')
  )
}

/**
 * Wraps React.lazy with automatic recovery when a new Cloudflare/Vite deployment
 * replaces old hashed JS chunk filenames while an older tab is still open.
 */
export function lazyWithRetry<T extends ComponentType<any>>(
  importer: () => Promise<{ default: T }>,
) {
  return lazy(async () => {
    try {
      return await importer()
    } catch (err) {
      if (typeof window !== 'undefined' && isChunkLoadError(err)) {
        try {
          const last = Number(sessionStorage.getItem(CHUNK_RELOAD_KEY) || '0')
          if (Date.now() - last > 5_000) {
            sessionStorage.setItem(CHUNK_RELOAD_KEY, String(Date.now()))
            window.location.reload()
            return await new Promise<{ default: T }>(() => {})
          }
        } catch {
          window.location.reload()
        }
      }
      throw err
    }
  })
}
