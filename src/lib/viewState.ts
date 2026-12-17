// Strictly in-memory session UI state and scroll position store.
// Cleared automatically on logout; never persisted to localStorage.

const viewStateStore = new Map<string, any>()
const scrollStore = new Map<string, number>()

export function getViewState<T>(key: string, fallback: T): T {
  if (!viewStateStore.has(key)) return fallback
  return viewStateStore.get(key) as T
}

export function setViewState<T>(key: string, value: T): void {
  viewStateStore.set(key, value)
}

export function saveScrollPosition(key: string, el?: HTMLElement | null): void {
  const y = el ? el.scrollTop : (typeof window !== 'undefined' ? window.scrollY : 0)
  scrollStore.set(key, Math.max(0, y || 0))
}

export function getSavedScrollPosition(key: string): number {
  return scrollStore.get(key) ?? 0
}

export function restoreScrollPosition(key: string, el?: HTMLElement | null): void {
  const targetY = scrollStore.get(key) ?? 0
  if (typeof requestAnimationFrame === 'undefined') return
  requestAnimationFrame(() => {
    if (el) {
      el.scrollTop = targetY
    } else if (typeof window !== 'undefined') {
      window.scrollTo({ top: targetY, behavior: 'auto' })
    }
  })
}

export function clearViewStateCaches(): void {
  viewStateStore.clear()
  scrollStore.clear()
}
