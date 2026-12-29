// Auto-reload on Vite chunk preload error (handles new deployments gracefully with loop guard)
if (typeof window !== 'undefined') {
  window.addEventListener('vite:preloadError', (event) => {
    event.preventDefault()
    try {
      const last = Number(sessionStorage.getItem('examcalc.chunk_reload_at') || '0')
      if (Date.now() - last > 10_000) {
        sessionStorage.setItem('examcalc.chunk_reload_at', String(Date.now()))
        window.location.reload()
      }
    } catch {
      window.location.reload()
    }
  })
}
import React from 'react'
import ReactDOM from 'react-dom/client'
import App from './App'
import { UIProvider } from './components/ui'
import { ErrorBoundary } from './components/ErrorBoundary'
import './styles.css'

ReactDOM.createRoot(document.getElementById('root')!).render(
  <React.StrictMode>
    <ErrorBoundary>
      <UIProvider>
        <App />
      </UIProvider>
    </ErrorBoundary>
  </React.StrictMode>,
)
