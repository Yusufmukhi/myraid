import { useEffect, useRef } from 'react'
import type { RealtimeChannel, SupabaseClient } from '@supabase/supabase-js'

export type OrgSyncScope =
  | 'projects'
  | 'clients'
  | 'cad_drawings'
  | 'members'
  | 'templates'
  | 'vendors'
  | 'locks'
  | 'activity'
  | 'business'
  | 'org'

export interface OrgSyncCursor {
  projects?: string
  clients?: string
  members?: string
  templates?: string
  vendors?: string
  locks?: string
  business?: string
  activity?: string
}

export const ORG_SYNC_EVENT = 'apollo:org-sync'

const TAB_ID_KEY = 'apollo_lock_tab_id'
const SYNC_ORIGIN_ID = `sync_${Date.now()}_${Math.random().toString(36).slice(2, 10)}`

export function getClientTabId(): string {
  try {
    const existing = sessionStorage.getItem(TAB_ID_KEY)
    if (existing) return existing
    const fresh =
      typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function'
        ? crypto.randomUUID()
        : `tab_${Date.now()}_${Math.random().toString(36).slice(2, 10)}`
    sessionStorage.setItem(TAB_ID_KEY, fresh)
    return fresh
  } catch {
    return SYNC_ORIGIN_ID
  }
}

interface OrgSyncBridge {
  getSupabaseClient: () => SupabaseClient | null
  invalidateCaches: (orgId: string, scopes: OrgSyncScope[]) => void
  fetchSyncState: (token: string, orgId: string) => Promise<OrgSyncCursor | null>
}

let bridge: OrgSyncBridge | null = null
let currentOrgId: string | null = null
let activeChannel: RealtimeChannel | null = null
let activeChannelOrgId: string | null = null
let activeChannelReady = false

export function registerOrgSyncBridge(b: OrgSyncBridge) {
  bridge = b
}

export function setActiveSyncOrgId(orgId: string | null | undefined) {
  currentOrgId = orgId || null
}

export function getActiveSyncOrgId(): string | null {
  return currentOrgId
}

function dispatchLocalOrgSync(orgId: string, scopes: OrgSyncScope[], isRemote = false) {
  if (typeof window === 'undefined') return
  try {
    window.dispatchEvent(
      new CustomEvent(ORG_SYNC_EVENT, {
        detail: { orgId, scopes, isRemote, ts: Date.now() },
      }),
    )
  } catch {
    /* ignore */
  }
}

/**
 * Invalidates local session caches, notifies all mounted components in this tab immediately,
 * and broadcasts the changed scopes to every other open browser/user in the same organisation.
 */
export function emitOrgSync(orgId: string | null | undefined, scopes: OrgSyncScope[]) {
  const targetOrg = orgId || currentOrgId
  if (!targetOrg || !Array.isArray(scopes) || scopes.length === 0) return

  const uniqueScopes = Array.from(new Set(scopes))
  bridge?.invalidateCaches(targetOrg, uniqueScopes)
  dispatchLocalOrgSync(targetOrg, uniqueScopes, false)

  if (activeChannel && activeChannelReady && activeChannelOrgId === targetOrg) {
    try {
      void activeChannel.send({
        type: 'broadcast',
        event: 'org_sync',
        payload: {
          orgId: targetOrg,
          scopes: uniqueScopes,
          origin: SYNC_ORIGIN_ID,
          ts: Date.now(),
        },
      })
    } catch {
      /* ignore transient broadcast failures */
    }
  }
}

/**
 * Starts organisation-wide real-time sync (Supabase Realtime Broadcast + visible cursor check).
 */
export function startOrgSync(token: string, orgId: string): () => void {
  if (!token || !orgId) return () => {}
  currentOrgId = orgId

  let stopped = false
  let lastCursor: OrgSyncCursor | null = null
  let checkInFlight = false
  let lastCheckAt = 0

  const supa = bridge?.getSupabaseClient()
  let channel: RealtimeChannel | null = null
  if (supa) {
    channel = supa.channel(`apollo-org-sync:${orgId}`, {
      config: { broadcast: { self: false, ack: false } },
    })
    channel
      .on('broadcast', { event: 'org_sync' }, ({ payload }) => {
        if (stopped || !payload) return
        if (payload.origin === SYNC_ORIGIN_ID) return
        const incomingScopes: OrgSyncScope[] = Array.isArray(payload.scopes)
          ? payload.scopes
          : ['projects']
        bridge?.invalidateCaches(orgId, incomingScopes)
        dispatchLocalOrgSync(orgId, incomingScopes, true)
      })
      .subscribe((status) => {
        if (stopped) return
        if (status === 'SUBSCRIBED') {
          activeChannel = channel
          activeChannelOrgId = orgId
          activeChannelReady = true
        } else if (status === 'CLOSED' || status === 'CHANNEL_ERROR' || status === 'TIMED_OUT') {
          if (activeChannel === channel) {
            activeChannelReady = false
          }
        }
      })
    activeChannel = channel
    activeChannelOrgId = orgId
  }

  const checkRemoteCursor = async (force = false) => {
    if (stopped || checkInFlight || !bridge) return
    if (typeof document !== 'undefined' && document.visibilityState === 'hidden' && !force) return
    const now = Date.now()
    if (!force && now - lastCheckAt < 1500) return
    checkInFlight = true
    lastCheckAt = now
    try {
      const next = await bridge.fetchSyncState(token, orgId)
      if (stopped || !next) return
      if (!lastCursor) {
        lastCursor = next
        return
      }
      const changedScopes: OrgSyncScope[] = []
      const keys: Array<keyof OrgSyncCursor> = [
        'projects',
        'clients',
        'members',
        'templates',
        'vendors',
        'locks',
        'business',
        'activity',
      ]
      for (const k of keys) {
        if (String(next[k] || '') !== String(lastCursor[k] || '')) {
          changedScopes.push(k)
        }
      }
      lastCursor = next
      if (changedScopes.length > 0) {
        bridge.invalidateCaches(orgId, changedScopes)
        dispatchLocalOrgSync(orgId, changedScopes, true)
      }
    } catch {
      /* ignore transient offline errors */
    } finally {
      checkInFlight = false
    }
  }

  const initTimer = setTimeout(() => {
    void checkRemoteCursor(true)
  }, 2500)

  const pollTimer = setInterval(() => {
    if (typeof document === 'undefined' || document.visibilityState === 'visible') {
      void checkRemoteCursor(false)
    }
  }, 25_000)

  const onFocus = () => {
    void checkRemoteCursor(true)
  }
  const onVisible = () => {
    if (typeof document !== 'undefined' && document.visibilityState === 'visible') {
      void checkRemoteCursor(true)
    }
  }

  if (typeof window !== 'undefined') {
    window.addEventListener('focus', onFocus)
    window.addEventListener('online', onFocus)
    document.addEventListener('visibilitychange', onVisible)
  }

  return () => {
    stopped = true
    clearTimeout(initTimer)
    clearInterval(pollTimer)
    if (typeof window !== 'undefined') {
      window.removeEventListener('focus', onFocus)
      window.removeEventListener('online', onFocus)
      document.removeEventListener('visibilitychange', onVisible)
    }
    if (channel && supa) {
      if (activeChannel === channel) {
        activeChannel = null
        activeChannelOrgId = null
        activeChannelReady = false
      }
      try {
        void supa.removeChannel(channel)
      } catch {
        /* ignore */
      }
    }
  }
}

/**
 * React hook for pages/components to auto-refresh silently whenever matching org scopes update
 * locally or from another user/device.
 */
export function useOrgSync(
  orgId: string | null | undefined,
  scopes: OrgSyncScope[],
  onSync: (changedScopes: OrgSyncScope[], meta?: { isRemote: boolean }) => void,
) {
  const cbRef = useRef(onSync)
  cbRef.current = onSync
  const scopesKey = scopes.join(',')

  useEffect(() => {
    if (!orgId || typeof window === 'undefined') return
    const watched = new Set(scopes)
    let pending: Set<OrgSyncScope> = new Set()
    let pendingRemote = false
    let debounceTimer: ReturnType<typeof setTimeout> | null = null

    const handler = (ev: Event) => {
      const detail = (ev as CustomEvent)?.detail
      if (!detail || detail.orgId !== orgId) return
      const incoming: OrgSyncScope[] = Array.isArray(detail.scopes) ? detail.scopes : []
      let matched = false
      for (const s of incoming) {
        if (watched.has(s)) {
          pending.add(s)
          matched = true
        }
      }
      if (!matched) return
      if (detail.isRemote) pendingRemote = true
      if (debounceTimer) clearTimeout(debounceTimer)
      // Stagger remote broadcast refreshes slightly (180-680ms) so multiple users don't stampede DB at t=0
      const delay = detail.isRemote && pending.has('projects') ? 180 + Math.floor(Math.random() * 500) : 140
      debounceTimer = setTimeout(() => {
        const list = Array.from(pending)
        const isRemote = pendingRemote
        pending.clear()
        pendingRemote = false
        debounceTimer = null
        if (list.length > 0) cbRef.current(list, { isRemote })
      }, delay)
    }

    window.addEventListener(ORG_SYNC_EVENT, handler)
    return () => {
      window.removeEventListener(ORG_SYNC_EVENT, handler)
      if (debounceTimer) clearTimeout(debounceTimer)
    }
  }, [orgId, scopesKey])
}
