/**
 * Client Directory Management
 * Allows Staff, Members, Admins, and Owners to save, manage, and pick reusable client information.
 * Fully synchronized with Supabase database cloud.
 */

import { api, invalidateProjectListCache, tokenStore } from './api'

export interface ClientContactPerson {
  id: string
  name: string
  phone: string
  email?: string
  designation?: string
  visible?: boolean
}

export interface QuotationExtraField {
  id: string
  label: string
  value: string
  values?: string[]
  visible?: boolean
  visible_values?: boolean[]
}

/**
 * Returns all active visible values for an extra field row.
 */
export function getVisibleFieldValues(field: QuotationExtraField): string[] {
  if (field.visible === false) return []
  const valuesWithContent = Array.isArray(field.values) ? field.values.filter((v) => v && v.trim()) : []
  const all = valuesWithContent.length > 0
    ? valuesWithContent
    : (field.value?.trim() ? [field.value.trim()] : [])

  const visList = field.visible_values || []
  return all.filter((val, idx) => {
    if (!val || !val.trim()) return false
    return visList[idx] !== false
  })
}

export interface SavedClient {
  id: string
  name: string
  address: string
  gst?: string
  delivery?: string
  kind_att?: string
  contact?: string
  email?: string
  subject?: string
  contacts?: ClientContactPerson[]
  extra_fields?: QuotationExtraField[]
  profit_margin_pct?: number // Custom profit margin % set by Owner/Admin (hidden from staff)
  include_full_proposal?: boolean // Client-wise preference for 5-page technical proposal
  default_quotation_mode?: 'set_wise' | 'unit_wise' // Client default PDF presentation format
  default_include_installation?: boolean // Client preference: Installation required (Yes / No)
  referral_source?: string // Where the client came from (referral / lead source)
  shared_with?: string[] // Staff usernames or ['all'] that owner has shared client with
  created_by?: string
  created_by_role?: string
  created_at?: string
  updated_at?: string
}

const STORAGE_PREFIX = 'examcalc_saved_clients'

export const DEFAULT_CLIENTS: SavedClient[] = []

// In-memory fallback for Node test environments or when storage is unavailable
const memoryStorage = new Map<string, string>()

function getStoreItem(key: string): string | null {
  if (typeof window !== 'undefined' && window.localStorage) {
    try {
      const val = localStorage.getItem(key)
      if (val !== null) return val
    } catch {
      /* ignore */
    }
  }
  return memoryStorage.get(key) || null
}

function setStoreItem(key: string, value: string): void {
  if (typeof window !== 'undefined' && window.localStorage) {
    try {
      localStorage.setItem(key, value)
    } catch {
      /* ignore */
    }
  }
  memoryStorage.set(key, value)
}

function dispatchClientsUpdated(list: SavedClient[]): void {
  if (typeof window !== 'undefined' && typeof window.dispatchEvent === 'function') {
    try {
      window.dispatchEvent(new CustomEvent('examcalc:clients-updated', { detail: { clients: list } }))
    } catch {
      /* ignore */
    }
  }
}

function getStorageKey(orgId?: string): string {
  return orgId ? `${STORAGE_PREFIX}_${orgId}` : STORAGE_PREFIX
}

const PREFS_STORAGE_PREFIX = 'examcalc_client_prefs'

interface LocalClientPref {
  default_include_installation?: boolean
  include_full_proposal?: boolean
  default_quotation_mode?: 'set_wise' | 'unit_wise'
  referral_source?: string
}

function getPrefsStorageKey(orgId?: string): string {
  return orgId ? `${PREFS_STORAGE_PREFIX}_${orgId}` : PREFS_STORAGE_PREFIX
}

function readLocalClientPrefs(orgId?: string): Record<string, LocalClientPref> {
  try {
    const raw = getStoreItem(getPrefsStorageKey(orgId)) || (orgId ? getStoreItem(PREFS_STORAGE_PREFIX) : null)
    if (!raw) return {}
    const parsed = JSON.parse(raw)
    return parsed && typeof parsed === 'object' ? parsed : {}
  } catch {
    return {}
  }
}

function recordLocalClientPref(client: Pick<SavedClient, 'id' | 'name' | 'default_include_installation' | 'include_full_proposal' | 'default_quotation_mode' | 'referral_source'>, orgId?: string): void {
  const pref: LocalClientPref = {}
  if (client.default_include_installation !== undefined) {
    pref.default_include_installation = Boolean(client.default_include_installation)
  }
  if (client.include_full_proposal !== undefined) {
    pref.include_full_proposal = Boolean(client.include_full_proposal)
  }
  if (client.default_quotation_mode === 'unit_wise' || client.default_quotation_mode === 'set_wise') {
    pref.default_quotation_mode = client.default_quotation_mode
  }
  if (client.referral_source !== undefined) {
    pref.referral_source = client.referral_source
  }
  if (Object.keys(pref).length === 0) return

  const key = getPrefsStorageKey(orgId)
  const map = readLocalClientPrefs(orgId)
  if (client.id) map[`id:${client.id}`] = { ...(map[`id:${client.id}`] || {}), ...pref }
  const normName = (client.name || '').trim().toLowerCase()
  if (normName) map[`name:${normName}`] = { ...(map[`name:${normName}`] || {}), ...pref }

  const serialized = JSON.stringify(map)
  setStoreItem(key, serialized)
  if (orgId) setStoreItem(PREFS_STORAGE_PREFIX, serialized)
}

/**
 * Resolves the display client name for a quotation project from its client_info,
 * saved client directory (by client_id), or legacy raw inputs.
 */
export function resolveProjectClientName(
  project: { summary?: any; inputs?: Record<string, any>; client_id?: string } | null | undefined,
  orgId?: string,
  preloadedClients?: SavedClient[],
): string {
  if (!project) return ''
  const buyer = String(project.summary?.client_info?.buyer_name || '').trim()
  if (buyer) return buyer

  const clientId = String(
    project.summary?.client_id ||
    project.summary?.client_info?.client_id ||
    project.client_id ||
    '',
  ).trim()
  if (clientId) {
    try {
      const pool = Array.isArray(preloadedClients) && preloadedClients.length > 0
        ? preloadedClients
        : getSavedClients(orgId)
      const matched = pool.find((c) => c.id === clientId) || (preloadedClients ? getSavedClients(orgId).find((c) => c.id === clientId) : undefined)
      if (matched?.name) return matched.name.trim()
    } catch {}
  }

  const clientInfoName = String(project.summary?.client_info?.client_name || '').trim()
  if (clientInfoName) return clientInfoName

  const rawInputs = project.inputs as Record<string, any> | undefined
  const inputBuyer = rawInputs?.['buyer_name'] || rawInputs?.['client_name']
  if (typeof inputBuyer === 'string' && inputBuyer.trim()) return inputBuyer.trim()

  return ''
}

/**
 * Retrieves all saved clients for the given organisation.
 * Automatically purges any legacy hardcoded demo clients.
 */
export function getSavedClients(orgId?: string): SavedClient[] {
  const key = getStorageKey(orgId)
  try {
    const raw = getStoreItem(key) || (orgId ? getStoreItem(STORAGE_PREFIX) : null)
    if (!raw) {
      setStoreItem(key, JSON.stringify([]))
      return []
    }
    const parsed = JSON.parse(raw)
    if (Array.isArray(parsed)) {
      // Purge any legacy demo clients or auto-harvested phantom clients
      const cleaned = parsed.filter(
        (c) =>
          c &&
          !c.id?.startsWith('client_harvest_') &&
          c.created_by !== 'project' &&
          c.id !== 'client_patil_group' &&
          c.id !== 'client_tata_projects' &&
          c.id !== 'client_l_and_t' &&
          c.created_by !== 'system' &&
          c.name?.trim().toLowerCase() !== 'patil group' &&
          c.name?.trim().toLowerCase() !== 'tata projects limited' &&
          c.name?.trim().toLowerCase() !== 'larsen & toubro limited' &&
          c.name?.trim().toLowerCase() !== 'unnamed client'
      )
      if (cleaned.length !== parsed.length) {
        setStoreItem(key, JSON.stringify(cleaned))
        if (orgId) setStoreItem(STORAGE_PREFIX, JSON.stringify(cleaned))
      }
      return cleaned
    }
    return []
  } catch (err) {
    console.error('Failed to read saved clients:', err)
    return []
  }
}

/**
 * Saves a new client or updates an existing client.
 * Accessible to Staff, Admin, and Owner.
 */
export function saveClientToDirectory(
  clientData: Omit<SavedClient, 'id'> & { id?: string },
  orgId?: string,
  username?: string,
  role?: string,
): SavedClient {
  const list = [...getSavedClients(orgId)]
  const key = getStorageKey(orgId)
  const now = new Date().toISOString()
  const authorRole = role || (username === 'owner' ? 'owner' : username === 'admin' ? 'admin' : 'staff')
  const normName = (clientData.name || '').trim().toLowerCase()
  const normGst = (clientData.gst || '').trim().toLowerCase()

  // Strict collision check: If client with same Name or GST already exists and is owned by another staff member
  const existingDup = list.find((c) => {
    if (clientData.id && c.id === clientData.id) return false
    const matchName = normName && c.name && c.name.trim().toLowerCase() === normName
    const matchGst = normGst && c.gst && c.gst.trim().toLowerCase() === normGst
    return Boolean(matchName || matchGst)
  })

  if (existingDup && authorRole !== 'owner' && authorRole !== 'admin') {
    const isOwnerOrCreator = existingDup.created_by === username || existingDup.created_by === 'user'
    const isShared = Array.isArray(existingDup.shared_with) && (existingDup.shared_with.includes(username || '') || existingDup.shared_with.includes('all'))
    if (!isOwnerOrCreator && !isShared) {
      throw new Error('Client already exists')
    }
  }

  let savedItem: SavedClient

  if (clientData.id) {
    // Update existing
    const idx = list.findIndex((c) => c.id === clientData.id)
    if (idx >= 0) {
      const target = list[idx]
      if (authorRole !== 'owner' && authorRole !== 'admin') {
        const isOwnerOrCreator = target.created_by === username || target.created_by === 'user'
        const isShared = Array.isArray(target.shared_with) && (target.shared_with.includes(username || '') || target.shared_with.includes('all'))
        if (!isOwnerOrCreator && !isShared) {
          throw new Error('Client already exists')
        }
      }
      savedItem = {
        ...target,
        ...clientData,
        id: clientData.id,
        updated_at: now,
      }
      list[idx] = savedItem
    } else {
      savedItem = {
        ...clientData,
        id: clientData.id,
        created_by: username || 'user',
        created_by_role: authorRole,
        created_at: now,
        updated_at: now,
      }
      list.push(savedItem)
    }
  } else {
    // Check if duplicate name already exists (case-insensitive)
    const existingIdx = list.findIndex(
      (c) => c.name.trim().toLowerCase() === normName,
    )
    if (existingIdx >= 0) {
      const target = list[existingIdx]
      if (authorRole !== 'owner' && authorRole !== 'admin') {
        const isOwnerOrCreator = target.created_by === username || target.created_by === 'user'
        const isShared = Array.isArray(target.shared_with) && (target.shared_with.includes(username || '') || target.shared_with.includes('all'))
        if (!isOwnerOrCreator && !isShared) {
          throw new Error('Client already exists')
        }
      }
      savedItem = {
        ...target,
        ...clientData,
        id: list[existingIdx].id,
        updated_at: now,
      }
      list[existingIdx] = savedItem
    } else {
      const newId = (typeof crypto !== 'undefined' && crypto.randomUUID)
        ? `client_${crypto.randomUUID()}`
        : `client_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`
      savedItem = {
        ...clientData,
        id: newId,
        created_by: username || 'user',
        created_by_role: authorRole,
        created_at: now,
        updated_at: now,
      }
      list.unshift(savedItem)
    }
  }

  try {
    recordLocalClientPref(savedItem, orgId)
    const serialized = JSON.stringify(list)
    setStoreItem(key, serialized)
    if (orgId) {
      setStoreItem(STORAGE_PREFIX, serialized)
    }
    dispatchClientsUpdated(list)

    // Synchronize to Supabase cloud in background
    const activeToken = tokenStore.get()
    if (activeToken && orgId) {
      api.clientUpsert(activeToken, orgId, savedItem).catch((err) => {
        console.warn('Supabase client sync error:', err)
      })
    }
  } catch (err) {
    console.error('Failed to save client to directory:', err)
  }

  return savedItem
}

/**
 * Async version of saveClientToDirectory that strictly validates against the Supabase server RPC first.
 */
export async function saveClientToDirectoryAsync(
  clientData: Omit<SavedClient, 'id'> & { id?: string },
  orgId?: string,
  username?: string,
  role?: string,
): Promise<SavedClient> {
  const activeToken = tokenStore.get()
  const authorRole = role || (username === 'owner' ? 'owner' : username === 'admin' ? 'admin' : 'staff')
  const normName = (clientData.name || '').trim().toLowerCase()
  const normGst = (clientData.gst || '').trim().toLowerCase()

  // 1. Local pre-validation
  const list = [...getSavedClients(orgId)]
  const existingDup = list.find((c) => {
    if (clientData.id && c.id === clientData.id) return false
    const matchName = normName && c.name && c.name.trim().toLowerCase() === normName
    const matchGst = normGst && c.gst && c.gst.trim().toLowerCase() === normGst
    return Boolean(matchName || matchGst)
  })

  if (existingDup && authorRole !== 'owner' && authorRole !== 'admin') {
    const isOwnerOrCreator = existingDup.created_by === username || existingDup.created_by === 'user'
    const isShared = Array.isArray(existingDup.shared_with) && (existingDup.shared_with.includes(username || '') || existingDup.shared_with.includes('all'))
    if (!isOwnerOrCreator && !isShared) {
      throw new Error('Client already exists')
    }
  }

  // Reuse existing ID if client with same name or GST already exists to prevent duplicates
  const clientDataToSave = {
    ...clientData,
    id: clientData.id || existingDup?.id,
  }

  // 2. Server-side validation via RPC if online
  if (activeToken && orgId) {
    try {
      const serverRes = await api.clientUpsert(activeToken, orgId, clientDataToSave)
      if (serverRes && typeof serverRes === 'object' && serverRes.id) {
        clientDataToSave.id = serverRes.id
      }
      invalidateClientsFetchCache(orgId)
      invalidateProjectListCache(orgId)
    } catch (err: any) {
      if (/Client already exists/i.test(err?.message || '')) {
        throw new Error('Client already exists')
      }
      throw err
    }
  }

  // 3. Save to local storage
  return saveClientToDirectory(clientDataToSave, orgId, username, role)
}

/**
 * In-memory dedup/TTL cache for Supabase client_list fetches (cleared on mutation/logout).
 */
const clientsFetchMemCache = new Map<string, { ts: number; promise: Promise<SavedClient[]> }>()
const CLIENTS_FETCH_TTL_MS = 60_000

export function invalidateClientsFetchCache(orgId?: string): void {
  if (!orgId) {
    clientsFetchMemCache.clear()
    return
  }
  const suffix = `:${orgId}`
  for (const key of clientsFetchMemCache.keys()) {
    if (key.endsWith(suffix)) clientsFetchMemCache.delete(key)
  }
}

/**
 * Fetches latest clients from Supabase cloud database and updates local cache.
 */
export async function fetchClientsFromSupabase(token?: string, orgId?: string, forceRefresh = false): Promise<SavedClient[]> {
  const activeToken = token || tokenStore.get()
  if (!activeToken || !orgId) return getSavedClients(orgId)

  const cacheKey = `${activeToken}:${orgId}`
  const existing = !forceRefresh ? clientsFetchMemCache.get(cacheKey) : undefined
  if (existing && Date.now() - existing.ts < CLIENTS_FETCH_TTL_MS) {
    return existing.promise
  }

  const promise = (async () => {
    try {
      const prevLocalList = getSavedClients(orgId)
      const prevById = new Map(prevLocalList.map((c) => [c.id, c]))
      const localPrefs = readLocalClientPrefs(orgId)
      const list = await api.clientList(activeToken, orgId)
      if (Array.isArray(list)) {
        const cleaned = list.filter(
          (c) =>
            c &&
            !c.id?.startsWith('client_harvest_') &&
            c.created_by !== 'project' &&
            c.id !== 'client_patil_group' &&
            c.id !== 'client_tata_projects' &&
            c.id !== 'client_l_and_t' &&
            c.created_by !== 'system' &&
            c.name?.trim().toLowerCase() !== 'patil group' &&
            c.name?.trim().toLowerCase() !== 'tata projects limited' &&
            c.name?.trim().toLowerCase() !== 'larsen & toubro limited' &&
            c.name?.trim().toLowerCase() !== 'unnamed client'
        ).map((c) => {
          const prev = prevById.get(c.id)
          const pref = localPrefs[`id:${c.id}`] || localPrefs[`name:${(c.name || '').trim().toLowerCase()}`]
          return {
            ...c,
            default_include_installation:
              c.default_include_installation !== undefined
                ? Boolean(c.default_include_installation)
                : pref?.default_include_installation !== undefined
                ? Boolean(pref.default_include_installation)
                : prev?.default_include_installation,
            include_full_proposal:
              c.include_full_proposal !== undefined
                ? Boolean(c.include_full_proposal)
                : pref?.include_full_proposal !== undefined
                ? Boolean(pref.include_full_proposal)
                : prev?.include_full_proposal,
            default_quotation_mode:
              c.default_quotation_mode === 'unit_wise' || c.default_quotation_mode === 'set_wise'
                ? c.default_quotation_mode
                : (pref?.default_quotation_mode || prev?.default_quotation_mode),
            referral_source:
              c.referral_source !== undefined && c.referral_source !== null
                ? String(c.referral_source)
                : (pref?.referral_source !== undefined ? pref.referral_source : prev?.referral_source),
          }
        })
        const key = getStorageKey(orgId)
        const serialized = JSON.stringify(cleaned)
        setStoreItem(key, serialized)
        if (orgId) setStoreItem(STORAGE_PREFIX, serialized)
        dispatchClientsUpdated(cleaned)
        return cleaned
      }
    } catch (err) {
      clientsFetchMemCache.delete(cacheKey)
      console.warn('Failed to fetch clients from Supabase:', err)
    }
    return getSavedClients(orgId)
  })()

  clientsFetchMemCache.set(cacheKey, { ts: Date.now(), promise })
  return promise
}

/**
 * Determines whether a user with given username, role, and userId can view a client.
 * Rules:
 * - Owner and Admins can view ALL clients.
 * - Staff members can view:
 *   1) Clients created by themselves (c.created_by === username or userId).
 *   2) Clients shared with them by owner/admin (c.shared_with includes username, userId, or 'all').
 *   Clients not created by or shared with that staff member are strictly hidden.
 */
export function canUserViewClient(client: SavedClient, username?: string, role?: string, userId?: string): boolean {
  const normRole = (role || '').toLowerCase()
  const isOwnerOrAdmin = normRole === 'owner' || normRole === 'admin' || username === 'owner' || username === 'admin'
  if (isOwnerOrAdmin) return true

  if (!username && !userId) return false
  const userClean = (username || '').toLowerCase()
  const idClean = (userId || '').toLowerCase()

  // 1. Staff can view if they created the client
  const createdBy = (client.created_by || '').toLowerCase()
  if (userClean && createdBy === userClean) return true
  if (idClean && createdBy === idClean) return true

  // 2. Staff can view if the owner/admin shared access with them
  if (client.shared_with && Array.isArray(client.shared_with)) {
    return client.shared_with.some((u) => {
      const uClean = (u || '').trim().toLowerCase()
      return (
        uClean === 'all' ||
        uClean === '*' ||
        (userClean && uClean === userClean) ||
        (idClean && uClean === idClean)
      )
    })
  }

  return false
}

/**
 * Returns the client's configured profit margin percentage if set by owner.
 * Fallback to default 25%.
 */
export function getClientProfitMargin(client?: SavedClient | null): number {
  if (client && client.profit_margin_pct !== undefined && typeof client.profit_margin_pct === 'number' && !isNaN(client.profit_margin_pct)) {
    return client.profit_margin_pct
  }
  return 25
}

/**
 * Filters the list of clients according to user role & creator isolation.
 */
export function getVisibleClientsForUser(clients: SavedClient[], username?: string, role?: string, userId?: string): SavedClient[] {
  return (clients || []).filter((c) => canUserViewClient(c, username, role, userId))
}

/**
 * Deletes a client from the directory.
 */
export function deleteClientFromDirectory(clientId: string, orgId?: string): boolean {
  const list = getSavedClients(orgId) || []
  const key = getStorageKey(orgId)
  const next = list.filter((c) => c.id !== clientId)

  try {
    const serialized = JSON.stringify(next)
    setStoreItem(key, serialized)
    if (orgId) {
      setStoreItem(STORAGE_PREFIX, serialized)
    }
    dispatchClientsUpdated(next)

    // Synchronize deletion to Supabase cloud in background
    const activeToken = tokenStore.get()
    if (activeToken && orgId) {
      api.clientDelete(activeToken, orgId, clientId).catch((err) => {
        console.warn('Supabase client delete error:', err)
      })
    }

    return true
  } catch (err) {
    console.error('Failed to delete client:', err)
    return false
  }
}

/**
 * Harvests clients from existing projects so historical clients are automatically saved in the directory.
 */
export function harvestClientsFromProjects(_projects: any[], _orgId?: string): number {
  return 0
}

/**
 * Merges a client's configured shared_with list (e.g. ['staffB'] or ['all']) with any existing
 * quotation shared_with list so quotations created/linked for that client auto-share seamlessly.
 */
export function mergeClientSharedWith(
  clientSharedWith?: string[] | null,
  existingSharedWith?: string[] | null,
): string[] {
  const seen = new Set<string>()
  for (const list of [existingSharedWith, clientSharedWith]) {
    if (!Array.isArray(list)) continue
    for (const item of list) {
      const clean = String(item || '').trim()
      if (clean) seen.add(clean)
    }
  }
  return Array.from(seen)
}

/**
 * Checks if a quotation's shared_with list grants access to a given staff username / user_id
 * (including wildcard 'all').
 */
export function isQuotationSharedWithUser(
  sharedWith: string[] | undefined | null,
  username?: string | null,
  userId?: string | null,
): boolean {
  if (!Array.isArray(sharedWith) || sharedWith.length === 0) return false
  const uLower = (username || '').trim().toLowerCase()
  const idLower = (userId || '').trim().toLowerCase()
  return sharedWith.some((entry) => {
    const clean = String(entry || '').trim().replace(/^@+/, '').toLowerCase()
    return (
      clean === 'all' ||
      clean === '*' ||
      (Boolean(uLower) && clean === uLower) ||
      (Boolean(idLower) && clean === idLower)
    )
  })
}

/**
 * Checks whether a project is shared with the caller directly (summary.shared_with)
 * OR via the client it belongs to (clients.shared_with matched by client_id or buyer_name).
 */
export function isProjectSharedWithUser(
  project: { summary?: any; shared_with?: string[] } | null | undefined,
  savedClients: SavedClient[] | undefined | null,
  username?: string | null,
  userId?: string | null,
): boolean {
  if (!project) return false
  const quoteShared = (project.summary?.shared_with || project.shared_with) as string[] | undefined
  if (isQuotationSharedWithUser(quoteShared, username, userId)) return true
  if (!Array.isArray(savedClients) || savedClients.length === 0) return false

  const cId = String(project.summary?.client_id || project.summary?.client_info?.client_id || '').trim()
  const buyerName = String(project.summary?.client_info?.buyer_name || '').trim().toLowerCase()
  const linked =
    (cId ? savedClients.find((c) => c.id === cId) : undefined) ||
    (buyerName ? savedClients.find((c) => (c.name || '').trim().toLowerCase() === buyerName) : undefined)

  return Boolean(linked && isQuotationSharedWithUser(linked.shared_with, username, userId))
}

/**
 * Counts distinct human entries in a shared_with list (ignores UUID duplicates paired with usernames).
 */
export function countUniqueSharedStaff(sharedWith?: string[] | null): number {
  if (!Array.isArray(sharedWith) || sharedWith.length === 0) return 0
  if (sharedWith.includes('all')) return 1
  const uuidRe = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i
  const names = sharedWith.filter((s) => s && !uuidRe.test(s.trim()))
  return names.length > 0 ? new Set(names.map((s) => s.toLowerCase())).size : new Set(sharedWith).size
}

/**
 * Collects effective shared_with entries from a project and its linked client (if any).
 */
export function getEffectiveProjectSharedWith(
  project: { summary?: any; shared_with?: string[] } | null | undefined,
  savedClients?: SavedClient[] | null,
): string[] {
  if (!project) return []
  const quoteShared = (project.summary?.shared_with || project.shared_with) as string[] | undefined
  if (!Array.isArray(savedClients) || savedClients.length === 0) {
    return Array.isArray(quoteShared) ? quoteShared : []
  }
  const cId = String(project.summary?.client_id || project.summary?.client_info?.client_id || '').trim()
  const buyerName = String(project.summary?.client_info?.buyer_name || '').trim().toLowerCase()
  const linked =
    (cId ? savedClients.find((c) => c.id === cId) : undefined) ||
    (buyerName ? savedClients.find((c) => (c.name || '').trim().toLowerCase() === buyerName) : undefined)
  return mergeClientSharedWith(linked?.shared_with, quoteShared)
}

/**
 * Resolves human-readable staff usernames from a shared_with array (translating UUIDs via org members).
 */
export function resolveSharedStaffNames(
  sharedWith?: string[] | null,
  members?: Array<{ user_id?: string; username?: string }> | null,
): { isAll: boolean; names: string[]; label: string } {
  if (!Array.isArray(sharedWith) || sharedWith.length === 0) {
    return { isAll: false, names: [], label: '' }
  }
  const normalized = sharedWith.map((s) => String(s || '').trim()).filter(Boolean)
  if (normalized.some((s) => s.toLowerCase() === 'all' || s === '*')) {
    return { isAll: true, names: [], label: 'All Staff' }
  }
  const idToName = new Map<string, string>()
  if (Array.isArray(members)) {
    for (const m of members) {
      if (m?.user_id && m?.username) idToName.set(String(m.user_id).toLowerCase(), m.username)
    }
  }
  const uuidRe = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i
  const seenLower = new Set<string>()
  const names: string[] = []
  for (const raw of normalized) {
    const resolved = idToName.get(raw.toLowerCase()) || raw
    if (uuidRe.test(resolved)) continue
    const low = resolved.toLowerCase()
    if (!seenLower.has(low)) {
      seenLower.add(low)
      names.push(resolved)
    }
  }
  return {
    isAll: false,
    names,
    label: names.length > 0 ? names.map((n) => `@${n}`).join(', ') : '',
  }
}

export function resolveProjectReferralSource(
  project: { summary?: any } | null | undefined,
  savedClients?: SavedClient[] | null,
): string {
  const clientInfo = project?.summary?.client_info
  const direct = String(clientInfo?.referral_source || project?.summary?.referral_source || '').trim()
  const cid = String(project?.summary?.client_id || clientInfo?.client_id || '').trim()
  const cname = String(clientInfo?.buyer_name || project?.summary?.client_name || '').trim().toLowerCase()
  const matched = (savedClients || []).find(
    (c) => (cid && c.id === cid) || (cname && c.name?.trim().toLowerCase() === cname),
  )
  return String(matched?.referral_source || direct || '').trim()
}

/**
 * Removes all locally cached client directory entries (called on logout/session expiry for shared workstations).
 */
export function clearClientDirectoryCache(): void {
  clientsFetchMemCache.clear()
  for (const key of Array.from(memoryStorage.keys())) {
    if (key.startsWith(STORAGE_PREFIX) || key.startsWith(PREFS_STORAGE_PREFIX)) {
      memoryStorage.delete(key)
    }
  }
  if (typeof window !== 'undefined' && window.localStorage) {
    try {
      const toRemove: string[] = []
      for (let i = 0; i < localStorage.length; i++) {
        const k = localStorage.key(i)
        if (k && (k.startsWith(STORAGE_PREFIX) || k.startsWith(PREFS_STORAGE_PREFIX))) toRemove.push(k)
      }
      for (const k of toRemove) localStorage.removeItem(k)
    } catch {
      /* ignore */
    }
  }
}
