import { createClient, SupabaseClient } from '@supabase/supabase-js'
import type { Overrides } from './engine'
import type { SupaConfig } from './config'
import {
  emitOrgSync,
  getActiveSyncOrgId,
  getClientTabId,
  OrgSyncCursor,
  OrgSyncScope,
  registerOrgSyncBridge,
} from './orgSync'

export interface User {
  user_id: string
  username: string
  email?: string
  must_change_password?: boolean
}
export interface Session extends User {
  token: string
}
export interface Org {
  id: string
  name: string
  code: string
  code_rotated_at?: string
  role: string
  current_template_version?: number
  members?: number
}
export type OrgRole = 'owner' | 'admin' | 'office' | 'member' | 'viewer' | 'floor_operator'

export interface OrgJoinResult {
  id: string
  name: string
  status: 'pending' | 'active'
  message?: string
  code?: string
  role?: string
  current_template_version?: number
}

export interface OrgJoinRequest {
  id: string
  user_id: string
  username: string
  status: 'pending' | 'approved' | 'rejected'
  created_at: string
}

export interface Member {
  id?: string
  user_id?: string
  username: string
  email?: string
  role: OrgRole
  joined_at: string
}

export type ProjectStatus =
  | 'quoted'
  | 'negotiating'
  | 'won'
  | 'pending_order'
  | 'manufacturing'
  | 'ready'
  | 'on_hold'
  | 'cancelled'
  | 'dispatched'
  | 'completed'
  | 'loss'
  | 'approved'
  | 'lost'
  | 'archived'
  | 'draft'

export type OrderVendorKind = 'fitter' | 'transporter' | 'color'

export interface OrderVendor {
  id: string
  org_id?: string
  kind: OrderVendorKind
  name: string
  phone?: string
  created_at?: string
}

export interface ProjectRevision {
  id: string
  revision_num: number
  name: string
  template_version: number
  total: number | null
  note?: string | null
  summary?: any
  changes?: any[]
  saved_by: string | null
  created_at: string
  verification_signature?: string
}

export interface ProjectEditLock {
  user_id: string
  username: string
  locked_at: string
  expires_at: string
  is_mine?: boolean
}

export interface OrgActiveLockRow extends ProjectEditLock {
  project_id: string
}

export function mergeProjectLocks(list: Project[], locks: OrgActiveLockRow[]): Project[] {
  if (!Array.isArray(list) || list.length === 0) return list
  const byProjId = new Map<string, OrgActiveLockRow>()
  for (const lk of locks || []) {
    if (lk?.project_id) byProjId.set(lk.project_id, lk)
  }
  let anyChanged = false
  const next = list.map((p) => {
    const fresh = byProjId.get(p.id) || null
    const prev = p.active_lock || null
    const same =
      (!fresh && !prev) ||
      (Boolean(fresh && prev) &&
        fresh!.user_id === prev!.user_id &&
        Boolean(fresh!.is_mine) === Boolean(prev!.is_mine) &&
        fresh!.locked_at === prev!.locked_at)
    if (same) return p
    anyChanged = true
    return { ...p, active_lock: fresh }
  })
  return anyChanged ? next : list
}

export interface ProjectLockResult {
  acquired: boolean
  project_id: string
  locked_by_user_id?: string
  locked_by_username?: string
  locked_at?: string
  expires_at?: string
  is_mine?: boolean
}

export interface Project {
  id: string
  org_id?: string
  name: string
  status: ProjectStatus
  template_id: string | null
  template_version: number
  template_snapshot?: {
    template_id?: string
    version_num: number
    name: string
    definition?: any
    published_at?: string
  }
  inputs: Overrides
  formula_overrides: Record<string, string>
  total: number | null
  summary?: any
  verification_signature?: string
  active_lock?: ProjectEditLock | null
  is_archived: boolean
  shared_with?: string[]
  created_by: string | null
  updated_by: string | null
  created_at: string
  updated_at: string
  revisions?: ProjectRevision[]
}

// Backward compatibility interface
export type Calc = Project

export interface Template {
  id: string
  org_id: string
  version_num: number
  name: string
  description: string | null
  status: 'draft' | 'published'
  is_default: boolean
  definition: {
    version: number
    rates?: Record<string, number>
    dimensions?: Record<string, number>
    default_inputs?: Record<string, number>
    formula_overrides?: Record<string, string>
    [key: string]: any
  }
  created_by: string | null
  published_by: string | null
  published_at: string | null
  created_at: string
  updated_at: string
  project_count?: number
}

export interface QuotationVerificationResult {
  verified: boolean
  status: 'authentic' | 'tampered' | 'not_found'
  project_id?: string
  project_name?: string
  organisation?: string
  revision?: number
  server_total?: number
  claimed_total?: number
  updated_at?: string
  message: string
}

export interface ActivityItem {
  id: string
  project_id: string | null
  user_id: string | null
  user_name: string
  action: string
  details: Record<string, any>
  created_at: string
}

export interface OrgNotificationItem {
  id: string
  project_id: string | null
  user_id: string | null
  user_name: string
  action: string
  project_name: string
  project_status?: string | null
  order_no?: string
  qtn_no?: string
  details: Record<string, any>
  created_at: string
}

export interface OrgNotificationsResponse {
  seen_at: string | null
  cleared_before?: string | null
  dismissed_ids: string[]
  deleted_ids?: string[]
  items: OrgNotificationItem[]
}

export interface DashboardStats {
  total_projects: number
  active_projects: number
  pipeline_value: number
  current_template_version: number
  recent_projects: Array<{
    id: string
    name: string
    status: ProjectStatus
    template_version: number
    total: number | null
    updated_at: string
  }>
  recent_activity: ActivityItem[]
}

const TOKEN_KEY = 'examcalc.token'
const REMEMBER_KEY = 'examcalc.remember'
const EXPIRY_KEY = 'examcalc.token_exp'
const SESSION_MAX_AGE_MS = 12 * 3600 * 1000

// Strictly in-memory session caches (never persisted to localStorage/IndexedDB).
// Cleared immediately on logout or expired session via clearApiSessionCaches().
const worksheetsMemCache = new Map<
  string,
  Promise<{
    actual_workbook: any
    c2c_workbook: any
    named_constants: Record<string, number>
    metadata?: Record<string, { desc: string; category: string }>
  }>
>()
const projectListMemCache = new Map<string, { ts: number; promise: Promise<Project[]> }>()
const orgListMemCache = new Map<string, { ts: number; promise: Promise<Org[]> }>()
const orgMembersMemCache = new Map<string, { ts: number; promise: Promise<Member[]> }>()
const templateListMemCache = new Map<string, { ts: number; promise: Promise<Template[]> }>()
const dashboardStatsMemCache = new Map<string, { ts: number; promise: Promise<DashboardStats> }>()
const orgLocksMemCache = new Map<string, { ts: number; promise: Promise<OrgActiveLockRow[]> }>()
const cadDrawingsMemCache = new Map<string, { ts: number; promise: Promise<any[]> }>()
let cadRpcSupported: boolean | null = null
const CAD_CACHE_TTL_MS = 12000
const PROJECT_LIST_CACHE_TTL_MS = 60_000
const SHORT_MEM_CACHE_TTL_MS = 20_000
const LOCKS_CACHE_TTL_MS = 1_200
const slimListProjectIds = new Set<string>()
const projectOrgMap = new Map<string, string>()

export function clearApiSessionCaches() {
  worksheetsMemCache.clear()
  projectListMemCache.clear()
  orgListMemCache.clear()
  orgMembersMemCache.clear()
  templateListMemCache.clear()
  dashboardStatsMemCache.clear()
  orgLocksMemCache.clear()
  slimListProjectIds.clear()
  projectOrgMap.clear()
}

export function invalidateOrgMembersCache(orgId?: string) {
  if (!orgId) {
    orgMembersMemCache.clear()
    return
  }
  const suffix = `:${orgId}`
  for (const key of orgMembersMemCache.keys()) {
    if (key.endsWith(suffix)) orgMembersMemCache.delete(key)
  }
}

export function invalidateTemplateListCache(orgId?: string) {
  if (!orgId) {
    templateListMemCache.clear()
    return
  }
  const suffix = `:${orgId}`
  for (const key of templateListMemCache.keys()) {
    if (key.endsWith(suffix)) templateListMemCache.delete(key)
  }
}

export function invalidateProjectListCache(orgId?: string) {
  if (!orgId) {
    projectListMemCache.clear()
    dashboardStatsMemCache.clear()
    return
  }
  const needle = `:${orgId}`
  for (const key of projectListMemCache.keys()) {
    if (key.includes(`:${orgId}:`)) projectListMemCache.delete(key)
  }
  for (const key of dashboardStatsMemCache.keys()) {
    if (key.endsWith(needle)) dashboardStatsMemCache.delete(key)
  }
}

export const tokenStore = {
  get(): string | null {
    try {
      // 1. Session storage (highest precedence, expires when browser tab closes or after 12h)
      const sess = sessionStorage.getItem(TOKEN_KEY)
      if (sess) {
        const sessExp = Number(sessionStorage.getItem(EXPIRY_KEY) || '0')
        if (sessExp && Date.now() > sessExp) {
          this.clear()
          return null
        }
        return sess
      }

      // 2. Local storage if Remember Me was selected with valid expiry
      if (localStorage.getItem(REMEMBER_KEY) === 'true') {
        const exp = Number(localStorage.getItem(EXPIRY_KEY) || '0')
        if (!exp || Date.now() > exp) {
          this.clear()
          return null
        }
        return localStorage.getItem(TOKEN_KEY)
      }
      return null
    } catch {
      return null
    }
  },
  set(t: string, remember = false) {
    try {
      const exp = String(Date.now() + SESSION_MAX_AGE_MS)
      sessionStorage.setItem(TOKEN_KEY, t)
      sessionStorage.setItem(EXPIRY_KEY, exp)
      if (remember) {
        localStorage.setItem(REMEMBER_KEY, 'true')
        localStorage.setItem(TOKEN_KEY, t)
        localStorage.setItem(EXPIRY_KEY, exp)
      } else {
        localStorage.removeItem(REMEMBER_KEY)
        localStorage.removeItem(TOKEN_KEY)
        localStorage.removeItem(EXPIRY_KEY)
      }
    } catch {
      /* ignore */
    }
  },
  clear() {
    try {
      sessionStorage.removeItem(TOKEN_KEY)
      sessionStorage.removeItem(EXPIRY_KEY)
      localStorage.removeItem(TOKEN_KEY)
      localStorage.removeItem(REMEMBER_KEY)
      localStorage.removeItem(EXPIRY_KEY)
    } catch {
      /* ignore */
    }
  },
}

let client: SupabaseClient | null = null
let supaConfigRef: SupaConfig | null = null
export function initClient(cfg: SupaConfig) {
  supaConfigRef = { url: cfg.url.trim(), anonKey: cfg.anonKey.trim() }
  client = createClient(supaConfigRef.url, supaConfigRef.anonKey, {
    auth: { persistSession: false, autoRefreshToken: false },
  })
}
export function getSupabaseClient(): SupabaseClient | null {
  return client
}

registerOrgSyncBridge({
  getSupabaseClient,
  invalidateCaches: (orgId: string, scopes: OrgSyncScope[]) => {
    const s = new Set(scopes)
    if (s.has('projects') || s.has('clients')) {
      invalidateProjectListCache(orgId)
    }
    if (s.has('cad_drawings')) {
      for (const key of cadDrawingsMemCache.keys()) {
        if (key.endsWith(`:${orgId}`)) cadDrawingsMemCache.delete(key)
      }
    }
    if (s.has('locks')) {
      for (const key of orgLocksMemCache.keys()) {
        if (key.endsWith(`:${orgId}`)) orgLocksMemCache.delete(key)
      }
    }
    if (s.has('members') || s.has('org')) {
      invalidateOrgMembersCache(orgId)
      orgListMemCache.clear()
    }
    if (s.has('templates')) {
      invalidateTemplateListCache(orgId)
      worksheetsMemCache.clear()
    }
  },
  fetchSyncState: async (token: string, orgId: string) => {
    if (!client) return null
    return rpc<OrgSyncCursor>('org_sync_state', { p_token: token, p_org: orgId })
  },
})

async function rpc<T>(fn: string, args: Record<string, unknown>): Promise<T> {
  if (!client) throw new Error('Database is not configured.')
  const { data, error } = await client.rpc(fn, args)
  if (error) {
    if (/Could not find the function|schema cache/i.test(error.message)) {
      if (fn === 'org_admin_change_member_password') {
        throw new Error('Database function missing. Please run supabase/patch_admin_password_and_access.sql in your Supabase SQL editor to enable Admin Password Reset.')
      }
      throw new Error('Database tables are missing or schema outdated. Run supabase/schema.sql in Supabase SQL editor.')
    }
    throw new Error(error.message)
  }
  return data as T
}

export const api = {
  // ---- Auth
  signup: (username: string, password: string) =>
    rpc<Session>('app_signup', { p_username: username, p_password: password }),
  login: (username: string, password: string) =>
    rpc<Session>('app_login', { p_username: username, p_password: password }),
  me: (token: string) => rpc<User | null>('app_me', { p_token: token }),
  logout: (token: string) => rpc<void>('app_logout', { p_token: token }),
  updateProfile: (token: string, username?: string, password?: string, email?: string, currentPassword?: string) =>
    rpc<{ user_id: string; username: string; email?: string; must_change_password?: boolean }>('app_update_profile', {
      p_token: token,
      p_username: username?.trim() || null,
      p_password: password?.trim() || null,
      p_email: email?.trim() || null,
      p_current_password: currentPassword || null,
    }),

  // ---- Organisations
  orgCreate: async (token: string, name: string, bootstrapKey?: string) => {
    const res = await rpc<Org>('org_create', { p_token: token, p_name: name, p_bootstrap_key: bootstrapKey || null })
    orgListMemCache.clear()
    return res
  },
  orgJoin: async (token: string, code: string) => {
    const res = await rpc<OrgJoinResult>('org_join', { p_token: token, p_code: code })
    orgListMemCache.clear()
    return res
  },
  orgList: (token: string, forceRefresh = false) => {
    const cached = !forceRefresh ? orgListMemCache.get(token) : undefined
    if (cached && Date.now() - cached.ts < SHORT_MEM_CACHE_TTL_MS) {
      return cached.promise
    }
    const promise = rpc<Org[]>('org_list', { p_token: token }).catch((err) => {
      if (orgListMemCache.get(token)?.promise === promise) orgListMemCache.delete(token)
      throw err
    })
    orgListMemCache.set(token, { ts: Date.now(), promise })
    return promise
  },
  orgMembers: (token: string, org: string, forceRefresh = false) => {
    const cacheKey = `${token}:${org}`
    const cached = !forceRefresh ? orgMembersMemCache.get(cacheKey) : undefined
    if (cached && Date.now() - cached.ts < PROJECT_LIST_CACHE_TTL_MS) {
      return cached.promise
    }
    const promise = rpc<Member[]>('org_members_list', { p_token: token, p_org: org }).catch((err) => {
      if (orgMembersMemCache.get(cacheKey)?.promise === promise) orgMembersMemCache.delete(cacheKey)
      throw err
    })
    orgMembersMemCache.set(cacheKey, { ts: Date.now(), promise })
    return promise
  },
  orgUpdateRole: async (token: string, org: string, userId: string, role: string) => {
    const res = await rpc<void>('org_update_member_role', { p_token: token, p_org: org, p_user_id: userId, p_new_role: role })
    invalidateOrgMembersCache(org)
    emitOrgSync(org, ['members', 'org', 'activity'])
    return res
  },
  verifyPassword: (token: string, password: string) =>
    rpc<boolean>('app_verify_password', { p_token: token, p_password: password }),
  orgRemoveMember: async (token: string, org: string, userId: string) => {
    const res = await rpc<void>('org_remove_member', { p_token: token, p_org: org, p_user_id: userId })
    invalidateOrgMembersCache(org)
    emitOrgSync(org, ['members', 'org', 'activity'])
    return res
  },
  orgAdminChangeMemberPassword: async (
    token: string,
    org: string,
    userId: string,
    newPassword: string,
    adminPassword?: string,
  ) => {
    const res = await rpc<{ success: boolean; username: string; user_id: string }>('org_admin_change_member_password', {
      p_token: token,
      p_org: org,
      p_user_id: userId,
      p_new_password: newPassword,
      p_admin_password: adminPassword ?? null,
    })
    emitOrgSync(org, ['members', 'activity'])
    return res
  },
  orgLeave: async (token: string, org: string) => {
    const res = await rpc<void>('org_leave', { p_token: token, p_org: org })
    orgListMemCache.clear()
    invalidateOrgMembersCache(org)
    emitOrgSync(org, ['members', 'org'])
    return res
  },
  orgJoinRequests: (token: string, org: string) =>
    rpc<OrgJoinRequest[]>('org_join_requests_list', { p_token: token, p_org: org }),
  orgApproveJoinRequest: async (token: string, org: string, requestId: string, role = 'member') => {
    const res = await rpc<{ success: boolean; user_id: string; role: string }>('org_join_request_approve', {
      p_token: token,
      p_org: org,
      p_request_id: requestId,
      p_role: role,
    })
    invalidateOrgMembersCache(org)
    emitOrgSync(org, ['members', 'org', 'activity'])
    return res
  },
  orgRejectJoinRequest: async (token: string, org: string, requestId: string) => {
    const res = await rpc<{ success: boolean }>('org_join_request_reject', {
      p_token: token,
      p_org: org,
      p_request_id: requestId,
    })
    emitOrgSync(org, ['members', 'activity'])
    return res
  },
  orgRotateCode: async (token: string, org: string) => {
    const res = await rpc<{ code: string; code_rotated_at: string }>('org_rotate_code', {
      p_token: token,
      p_org: org,
    })
    emitOrgSync(org, ['org', 'activity'])
    return res
  },

  // ---- Templates
  templateList: (token: string, org: string, forceRefresh = false) => {
    const cacheKey = `${token}:${org}`
    const cached = !forceRefresh ? templateListMemCache.get(cacheKey) : undefined
    if (cached && Date.now() - cached.ts < PROJECT_LIST_CACHE_TTL_MS) {
      return cached.promise
    }
    const promise = rpc<Template[]>('template_list', { p_token: token, p_org: org }).catch((err) => {
      if (templateListMemCache.get(cacheKey)?.promise === promise) templateListMemCache.delete(cacheKey)
      throw err
    })
    templateListMemCache.set(cacheKey, { ts: Date.now(), promise })
    return promise
  },
  templateSaveDraft: async (
    token: string,
    org: string,
    name: string,
    description: string,
    definition: any,
    draftId?: string | null,
  ) => {
    const res = await rpc<{ id: string; version_num: number; status: string }>('template_save_draft', {
      p_token: token,
      p_org: org,
      p_name: name,
      p_description: description,
      p_definition: definition,
      p_draft_id: draftId ?? null,
    })
    invalidateTemplateListCache(org)
    emitOrgSync(org, ['templates'])
    return res
  },
  templatePublish: async (
    token: string,
    org: string,
    name: string,
    description: string,
    definition: any,
    draftId?: string | null,
  ) => {
    const res = await rpc<{ id: string; version_num: number; status: string; is_default: boolean }>('template_publish', {
      p_token: token,
      p_org: org,
      p_name: name,
      p_description: description,
      p_definition: definition,
      p_draft_id: draftId ?? null,
    })
    invalidateTemplateListCache(org)
    emitOrgSync(org, ['templates', 'org', 'activity'])
    return res
  },
  templateSetDefault: async (token: string, org: string, templateId: string) => {
    const res = await rpc<{ id: string; version_num: number; name: string; is_default: boolean }>('template_set_default', {
      p_token: token,
      p_org: org,
      p_template_id: templateId,
    })
    invalidateTemplateListCache(org)
    emitOrgSync(org, ['templates', 'org'])
    return res
  },
  templateDelete: async (token: string, org: string, templateId: string) => {
    const res = await rpc<{ id: string; version_num: number; deleted: boolean; promoted_version?: number | null }>('template_delete', {
      p_token: token,
      p_org: org,
      p_template_id: templateId,
    })
    invalidateTemplateListCache(org)
    emitOrgSync(org, ['templates'])
    return res
  },
  templateUpdate: async (
    token: string,
    org: string,
    templateId: string,
    name: string,
    description: string,
    definition: any,
  ) => {
    const res = await rpc<{ id: string; version_num: number; status: string; is_default: boolean }>('template_update', {
      p_token: token,
      p_org: org,
      p_template_id: templateId,
      p_name: name,
      p_description: description,
      p_definition: definition,
    })
    invalidateTemplateListCache(org)
    emitOrgSync(org, ['templates'])
    return res
  },

  // ---- Projects
  projectList: (token: string, org: string, includeArchived = false, forceRefresh = false) => {
    const cacheKey = `${token}:${org}:${includeArchived ? '1' : '0'}`
    const cached = !forceRefresh ? projectListMemCache.get(cacheKey) : undefined
    if (cached && Date.now() - cached.ts < PROJECT_LIST_CACHE_TTL_MS) {
      return cached.promise
    }
    const promise = rpc<Project[]>('project_list', {
      p_token: token,
      p_org: org,
      p_include_archived: includeArchived,
    })
      .then((rows) => {
        if (Array.isArray(rows)) {
          for (const row of rows) {
            if (row?.id) {
              projectOrgMap.set(row.id, org)
              if (!row.template_snapshot?.definition) {
                slimListProjectIds.add(row.id)
              }
            }
          }
        }
        return rows
      })
      .catch((err) => {
        if (projectListMemCache.get(cacheKey)?.promise === promise) {
          projectListMemCache.delete(cacheKey)
        }
        throw err
      })
    projectListMemCache.set(cacheKey, { ts: Date.now(), promise })
    return promise
  },
  projectGet: async (token: string, id: string) => {
    const proj = await rpc<Project>('project_get', { p_token: token, p_id: id })
    if (proj?.id) {
      slimListProjectIds.delete(proj.id)
      if (proj.org_id) projectOrgMap.set(proj.id, proj.org_id)
    }
    if (proj && typeof proj === 'object') {
      try {
        Object.defineProperty(proj, '__hydratedFull', { value: true, enumerable: false, configurable: true })
      } catch {}
    }
    return proj
  },
  projectAcquireLock: async (token: string, projectId: string) => {
    const res = await rpc<ProjectLockResult>('project_acquire_lock', {
      p_token: token,
      p_id: projectId,
      p_tab_id: getClientTabId(),
    })
    const targetOrg = projectOrgMap.get(projectId) || getActiveSyncOrgId()
    if (res?.acquired) {
      emitOrgSync(targetOrg, ['locks'])
    }
    return res
  },
  projectHeartbeatLock: (token: string, projectId: string) =>
    rpc<ProjectLockResult>('project_acquire_lock', {
      p_token: token,
      p_id: projectId,
      p_tab_id: getClientTabId(),
    }),
  projectReleaseLock: async (token: string, projectId?: string | null) => {
    const res = await rpc<{ released: boolean }>('project_release_lock', {
      p_token: token,
      p_id: projectId ?? null,
      p_tab_id: getClientTabId(),
    }).catch(() => ({ released: false }))
    const targetOrg = (projectId ? projectOrgMap.get(projectId) : null) || getActiveSyncOrgId()
    if (res?.released) {
      emitOrgSync(targetOrg, ['locks'])
    }
    return res
  },
  orgActiveLocks: (token: string, org: string, forceRefresh = false): Promise<OrgActiveLockRow[]> => {
    const cacheKey = `${token}:${org}`
    const cached = !forceRefresh ? orgLocksMemCache.get(cacheKey) : undefined
    if (cached && Date.now() - cached.ts < LOCKS_CACHE_TTL_MS) {
      return cached.promise
    }
    const promise = rpc<OrgActiveLockRow[]>('org_active_locks', { p_token: token, p_org: org })
      .then((rows) => (Array.isArray(rows) ? rows : []))
      .catch((err) => {
        if (orgLocksMemCache.get(cacheKey)?.promise === promise) orgLocksMemCache.delete(cacheKey)
        throw err
      })
    orgLocksMemCache.set(cacheKey, { ts: Date.now(), promise })
    return promise
  },
  projectReleaseLockKeepalive: (token: string, projectId?: string | null) => {
    if (!supaConfigRef?.url || !supaConfigRef?.anonKey || !token) return
    try {
      void fetch(`${supaConfigRef.url}/rest/v1/rpc/project_release_lock`, {
        method: 'POST',
        keepalive: true,
        headers: {
          apikey: supaConfigRef.anonKey,
          Authorization: `Bearer ${supaConfigRef.anonKey}`,
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({
          p_token: token,
          p_id: projectId ?? null,
          p_tab_id: getClientTabId(),
        }),
      })
    } catch {
      /* ignore keepalive errors on unload */
    }
  },
  orgSyncState: (token: string, org: string) =>
    rpc<OrgSyncCursor>('org_sync_state', { p_token: token, p_org: org }),
  projectCreate: async (
    token: string,
    org: string,
    name: string,
    templateId?: string | null,
    inputs: Overrides = {},
    formulaOverrides: Record<string, string> = {},
    total: number | null = null,
    summary: any = {},
  ) => {
    const res = await rpc<{ id: string; name: string; template_version: number }>('project_create', {
      p_token: token,
      p_org: org,
      p_name: name,
      p_template_id: templateId ?? null,
      p_inputs: inputs,
      p_formula_overrides: formulaOverrides,
      p_total: total,
      p_summary: summary,
    })
    invalidateProjectListCache(org)
    if (res?.id) projectOrgMap.set(res.id, org)
    emitOrgSync(org, ['projects', 'activity'])
    return res
  },
  projectUpdate: async (
    token: string,
    id: string,
    name: string,
    status: ProjectStatus = 'quoted',
    inputs: Overrides = {},
    formulaOverrides: Record<string, string> = {},
    total: number | null = null,
    summary: any = {},
    note?: string | null,
  ) => {
    let effFormulaOverrides = formulaOverrides
    let effSummary = summary
    if (slimListProjectIds.has(id)) {
      const hasRichPdfFields =
        summary &&
        (summary.proposal_specs !== undefined ||
          summary.body_items !== undefined ||
          summary.red_specs !== undefined ||
          summary.terms_list !== undefined)
      if (!hasRichPdfFields || Object.keys(formulaOverrides || {}).length === 0) {
        try {
          const full = await rpc<Project>('project_get', { p_token: token, p_id: id })
          if (Object.keys(formulaOverrides || {}).length === 0 && full?.formula_overrides) {
            effFormulaOverrides = full.formula_overrides
          }
          if (!hasRichPdfFields && full?.summary) {
            effSummary = {
              ...(full.summary.proposal_specs !== undefined ? { proposal_specs: full.summary.proposal_specs } : {}),
              ...(full.summary.body_items !== undefined ? { body_items: full.summary.body_items } : {}),
              ...(full.summary.red_specs !== undefined ? { red_specs: full.summary.red_specs } : {}),
              ...(full.summary.terms_list !== undefined ? { terms_list: full.summary.terms_list } : {}),
              ...(summary || {}),
            }
          }
          slimListProjectIds.delete(id)
        } catch {}
      }
    }
    const res = await rpc<void>('project_update', {
      p_token: token,
      p_id: id,
      p_name: name,
      p_status: status,
      p_inputs: inputs,
      p_formula_overrides: effFormulaOverrides,
      p_total: total,
      p_summary: effSummary,
      p_note: note ?? null,
    })
    invalidateProjectListCache()
    emitOrgSync(projectOrgMap.get(id) || getActiveSyncOrgId(), ['projects', 'activity'])
    return res
  },
  projectDuplicate: async (token: string, id: string, newName: string, useLatestTemplate = false) => {
    const res = await rpc<{ id: string; name: string; template_version: number }>('project_duplicate', {
      p_token: token,
      p_id: id,
      p_new_name: newName,
      p_use_latest_template: useLatestTemplate,
    })
    invalidateProjectListCache()
    const targetOrg = projectOrgMap.get(id) || getActiveSyncOrgId()
    if (res?.id && targetOrg) projectOrgMap.set(res.id, targetOrg)
    emitOrgSync(targetOrg, ['projects', 'activity'])
    return res
  },
  projectRecalculateTemplate: async (
    token: string,
    id: string,
    targetTemplateId: string,
    inputs: Overrides,
    formulaOverrides: Record<string, string>,
    total: number | null,
    summary: any,
  ) => {
    const res = await rpc<void>('project_recalculate_template', {
      p_token: token,
      p_id: id,
      p_target_template_id: targetTemplateId,
      p_inputs: inputs,
      p_formula_overrides: formulaOverrides,
      p_total: total,
      p_summary: summary,
    })
    invalidateProjectListCache()
    emitOrgSync(projectOrgMap.get(id) || getActiveSyncOrgId(), ['projects', 'activity'])
    return res
  },
  projectArchive: async (token: string, id: string, archive: boolean) => {
    const res = await rpc<void>('project_archive', { p_token: token, p_id: id, p_archive: archive })
    invalidateProjectListCache()
    emitOrgSync(projectOrgMap.get(id) || getActiveSyncOrgId(), ['projects', 'locks', 'activity'])
    return res
  },
  projectDelete: async (token: string, id: string) => {
    const res = await rpc<void>('project_delete', { p_token: token, p_id: id })
    invalidateProjectListCache()
    emitOrgSync(projectOrgMap.get(id) || getActiveSyncOrgId(), ['projects', 'locks', 'activity'])
    return res
  },
  projectVerifyQuotation: (projectId: string, revision?: number, claimedTotal?: number) =>
    rpc<QuotationVerificationResult>('project_verify_quotation', {
      p_project_id: projectId,
      p_revision: revision ?? null,
      p_claimed_total: claimedTotal ?? null,
    }),
  projectShare: async (token: string, id: string, sharedWith: string[]) => {
    const p = await api.projectGet(token, id)
    const nextSummary = { ...(p.summary || {}), shared_with: sharedWith }
    await api.projectUpdate(
      token,
      p.id,
      p.name,
      p.status,
      p.inputs,
      p.formula_overrides,
      p.total,
      nextSummary,
      `Shared with: ${sharedWith.join(', ') || 'None'}`,
    )
    return nextSummary
  },

  // Audit compatibility method aliases with strict role & token binding
  publishTemplate: (token: string, org: string, name: string, description: string, definition: any, draftId?: string | null) =>
    api.templatePublish(token, org, name, description, definition, draftId),
  rollbackTemplateToVersion: (token: string, org: string, templateId: string) =>
    api.templateSetDefault(token, org, templateId),
  deleteProject: (token: string, id: string) =>
    api.projectDelete(token, id),
  migrateProjectToTemplate: (token: string, id: string, targetTemplateId: string, inputs: Overrides, formulaOverrides: Record<string, string>, total: number | null, summary: any) =>
    api.projectRecalculateTemplate(token, id, targetTemplateId, inputs, formulaOverrides, total, summary),

  // ---- Server-Side Full Calculation Engine (Edge Function)
  // Sends inputs to the server, receives fully calculated Summary + system results.
  // ALL calculation happens on the server — frontend only displays results.
  serverCalculate: async (
    token: string,
    payload: {
      org_id?: string
      project_id?: string
      client_id?: string
      target_template_id?: string
      inputs: Overrides
      formula_overrides?: Record<string, string>
      template_defaults?: Record<string, number | null>
      profit_pct?: number
      discount_pct?: number
      include_installation?: boolean
      special_discount?: boolean
      extra_amount?: number
      systems?: Array<{
        name?: string
        quantity?: number
        unit?: string
        overrides?: Overrides
        formulaOverrides?: Record<string, string>
      }>
      active_system_idx?: number
      c2c_overrides?: Overrides
      c2c_formula_overrides?: Record<string, string>
    },
    orgId?: string
  ): Promise<{
    summary: any
    systems: any[]
    total_combined_bodies: number
    cleaned_overrides: Overrides
    computed_total: number
    special_discount?: boolean
    c2c_summary?: any
    c2c_systems?: any[]
    c2c_all_systems?: any
    c2c_profit?: number
    c2c_total?: number
    c2c_ratio?: number
  }> => {
    if (!client) throw new Error('Database is not configured.')
    const effectiveOrg = orgId || payload.org_id || ''
    const { data, error } = await client.functions.invoke('calculate', {
      body: { ...payload, org_id: effectiveOrg },
      headers: {
        Authorization: `Bearer ${token}`,
        ...(effectiveOrg ? { 'x-org-id': effectiveOrg } : {}),
      },
      signal: (payload as any)?._signal,
    })
    if (error) {
      let errMsg = error.message
      try {
        if ((error as any).context && typeof (error as any).context.json === 'function') {
          const body = await (error as any).context.json()
          if (body?.error) errMsg = body.error
        }
      } catch {}
      throw new Error(errMsg)
    }
    return data as any
  },

  // Legacy alias for backward compatibility
  calculateServer: async (
    token: string,
    payload: any,
    signal?: AbortSignal
  ): Promise<any> => {
    return api.serverCalculate(token, signal ? { ...payload, _signal: signal } : payload)
  },

  // ---- Server-Only Worksheets (Owner/Admin Only, deduplicated strictly in-memory)
  getFullWorksheets: (token: string, orgId: string): Promise<{
    actual_workbook: any
    c2c_workbook: any
    named_constants: Record<string, number>
    metadata?: Record<string, { desc: string; category: string }>
  }> => {
    const cacheKey = `${token}:${orgId}`
    const existing = worksheetsMemCache.get(cacheKey)
    if (existing) return existing

    const promise = (async () => {
      // 1. Authenticated Supabase Edge Function (Protected by owner/admin role validation)
      if (client) {
        try {
          const { data, error } = await client.functions.invoke('calculate', {
            body: { action: 'get_worksheets', org_id: orgId },
            headers: {
              Authorization: `Bearer ${token}`,
              'x-org-id': orgId,
            },
          })
          if (!error && data?.actual_workbook) {
            return data as any
          }
          if (error) {
            console.warn('Edge function get_worksheets error, worksheets unavailable:', error)
          }
        } catch (e) {
          console.warn('Edge function get_worksheets invoke failed, worksheets unavailable:', e)
        }
      }

      // No local or static fallback: worksheets come only from the authenticated edge function.
      throw new Error('Engineering worksheets could not be loaded. Please ensure you are logged in as Owner/Admin.')
    })().catch((err) => {
      if (worksheetsMemCache.get(cacheKey) === promise) {
        worksheetsMemCache.delete(cacheKey)
      }
      throw err
    })

    worksheetsMemCache.set(cacheKey, promise)
    return promise
  },

  getShearingSheet: async (
    token: string,
    orgId: string,
    projectId: string,
  ): Promise<{
    order_no?: string
    color?: string
    body_color?: string
    trolley_color?: string
    drive_color?: string
    systems: Array<{
      name: string
      setsQty: number
      modelSummaryStr: string
      hasBoxStiffener?: boolean
      hasShelfStiffener?: boolean
      hasDoorStiffener?: boolean
      sheet: any
      hardwareSheet?: any
    }>
  }> => {
    if (!client) throw new Error('Supabase client is not configured.')
    const { data, error } = await client.functions.invoke('calculate', {
      body: { action: 'get_shearing_sheet', org_id: orgId, project_id: projectId },
      headers: {
        Authorization: `Bearer ${token}`,
        'x-org-id': orgId,
      },
    })
    if (error) {
      throw new Error(error.message || 'Could not load Shearing Size sheet from server.')
    }
    if (!data?.systems || !Array.isArray(data.systems) || data.systems.length === 0) {
      throw new Error(data?.error || 'Shearing Size sheet is unavailable.')
    }
    return data as any
  },

  // ---- Direct Email Staff Provisioning (Owner-Only)
  orgInviteMember: async (token: string, org: string, email: string, role = 'member') => {
    const res = await rpc<{
      user_id: string
      username: string
      email: string
      password?: string
      is_new: boolean
      role: string
      org_name: string
    }>('org_invite_member', {
      p_token: token,
      p_org: org,
      p_email: email,
      p_role: role,
    })
    invalidateOrgMembersCache(org)
    emitOrgSync(org, ['members', 'org', 'activity'])
    return res
  },
  orgAcceptInvite: (token: string, inviteToken: string) =>
    rpc<{ org_id: string; name: string; role: string }>('org_accept_invite', {
      p_token: token,
      p_invite_token: inviteToken,
    }),

  // ---- Activity & Dashboard
  logActivity: (token: string, org: string, action: string, details?: Record<string, any>, projectId?: string) =>
    rpc<{ success: boolean }>('log_activity_event', {
      p_token: token,
      p_org: org,
      p_project: projectId || null,
      p_action: action,
      p_details: details || {},
    }),
  logDownloadActivity: (
    token: string | null | undefined,
    orgId: string | null | undefined,
    payload: {
      kind: 'pdf' | 'excel'
      what: string
      fileName: string
      projectId?: string
      projectName?: string
      buyerName?: string
      qtnNo?: string
      orderNo?: string
      total?: number
      mode?: string
      method?: string
      excelType?: 'actual' | 'c2c'
      systemName?: string
      source?: string
      logKind?: string
    },
  ) => {
    if (!token || !orgId) return Promise.resolve({ success: false })
    const ext = payload.kind === 'excel' ? '.xlsx' : '.pdf'
    const normalizedFileName = payload.fileName.toLowerCase().endsWith(ext)
      ? payload.fileName
      : `${payload.fileName}${ext}`
    return rpc<{ success: boolean }>('log_activity_event', {
      p_token: token,
      p_org: orgId,
      p_project: payload.projectId || null,
      p_action: payload.kind === 'excel' ? 'excel_downloaded' : 'pdf_downloaded',
      p_details: {
        name: payload.projectName || normalizedFileName,
        what: payload.what,
        file_name: normalizedFileName,
        format: payload.kind === 'excel' ? 'Excel' : 'PDF',
        ...(payload.buyerName ? { buyer_name: payload.buyerName } : {}),
        ...(payload.qtnNo ? { qtn_no: payload.qtnNo } : {}),
        ...(payload.orderNo ? { order_no: payload.orderNo } : {}),
        ...(payload.total !== undefined && payload.total > 0 ? { total: payload.total } : {}),
        ...(payload.mode ? { mode: payload.mode } : {}),
        ...(payload.method ? { method: payload.method } : {}),
        ...(payload.excelType ? { excel_type: payload.excelType } : {}),
        ...(payload.systemName ? { system_name: payload.systemName } : {}),
        ...(payload.source ? { source: payload.source } : {}),
        ...(payload.logKind ? { log_kind: payload.logKind } : {}),
      },
    })
      .then((res) => {
        emitOrgSync(orgId, ['activity'])
        return res
      })
      .catch(() => ({ success: false }))
  },
  activityList: (token: string, org: string, limit = 50, offset = 0) =>
    rpc<ActivityItem[]>('activity_list', { p_token: token, p_org: org, p_limit: limit, ...(offset > 0 ? { p_offset: offset } : {}) }),
  notificationsList: (token: string, org: string, limit = 50) =>
    rpc<OrgNotificationsResponse>('org_notifications_list', { p_token: token, p_org: org, p_limit: limit }),
  notificationsMarkRead: (
    token: string,
    org: string,
    mode: 'all' | 'one' | 'delete_one' | 'delete_all' = 'all',
    notificationId?: string | null,
  ) =>
    rpc<{
      success: boolean
      seen_at: string | null
      cleared_before?: string | null
      dismissed_ids: string[]
      deleted_ids?: string[]
    }>('org_notifications_mark_read', {
      p_token: token,
      p_org: org,
      p_mode: mode,
      p_notification_id: notificationId || null,
    }),
  dashboardStats: (token: string, org: string, forceRefresh = false) => {
    const cacheKey = `${token}:${org}`
    const cached = !forceRefresh ? dashboardStatsMemCache.get(cacheKey) : undefined
    if (cached && Date.now() - cached.ts < SHORT_MEM_CACHE_TTL_MS) {
      return cached.promise
    }
    const promise = rpc<DashboardStats>('dashboard_stats', { p_token: token, p_org: org }).catch((err) => {
      if (dashboardStatsMemCache.get(cacheKey)?.promise === promise) {
        dashboardStatsMemCache.delete(cacheKey)
      }
      throw err
    })
    dashboardStatsMemCache.set(cacheKey, { ts: Date.now(), promise })
    return promise
  },

  // ---- Client Directory (Strictly RPC - No direct client-side table access)
  clientList: (token: string, org: string): Promise<any[]> =>
    rpc<any[]>('client_list', { p_token: token, p_org: org }),
  clientUpsert: async (token: string, org: string, clientData: any): Promise<any> => {
    const res = await rpc<any>('client_upsert', { p_token: token, p_org: org, p_client: clientData })
    emitOrgSync(org, ['clients', 'projects'])
    return res
  },
  clientDelete: async (token: string, org: string, clientId: string): Promise<void> => {
    const res = await rpc<void>('client_delete', { p_token: token, p_org: org, p_client_id: clientId })
    emitOrgSync(org, ['clients', 'projects'])
    return res
  },

  // ---- Business Profile (Strictly RPC - No direct client-side table access)
  businessProfileGet: (token: string, org: string): Promise<any> =>
    rpc<any>('business_profile_get', { p_token: token, p_org: org }),
  businessProfileSave: async (token: string, org: string, profile: any): Promise<any> => {
    const res = await rpc<any>('business_profile_save', { p_token: token, p_org: org, p_profile: profile })
    emitOrgSync(org, ['business'])
    return res
  },

  // ---- Order Management & Fitters/Transporters (Owner/Admin Only RPCs)
  orderAssignNextNumber: (token: string, org: string): Promise<string> =>
    rpc<string>('order_assign_next_number', { p_token: token, p_org: org }),
  orderVendorList: async (token: string, org: string): Promise<OrderVendor[]> => {
    const res = await rpc<OrderVendor[] | { fitters?: OrderVendor[]; transporters?: OrderVendor[]; colors?: OrderVendor[] }>(
      'order_vendor_list',
      { p_token: token, p_org: org },
    )
    if (Array.isArray(res)) return res
    const fitters = Array.isArray(res?.fitters) ? res.fitters : []
    const transporters = Array.isArray(res?.transporters) ? res.transporters : []
    const colors = Array.isArray(res?.colors) ? res.colors : []
    return [...fitters, ...transporters, ...colors]
  },
  orderVendorUpsert: async (
    token: string,
    org: string,
    kind: OrderVendorKind,
    name: string,
    phone = '',
  ): Promise<OrderVendor> => {
    const res = await rpc<OrderVendor>('order_vendor_upsert', {
      p_token: token,
      p_org: org,
      p_kind: kind,
      p_name: name,
      p_phone: phone,
    })
    emitOrgSync(org, ['vendors'])
    return res
  },
  orderVendorDelete: async (token: string, org: string, id: string): Promise<void> => {
    const res = await rpc<void>('order_vendor_delete', { p_token: token, p_org: org, p_id: id })
    emitOrgSync(org, ['vendors'])
    return res
  },

  // ---- CAD Drawings Org-Wide Sync (Owner/Admin Only, falls back cleanly if patch_cad_drawings.sql is not yet applied)
  cadDrawingList: (token: string, org: string, forceRefresh = false): Promise<any[]> => {
    if (!client || !token || !org || org === 'default' || cadRpcSupported === false) {
      return Promise.resolve([])
    }
    const cacheKey = `${token}:${org}`
    const cached = !forceRefresh ? cadDrawingsMemCache.get(cacheKey) : undefined
    if (cached && Date.now() - cached.ts < CAD_CACHE_TTL_MS) {
      return cached.promise
    }
    const promise = (async () => {
      try {
        const { data, error } = await client.rpc('cad_drawing_list', { p_token: token, p_org: org })
        if (error) {
          if (/Could not find the function|schema cache|42883/i.test(error.message)) {
            cadRpcSupported = false
          }
          cadDrawingsMemCache.delete(cacheKey)
          return []
        }
        cadRpcSupported = true
        return Array.isArray(data) ? data : []
      } catch {
        cadDrawingsMemCache.delete(cacheKey)
        return []
      }
    })()
    cadDrawingsMemCache.set(cacheKey, { ts: Date.now(), promise })
    return promise
  },
  cadDrawingUpsert: async (token: string, org: string, drawing: any): Promise<any | null> => {
    if (!client || !token || !org || org === 'default' || cadRpcSupported === false) {
      emitOrgSync(org, ['cad_drawings'])
      return null
    }
    try {
      const { data, error } = await client.rpc('cad_drawing_upsert', {
        p_token: token,
        p_org: org,
        p_drawing: drawing,
      })
      if (error) {
        if (/Could not find the function|schema cache|42883/i.test(error.message)) {
          cadRpcSupported = false
          emitOrgSync(org, ['cad_drawings'])
          return null
        }
        throw new Error(error.message)
      }
      cadRpcSupported = true
      for (const key of cadDrawingsMemCache.keys()) {
        if (key.endsWith(`:${org}`)) cadDrawingsMemCache.delete(key)
      }
      emitOrgSync(org, ['cad_drawings', 'projects'])
      return data ?? null
    } catch (e) {
      if ((e as Error)?.message && /Final Saved CAD drawing/i.test((e as Error).message)) {
        throw e
      }
      emitOrgSync(org, ['cad_drawings'])
      return null
    }
  },
  cadDrawingDelete: async (token: string, org: string, id: string): Promise<void> => {
    if (!client || !token || !org || org === 'default' || cadRpcSupported === false) {
      emitOrgSync(org, ['cad_drawings'])
      return
    }
    const { error } = await client.rpc('cad_drawing_delete', { p_token: token, p_org: org, p_id: id })
    if (error) {
      if (/Could not find the function|schema cache|42883/i.test(error.message)) {
        cadRpcSupported = false
        emitOrgSync(org, ['cad_drawings'])
        return
      }
      throw new Error(error.message)
    }
    cadRpcSupported = true
    for (const key of cadDrawingsMemCache.keys()) {
      if (key.endsWith(`:${org}`)) cadDrawingsMemCache.delete(key)
    }
    emitOrgSync(org, ['cad_drawings'])
  },
}
