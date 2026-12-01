import { Project } from './api'

const RECENT_STORAGE_PREFIX = 'examcalc_user_recent_v1'
const memoryRecent = new Map<string, string[]>()

function getRecentKey(orgId: string, userKey: string): string {
  return `${RECENT_STORAGE_PREFIX}:${orgId}:${userKey.toLowerCase()}`
}

/** Records a project as the current user's most recently worked quotation inside this org. */
export function recordUserRecentProject(orgId: string, userKey: string, projectId: string): void {
  if (!orgId || !userKey || !projectId) return
  const key = getRecentKey(orgId, userKey)
  const existing = getUserRecentProjectIds(orgId, userKey)
  const next = [projectId, ...existing.filter((id) => id !== projectId)].slice(0, 25)
  memoryRecent.set(key, next)
  if (typeof window !== 'undefined' && window.localStorage) {
    try {
      localStorage.setItem(key, JSON.stringify(next))
    } catch {
      /* ignore storage errors */
    }
  }
}

/** Returns ordered project IDs most recently accessed by this specific user. */
export function getUserRecentProjectIds(orgId: string, userKey: string): string[] {
  if (!orgId || !userKey) return []
  const key = getRecentKey(orgId, userKey)
  if (typeof window !== 'undefined' && window.localStorage) {
    try {
      const raw = localStorage.getItem(key)
      if (raw) {
        const parsed = JSON.parse(raw)
        if (Array.isArray(parsed)) return parsed.filter((x) => typeof x === 'string')
      }
    } catch {
      /* ignore */
    }
  }
  return memoryRecent.get(key) || []
}

/** Orders projects for a user's Recent list: local opens first, then authored/updated by user, then updated_at desc. */
export function getRecentProjectsForUser(
  projects: Project[],
  orgId: string,
  username: string,
  userId?: string,
): Project[] {
  if (!Array.isArray(projects) || projects.length === 0) return []
  const userKey = userId || username || 'anon'
  const localOrder = new Map<string, number>()
  const localIds = getUserRecentProjectIds(orgId, userKey)
  localIds.forEach((id, idx) => localOrder.set(id, idx))
  if (username && userId) {
    const byName = getUserRecentProjectIds(orgId, username)
    byName.forEach((id, idx) => {
      if (!localOrder.has(id)) localOrder.set(id, localIds.length + idx)
    })
  }

  const uLower = (username || '').toLowerCase()
  return [...projects].sort((a, b) => {
    const aIdx = localOrder.get(a.id)
    const bIdx = localOrder.get(b.id)
    if (aIdx !== undefined && bIdx !== undefined) return aIdx - bIdx
    if (aIdx !== undefined) return -1
    if (bIdx !== undefined) return 1

    const aMine = (a.updated_by || '').toLowerCase() === uLower || (a.created_by || '').toLowerCase() === uLower || a.created_by === userId
    const bMine = (b.updated_by || '').toLowerCase() === uLower || (b.created_by || '').toLowerCase() === uLower || b.created_by === userId
    if (aMine !== bMine) return aMine ? -1 : 1

    const aTime = new Date(a.updated_at || a.created_at || 0).getTime()
    const bTime = new Date(b.updated_at || b.created_at || 0).getTime()
    return bTime - aTime
  })
}

/** Resolves who created a quotation follow-up reminder. */
export function getReminderCreator(project: Partial<Project> | null | undefined): {
  username: string
  userId?: string
} {
  const rem: any = project?.summary?.reminder
  const username = String(rem?.created_by || project?.created_by || project?.updated_by || '').trim()
  const userId = rem?.created_by_id ? String(rem.created_by_id).trim() : undefined
  return { username, userId }
}

/** Returns true strictly when the current user is the person who set this reminder (controls automatic alarm popups). */
export function isReminderOwnedByUser(
  project: Partial<Project> | null | undefined,
  username: string,
  userId?: string,
): boolean {
  const rem: any = project?.summary?.reminder
  if (!rem || rem.dismissed) return false
  const creator = getReminderCreator(project)
  if (creator.userId && userId) {
    return creator.userId === userId
  }
  if (creator.username && username) {
    return creator.username.toLowerCase() === username.toLowerCase()
  }
  return false
}

/** Formats a Date or ISO timestamp into local YYYY-MM-DD calendar day string. */
export function toLocalDateKey(input: string | Date | number | undefined | null): string {
  if (!input) return ''
  const d = input instanceof Date ? input : new Date(input)
  if (isNaN(d.getTime())) return ''
  const y = d.getFullYear()
  const m = String(d.getMonth() + 1).padStart(2, '0')
  const day = String(d.getDate()).padStart(2, '0')
  return `${y}-${m}-${day}`
}

/** Checks whether an ISO timestamp falls inclusively inside optional YYYY-MM-DD bounds. */
export function matchesDateRange(
  input: string | Date | number | undefined | null,
  fromDate: string,
  toDate: string,
): boolean {
  if (!fromDate && !toDate) return true
  const dayKey = toLocalDateKey(input)
  if (!dayKey) return false
  if (fromDate && dayKey < fromDate) return false
  if (toDate && dayKey > toDate) return false
  return true
}
