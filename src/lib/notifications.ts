import { OrgNotificationItem } from './api'
import { getOrderStageLabel } from './orderWorkflow'
import { cleanDiffText } from './revision'

const DEFAULT_FIRST_VISIT_UNREAD_DAYS = 7

function localKey(orgId: string, userId: string): string {
  return `myriad_notif_state_${orgId}_${userId}`
}

export interface LocalNotifState {
  seenAt: string | null
  clearedBefore?: string | null
  dismissedIds: string[]
  deletedIds?: string[]
}

export function getLocalNotifState(orgId: string, userId: string): LocalNotifState {
  if (typeof window === 'undefined' || typeof localStorage === 'undefined' || !orgId || !userId) {
    return { seenAt: null, clearedBefore: null, dismissedIds: [], deletedIds: [] }
  }
  try {
    const raw = localStorage.getItem(localKey(orgId, userId))
    if (!raw) return { seenAt: null, clearedBefore: null, dismissedIds: [], deletedIds: [] }
    const parsed = JSON.parse(raw)
    return {
      seenAt: typeof parsed?.seenAt === 'string' ? parsed.seenAt : null,
      clearedBefore: typeof parsed?.clearedBefore === 'string' ? parsed.clearedBefore : null,
      dismissedIds: Array.isArray(parsed?.dismissedIds) ? parsed.dismissedIds.map(String) : [],
      deletedIds: Array.isArray(parsed?.deletedIds) ? parsed.deletedIds.map(String) : [],
    }
  } catch {
    return { seenAt: null, clearedBefore: null, dismissedIds: [], deletedIds: [] }
  }
}

export function saveLocalNotifState(orgId: string, userId: string, state: LocalNotifState): void {
  if (typeof window === 'undefined' || typeof localStorage === 'undefined' || !orgId || !userId) return
  try {
    localStorage.setItem(
      localKey(orgId, userId),
      JSON.stringify({
        seenAt: state.seenAt,
        clearedBefore: state.clearedBefore ?? null,
        dismissedIds: (state.dismissedIds || []).slice(-150),
        deletedIds: (state.deletedIds || []).slice(-250),
      }),
    )
  } catch {}
}

function pickNewerIso(a?: string | null, b?: string | null): string | null {
  const aMs = a ? new Date(a).getTime() : 0
  const bMs = b ? new Date(b).getTime() : 0
  if (aMs <= 0 && bMs <= 0) return null
  return aMs >= bMs ? (a || null) : (b || null)
}

export function mergeNotifState(
  serverSeenAt: string | null | undefined,
  serverDismissed: string[] | null | undefined,
  localState: LocalNotifState,
  serverClearedBefore?: string | null,
  serverDeleted?: string[] | null,
): {
  seenAt: string | null
  clearedBefore: string | null
  dismissedIds: Set<string>
  deletedIds: Set<string>
} {
  const seenAt = pickNewerIso(serverSeenAt, localState.seenAt)
  const clearedBefore = pickNewerIso(serverClearedBefore, localState.clearedBefore)
  const dismissedIds = new Set<string>([
    ...(Array.isArray(serverDismissed) ? serverDismissed : []),
    ...(localState.dismissedIds || []),
  ])
  const deletedIds = new Set<string>([
    ...(Array.isArray(serverDeleted) ? serverDeleted : []),
    ...(localState.deletedIds || []),
  ])
  return { seenAt, clearedBefore, dismissedIds, deletedIds }
}

export function filterVisibleNotifications(
  items: OrgNotificationItem[],
  clearedBefore: string | null,
  deletedIds: Set<string>,
): OrgNotificationItem[] {
  const clearMs = clearedBefore ? new Date(clearedBefore).getTime() : 0
  return (items || []).filter((it) => {
    if (!it?.id || deletedIds.has(it.id)) return false
    if (clearMs > 0) {
      const createdMs = new Date(it.created_at).getTime()
      if (!Number.isNaN(createdMs) && createdMs <= clearMs) return false
    }
    return true
  })
}

export function isNotificationUnread(
  item: Pick<OrgNotificationItem, 'id' | 'created_at'>,
  seenAt: string | null,
  dismissedIds: Set<string>,
  nowMs = Date.now(),
): boolean {
  if (!item?.id || dismissedIds.has(item.id)) return false
  const createdMs = new Date(item.created_at).getTime()
  if (Number.isNaN(createdMs)) return false
  if (seenAt) {
    const seenMs = new Date(seenAt).getTime()
    if (!Number.isNaN(seenMs)) {
      return createdMs > seenMs
    }
  }
  return createdMs >= nowMs - DEFAULT_FIRST_VISIT_UNREAD_DAYS * 24 * 3600 * 1000
}

export function getNotificationHeadline(item: OrgNotificationItem): string {
  const det = item.details || {}
  const oldSt = String(det.old_status || '').trim().toLowerCase()
  const newSt = String(det.status || '').trim().toLowerCase()

  if (oldSt && newSt && oldSt !== newSt) {
    if (newSt === 'manufacturing') {
      return oldSt === 'on_hold' ? 'Resumed Manufacturing' : 'Started Manufacturing'
    }
    if (newSt === 'ready') return 'Marked Ready for Dispatch'
    if (newSt === 'dispatched') return 'Order Dispatched'
    if (newSt === 'completed') return 'Order Completed'
    if (newSt === 'pending_order') return 'Moved to Pending Order'
    if (newSt === 'on_hold') return 'Put Order On Hold'
    if (newSt === 'cancelled') return 'Order Cancelled'
    return `Moved ${getOrderStageLabel(oldSt)} → ${getOrderStageLabel(newSt)}`
  }

  switch (item.action) {
    case 'project_created':
      return 'Created new quotation'
    case 'project_duplicated':
      return 'Created revision / duplicate'
    case 'project_recalculated':
      return 'Recalculated pricing'
    case 'pdf_saved':
      return 'Saved Quotation PDF'
    case 'discount_requested':
      return 'Requested Discount Approval'
    case 'discount_approved':
      return 'Approved Discount Request'
    case 'discount_rejected':
      return 'Declined Discount Request'
    case 'pdf_downloaded':
      return det.what ? `Downloaded ${det.what}` : 'Downloaded Shearing Size PDF'
    case 'excel_downloaded':
      return det.what ? `Downloaded ${det.what}` : 'Downloaded Hardware List Excel'
    case 'project_archived':
      return 'Archived quotation'
    case 'project_unarchived':
      return 'Restored quotation from archive'
    case 'project_deleted':
      return 'Deleted quotation'
    case 'project_updated':
    default:
      if (det.log_kind === 'order_pipeline') {
        return String(det.note || '').trim() || 'Updated order details'
      }
      return 'Updated quotation'
  }
}

export function getNotificationChanges(item: OrgNotificationItem): string[] {
  const det = item.details || {}
  const out: string[] = []
  const pushUnique = (txt: string) => {
    const clean = cleanDiffText(String(txt || '').trim())
    if (!clean) return
    const low = clean.toLowerCase()
    if (!out.some((x) => x.toLowerCase() === low)) {
      out.push(clean)
    }
  }

  const oldSt = String(det.old_status || '').trim().toLowerCase()
  const newSt = String(det.status || '').trim().toLowerCase()
  if (oldSt && newSt && oldSt !== newSt) {
    pushUnique(`Status: ${getOrderStageLabel(oldSt)} → ${getOrderStageLabel(newSt)}`)
  }

  if (Array.isArray(det.changes)) {
    for (const entry of det.changes) {
      if (typeof entry === 'string') {
        pushUnique(entry)
      } else if (entry && typeof entry === 'object') {
        const label = entry.label || entry.field || ''
        const before = entry.before ?? entry.from ?? ''
        const after = entry.after ?? entry.to ?? ''
        if (label) pushUnique(`${label}: ${before} → ${after}`)
      }
    }
  }

  const note = String(det.note || '').trim()
  if (note && note !== getNotificationHeadline(item)) {
    if (out.length === 0 && note.includes('; ')) {
      for (const part of note.split('; ')) pushUnique(part)
    } else if (!out.some((x) => note.toLowerCase().includes(x.toLowerCase()))) {
      pushUnique(note)
    }
  }

  return out
}

const FLOOR_ALLOW_CHANGE_RE =
  /(\[(Task|Checklist|Task Note|Order Queue)\]|\[Order Stage\]\s*Status:\s*[^→]*→\s*(Manufacturing|Ready)|\[Order Details\]\s*(Order No|Color|Body Color|Trolley Color|Drive Color|Special Notes|Reminder|Height|Body):|^(Status:\s*[^→]*→\s*(Manufacturing|Ready)|Order No:|Color:|Body Color:|Trolley Color:|Drive Color:|Special Notes:|Reminder:|Height:|Body:))/i

const FLOOR_DENY_RE =
  /(\b(amount|paid|balance|payment|gst|profit|margin|discount|price|client|buyer|qtn|pi\s*no|po\s*no|bill|without_bill|without\s*bill|fitter|transporter|transportation|assigned|shared|staff|hold|cancel|dispatch|complete|completed|completion|order\s*date|invoice|grand\s*total|project\s*total|quotation\s*total|rate|cost|c2c|minus|adjusted)\b|₹)/i

const FLOOR_ALLOW_NOTE_RE =
  /(manufacturing|ready|task|checklist|color|colour|height|body|note|reminder|queue|reordered)/i

const OFFICE_DENY_CHANGE_RE =
  /(\b(profit|margin|special_discount|no_gst|without_bill|cost|c2c|actual\s*total|quotation\s*total|completion_note|completion\s*note|completed|reference|referral|pending\s*order|quoted)\b|^\[(Task|Checklist|Task Note)\])/i

const STAFF_DENY_CHANGE_RE =
  /\b(profit|margin|cost|c2c|special_discount|no_gst|without_bill)\b/i

/**
 * Enforces strict role-level scoping & field sanitization on Updates / Notifications:
 * - Admin/Owner: full view
 * - Floor Operator / Viewer: ONLY active Manufacturing/Ready production updates (tasks, notes, colors, specs, reminder, queue, Mfg/Ready stage)
 * - Office: ONLY Order Pipeline updates (Mfg/Ready/Hold/Cancelled/Dispatched; excludes Completed, Pending Orders, Quotation pricing, Tasks)
 * - Staff (member): excludes internal profit/margin/cost/C2C & Special Discount entries
 */
export function filterNotificationsForRole(
  items: OrgNotificationItem[],
  role?: string | null,
): OrgNotificationItem[] {
  const r = String(role || '').trim().toLowerCase()
  if (r === 'owner' || r === 'admin') return items || []

  if (r === 'viewer' || r === 'floor_operator') {
    const out: OrgNotificationItem[] = []
    for (const it of items || []) {
      if (!it) continue
      const det = it.details || {}
      const projSt = String(it.project_status || '').trim().toLowerCase()
      const newSt = String(det.status || '').trim().toLowerCase()
      const oldSt = String(det.old_status || '').trim().toLowerCase()

      if (it.action !== 'project_updated') continue
      if (projSt && projSt !== 'manufacturing' && projSt !== 'ready') continue
      if (newSt && newSt !== 'manufacturing' && newSt !== 'ready') continue
      if (oldSt && oldSt !== 'pending_order' && oldSt !== 'manufacturing' && oldSt !== 'ready') continue
      if (det.special_discount || det.no_gst || det.without_bill) continue

      const rawChanges = Array.isArray(det.changes) ? det.changes : []
      const safeChanges = rawChanges.filter((c) => {
        const s = String(c ?? '').trim()
        return Boolean(s) && FLOOR_ALLOW_CHANGE_RE.test(s) && !FLOOR_DENY_RE.test(s)
      })

      const rawNote = String(det.note || '').trim()
      const safeNote =
        rawNote && !FLOOR_DENY_RE.test(rawNote) && (safeChanges.length > 0 || FLOOR_ALLOW_NOTE_RE.test(rawNote))
          ? rawNote
          : undefined

      const isAllowedStageTransition =
        Boolean(oldSt) &&
        (newSt === 'manufacturing' || newSt === 'ready') &&
        oldSt !== newSt

      if (safeChanges.length === 0 && !safeNote && !isAllowedStageTransition) {
        continue
      }

      out.push({
        ...it,
        qtn_no: '',
        details: {
          order_no: det.order_no,
          status: det.status,
          old_status: oldSt && oldSt !== newSt ? det.old_status : undefined,
          log_kind: det.log_kind,
          actor_role: det.actor_role,
          ...(safeNote ? { note: safeNote } : {}),
          changes: safeChanges,
        },
      })
    }
    return out
  }

  if (r === 'office') {
    const allowedOfficeStatuses = new Set(['manufacturing', 'ready', 'on_hold', 'cancelled', 'dispatched'])
    const out: OrgNotificationItem[] = []
    for (const it of items || []) {
      if (!it) continue
      const det = it.details || {}
      const projSt = String(it.project_status || '').trim().toLowerCase()
      const newSt = String(det.status || '').trim().toLowerCase()
      const oldSt = String(det.old_status || '').trim().toLowerCase()

      if (it.action !== 'project_updated') continue
      if (projSt === 'completed' || newSt === 'completed') continue
      if (projSt && !allowedOfficeStatuses.has(projSt)) continue
      if (newSt && !allowedOfficeStatuses.has(newSt)) continue
      if (oldSt === 'completed') continue
      if (det.special_discount || det.no_gst || det.without_bill) continue
      if (det.log_kind && det.log_kind !== 'order_pipeline') continue

      const rawChanges = Array.isArray(det.changes) ? det.changes : []
      const safeChanges = rawChanges.filter((c) => {
        const s = String(c ?? '').trim()
        return Boolean(s) && !OFFICE_DENY_CHANGE_RE.test(s)
      })
      const rawNote = String(det.note || '').trim()
      const safeNote = rawNote && !OFFICE_DENY_CHANGE_RE.test(rawNote) ? rawNote : undefined
      const isAllowedTransition = Boolean(oldSt && newSt && oldSt !== newSt && allowedOfficeStatuses.has(newSt))

      if (safeChanges.length === 0 && !safeNote && !isAllowedTransition) {
        continue
      }

      const cleanDet: Record<string, any> = { ...det, changes: safeChanges }
      delete cleanDet.total
      if (safeNote) cleanDet.note = safeNote
      else delete cleanDet.note

      out.push({
        ...it,
        details: cleanDet,
      })
    }
    return out
  }

  // Staff (member)
  return (items || [])
    .filter((it) => {
      if (!it) return false
      const det = it.details || {}
      return !(det.special_discount || det.no_gst || det.without_bill)
    })
    .map((it) => {
      const det = it.details || {}
      const rawChanges = Array.isArray(det.changes) ? det.changes : []
      const safeChanges = rawChanges.filter((c) => !STAFF_DENY_CHANGE_RE.test(String(c ?? '')))
      return {
        ...it,
        details: {
          ...det,
          changes: safeChanges,
        },
      }
    })
}
