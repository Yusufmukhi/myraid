import { OrgNotificationItem } from './api'
import { getOrderStageLabel } from './orderWorkflow'
import { cleanDiffText } from './revision'

const DEFAULT_FIRST_VISIT_UNREAD_DAYS = 7

function localKey(orgId: string, userId: string): string {
  return `myriad_notif_state_${orgId}_${userId}`
}

export interface LocalNotifState {
  seenAt: string | null
  dismissedIds: string[]
}

export function getLocalNotifState(orgId: string, userId: string): LocalNotifState {
  if (typeof window === 'undefined' || typeof localStorage === 'undefined' || !orgId || !userId) {
    return { seenAt: null, dismissedIds: [] }
  }
  try {
    const raw = localStorage.getItem(localKey(orgId, userId))
    if (!raw) return { seenAt: null, dismissedIds: [] }
    const parsed = JSON.parse(raw)
    return {
      seenAt: typeof parsed?.seenAt === 'string' ? parsed.seenAt : null,
      dismissedIds: Array.isArray(parsed?.dismissedIds) ? parsed.dismissedIds.map(String) : [],
    }
  } catch {
    return { seenAt: null, dismissedIds: [] }
  }
}

export function saveLocalNotifState(orgId: string, userId: string, state: LocalNotifState): void {
  if (typeof window === 'undefined' || typeof localStorage === 'undefined' || !orgId || !userId) return
  try {
    localStorage.setItem(
      localKey(orgId, userId),
      JSON.stringify({
        seenAt: state.seenAt,
        dismissedIds: state.dismissedIds.slice(-150),
      }),
    )
  } catch {}
}

export function mergeNotifState(
  serverSeenAt: string | null | undefined,
  serverDismissed: string[] | null | undefined,
  localState: LocalNotifState,
): { seenAt: string | null; dismissedIds: Set<string> } {
  const sMs = serverSeenAt ? new Date(serverSeenAt).getTime() : 0
  const lMs = localState.seenAt ? new Date(localState.seenAt).getTime() : 0
  let seenAt: string | null = null
  if (sMs > 0 || lMs > 0) {
    seenAt = sMs >= lMs ? (serverSeenAt || null) : localState.seenAt
  }
  const dismissedIds = new Set<string>([
    ...(Array.isArray(serverDismissed) ? serverDismissed : []),
    ...localState.dismissedIds,
  ])
  return { seenAt, dismissedIds }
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
    // Split semicolon-joined audit notes only if no structured changes exist
    if (out.length === 0 && note.includes('; ')) {
      for (const part of note.split('; ')) pushUnique(part)
    } else if (!out.some((x) => note.toLowerCase().includes(x.toLowerCase()))) {
      pushUnique(note)
    }
  }

  return out
}
