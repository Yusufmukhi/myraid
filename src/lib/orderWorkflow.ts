import { Project } from './api'
import { Overrides, Workbook } from './engine'
import { resolveQuotationAmounts } from './format'
import { getFiscalYear, getProjectFiscalYear } from './revision'

export const ORDER_PIPELINE_STATUSES = [
  'pending_order',
  'manufacturing',
  'ready',
  'on_hold',
  'dispatched',
  'completed',
] as const

export const WON_ORDER_STATUSES = [
  'won',
  'approved',
  'pending_order',
  'manufacturing',
  'ready',
  'on_hold',
  'dispatched',
  'completed',
] as const

export type OrderPipelineStage = (typeof ORDER_PIPELINE_STATUSES)[number]

export interface OrderFloorTask {
  id: string
  title: string
  done: boolean
  done_by?: string | null
  done_at?: string | null
  note?: string | null
}

export interface OrderPaymentEntry {
  id: string
  amount: number
  date: string
  note?: string
  recorded_by?: string | null
}

export interface OrderChangeLogEntry {
  by: string
  at: string
  note: string
}

export interface OrderDetails {
  order_no?: string
  order_date?: string
  pi_no?: string
  po_no?: string
  color?: string
  body_color?: string
  trolley_color?: string
  drive_color?: string
  assigned_to?: string
  height_display?: string
  body_total?: number
  special_notes?: string
  tasks?: OrderFloorTask[]
  bill_no?: string
  without_bill?: boolean
  paid_amount?: number
  payments?: OrderPaymentEntry[]
  fitter_id?: string
  fitter_name?: string
  transporter_id?: string
  transporter_name?: string
  pending_at?: string
  manufacturing_started_at?: string
  ready_at?: string
  dispatched_at?: string
  completed_at?: string
  completion_note?: string
  hold_at?: string
  hold_reason?: string
  cancelled_at?: string
  cancel_reason?: string
  previous_mfg_status?: 'manufacturing' | 'ready' | 'pending_order'
  sort_order?: number
  last_updated_by?: string
  last_updated_at?: string
  last_change_note?: string
  change_history?: OrderChangeLogEntry[]
}

export const DEFAULT_FLOOR_TASKS: Array<{ id: string; title: string }> = [
  { id: 'trolley_fab', title: 'TROLLEY FAB' },
  { id: 'trolley_fitting', title: 'TROLLEY FITTING' },
  { id: 'laser', title: 'LASER' },
  { id: 'bending', title: 'BENDING' },
  { id: 'spot', title: 'SPOT' },
  { id: 'pc', title: 'PC' },
]

const LEGACY_FLOOR_TASK_IDS = new Set([
  'shearing',
  'bending',
  'powder_coating',
  'assembly',
  'qc_packing',
])

export function isOrderPipelineStatus(status?: string | null): boolean {
  const s = (status || '').toLowerCase()
  return (ORDER_PIPELINE_STATUSES as readonly string[]).includes(s)
}

export function isWonOrderStatus(status?: string | null): boolean {
  const s = (status || '').toLowerCase()
  return (WON_ORDER_STATUSES as readonly string[]).includes(s)
}

export function getOrderStageLabel(status?: string | null): string {
  switch ((status || '').toLowerCase()) {
    case 'pending_order':
      return 'Pending Order'
    case 'manufacturing':
      return 'Manufacturing'
    case 'ready':
      return 'Ready'
    case 'on_hold':
      return 'On Hold'
    case 'cancelled':
      return 'Cancelled'
    case 'dispatched':
      return 'Dispatched'
    case 'completed':
      return 'Completed'
    case 'won':
    case 'approved':
      return 'Won / Order'
    case 'negotiating':
      return 'Negotiating'
    case 'loss':
    case 'lost':
    case 'archived':
      return 'Loss'
    case 'draft':
    case 'quoted':
    default:
      return 'Quoted'
  }
}

export function getOrderStageColors(status?: string | null): {
  bg: string
  color: string
  border: string
} {
  switch ((status || '').toLowerCase()) {
    case 'pending_order':
      return { bg: '#fef3c7', color: '#92400e', border: '#fcd34d' }
    case 'manufacturing':
      return { bg: '#dbeafe', color: '#1e40af', border: '#93c5fd' }
    case 'ready':
      return { bg: '#dcfce7', color: '#166534', border: '#86efac' }
    case 'on_hold':
      return { bg: '#ffedd5', color: '#9a3412', border: '#fdba74' }
    case 'cancelled':
      return { bg: '#fee2e2', color: '#991b1b', border: '#fca5a5' }
    case 'dispatched':
      return { bg: '#f3e8ff', color: '#6b21a8', border: '#d8b4fe' }
    case 'completed':
      return { bg: '#ecfdf5', color: '#065f46', border: '#6ee7b7' }
    case 'won':
    case 'approved':
      return { bg: '#dcfce7', color: '#15803d', border: '#86efac' }
    case 'negotiating':
      return { bg: '#fffbeb', color: '#b45309', border: '#fcd34d' }
    case 'loss':
    case 'lost':
    case 'archived':
      return { bg: '#fee2e2', color: '#b91c1c', border: '#fca5a5' }
    default:
      return { bg: '#eff6ff', color: '#1d4ed8', border: '#93c5fd' }
  }
}

export function isSpecialDiscountProject(
  proj?: { summary?: any; inputs?: Overrides } | null,
): boolean {
  if (!proj) return false
  const sum = proj.summary || {}
  const inputs = proj.inputs || {}
  return Boolean(
    sum.special_discount ||
      sum.no_gst ||
      sum.without_bill ||
      sum.order_details?.without_bill ||
      Number(inputs['__special_discount'] || 0) === 1,
  )
}

function readHeightValueMm(
  overrides: Overrides | undefined,
  fallbackHeight: number | null,
  sys?: any,
): number | null {
  const direct = Number(overrides?.['Total cal!C3'])
  if (Number.isFinite(direct) && direct > 0) return direct
  const metaH = Number(sys?.height_mm ?? sys?.height)
  if (Number.isFinite(metaH) && metaH > 0) return metaH
  const dimText = String(sys?.dimensions || sys?.description || '')
  const match = dimText.match(/(\d{3,4})\s*(?:mm)?\s*\([Hh]\)/)
  if (match && match[1]) {
    const parsed = Number(match[1])
    if (Number.isFinite(parsed) && parsed > 0) return parsed
  }
  return fallbackHeight && fallbackHeight > 0 ? fallbackHeight : null
}

/**
 * Formats height across single-system (`2200mm`) and multi-system quotations
 * (`SYSTEM A: 2200mm / SYSTEM B: 2400mm`).
 */
export function computeHeightSummary(
  proj: Partial<Project>,
  wb?: Workbook | null,
): string {
  const sum = proj?.summary || {}
  const savedCustom = String(sum.order_details?.height_display || '').trim()
  if (savedCustom && savedCustom !== '—') return savedCustom

  const tplSnapSheets: any = proj?.template_snapshot?.definition?.sheets
  const tplSnapC3 = Array.isArray(tplSnapSheets)
    ? tplSnapSheets.find((s: any) => s?.name === 'Total cal')?.cells?.['C3']?.v
    : tplSnapSheets?.['Total cal']?.cells?.['C3']?.v
  const templateCellVal =
    (wb ? (wb.raw('Total cal', 2, 2) ?? wb.num('Total cal', 'C3')) : undefined) ??
    tplSnapC3
  const fallbackHeight = Number.isFinite(Number(templateCellVal)) && Number(templateCellVal) > 0
    ? Number(templateCellVal)
    : null

  const systems = Array.isArray(sum.systems) ? sum.systems : []
  if (systems.length > 1) {
    const parts = systems.map((sys: any, idx: number) => {
      const ov = (sys?.overrides && typeof sys.overrides === 'object'
        ? sys.overrides
        : idx === 0
          ? proj?.inputs
          : undefined) as Overrides | undefined
      const h = readHeightValueMm(ov, fallbackHeight, sys)
      const label = (sys?.name || `System ${String.fromCharCode(65 + idx)}`).trim()
      return `${label}: ${h !== null ? `${h}mm` : '—'}`
    })
    return parts.join(' / ')
  }

  const singleSys = systems[0]
  const h = readHeightValueMm(
    (singleSys?.overrides || proj?.inputs) as Overrides | undefined,
    fallbackHeight,
    singleSys,
  )
  return h !== null ? `${h}mm` : '—'
}

// The calculator stores E39 per set. Never display a partial cost for an incomplete quote.
export function computeOrderPowderTotal(proj: Partial<Project>): number | null {
  const sum = proj.summary || {}
  const systems = Array.isArray(sum.systems) && sum.systems.length ? sum.systems : [{ summary: sum }]
  const sets = Array.isArray(sum.quotation_sets) ? sum.quotation_sets : []
  let total = 0
  for (const [index, sys] of systems.entries()) {
    const cost = sys?.summary?.powderTotal ?? (systems.length === 1 ? sum.powderTotal : undefined)
    if (cost == null || cost === '' || !Number.isFinite(Number(cost))) return null
    const set = sets.find((q: any) => q?.id != null && String(q.id) === String(sys?.id)) ?? sets[index]
    const quantity = Math.max(1, Math.round(Number(sys?.quantity ?? set?.quantity) || 1))
    total += Number(cost) * quantity
  }
  return Math.round(total)
}

/**
 * Resolves total compactor bodies across single-system and multi-system quotes.
 */
export function computeOrderBodyTotal(proj: Partial<Project>): number {
  const sum = proj?.summary || {}
  const direct = Number(
    sum.total_combined_bodies ?? sum.total_bodies ?? sum.bodies ?? 0,
  )
  if (Number.isFinite(direct) && direct > 0) return direct

  const systems = Array.isArray(sum.systems) ? sum.systems : []
  if (systems.length > 0) {
    let total = 0
    for (const sys of systems) {
      const sysBodies = Number(sys?.bodies ?? sys?.totalBodies ?? 0)
      if (Number.isFinite(sysBodies) && sysBodies > 0) {
        total += sysBodies
        continue
      }
      const sets = Math.max(1, Number(sys?.quantity) || 1)
      if (Array.isArray(sys?.items)) {
        const unitBodies = sys.items.reduce((acc: number, it: any) => {
          const code = String(it?.model_code || it?.model_name || '').toUpperCase()
          const qty = Number(it?.qty ?? it?.quantity ?? 0)
          const rowsPer = Number(it?.rows_per_unit ?? 0)
          const mult = rowsPer > 0 ? rowsPer : code.includes('SF') ? 1 : 2
          return acc + (Number.isFinite(qty) && qty > 0 ? qty * mult : 0)
        }, 0)
        total += unitBodies * sets
      }
    }
    if (total > 0) return total
  }

  const explicitSaved = Number(sum.order_details?.body_total ?? 0)
  return Number.isFinite(explicitSaved) ? explicitSaved : 0
}

export function buildDefaultFloorTasks(): OrderFloorTask[] {
  return DEFAULT_FLOOR_TASKS.map((t) => ({
    id: t.id,
    title: t.title,
    done: false,
    done_by: null,
    done_at: null,
    note: '',
  }))
}

/**
 * Upgrades legacy 5-step floor checklists (`shearing`, `powder_coating`, etc.)
 * to the 6 production stages while preserving completed steps, notes, and custom tasks.
 */
export function normalizeFloorTasksList(rawTasks?: OrderFloorTask[] | null): OrderFloorTask[] {
  if (!Array.isArray(rawTasks) || rawTasks.length === 0) {
    return buildDefaultFloorTasks()
  }
  const clean = rawTasks.map((t) => ({
    id: String(t.id),
    title: String(t.title),
    done: Boolean(t.done),
    done_by: t.done_by || null,
    done_at: t.done_at || null,
    note: t.note ? String(t.note) : '',
  }))
  const hasOnlyLegacyOrCustom = clean.some((t) =>
    t.id === 'shearing' || t.id === 'powder_coating' || t.id === 'assembly' || t.id === 'qc_packing',
  )
  if (!hasOnlyLegacyOrCustom) {
    return clean
  }
  const legacyById = new Map<string, OrderFloorTask>()
  const customTasks: OrderFloorTask[] = []
  for (const t of clean) {
    if (LEGACY_FLOOR_TASK_IDS.has(t.id)) legacyById.set(t.id, t)
    else customTasks.push(t)
  }
  const legacyIdMap: Record<string, string> = {
    trolley_fitting: 'assembly',
    bending: 'bending',
    pc: 'powder_coating',
  }
  const upgraded = DEFAULT_FLOOR_TASKS.map((t) => {
    const prev = legacyById.get(legacyIdMap[t.id] || '')
    return {
      id: t.id,
      title: t.title,
      done: Boolean(prev?.done),
      done_by: prev?.done ? prev.done_by || null : null,
      done_at: prev?.done ? prev.done_at || null : null,
      note: prev?.note ? String(prev.note) : '',
    }
  })
  return [...upgraded, ...customTasks]
}

export function normalizeOrderDetails(
  proj: Partial<Project>,
  wb?: Workbook | null,
): OrderDetails {
  const sum = proj?.summary || {}
  const existing: OrderDetails = sum.order_details && typeof sum.order_details === 'object'
    ? sum.order_details
    : {}
  const rawDate = existing.order_date || proj?.updated_at || proj?.created_at || new Date().toISOString()
  const isoDateOnly = String(rawDate).slice(0, 10)
  const existingTasks = normalizeFloorTasksList(existing.tasks)

  const existingPayments: OrderPaymentEntry[] = Array.isArray(existing.payments)
    ? existing.payments
        .map((pm) => ({
          id: String(pm.id || `${Date.now()}_${Math.random().toString(36).slice(2, 6)}`),
          amount: Math.round(Number(pm.amount) || 0),
          date: String(pm.date || isoDateOnly),
          note: pm.note ? String(pm.note) : '',
          recorded_by: pm.recorded_by || null,
        }))
        .filter((pm) => pm.amount !== 0 || Boolean(pm.note.trim()))
    : []
  const sumPayments = existingPayments.reduce((acc, pm) => acc + pm.amount, 0)
  const resolvedPaidAmount =
    existingPayments.length > 0
      ? sumPayments
      : Math.round(Number(existing.paid_amount) || 0)

  return {
    order_no: existing.order_no || '',
    order_date: isoDateOnly,
    pi_no: existing.pi_no || '',
    po_no: existing.po_no || '',
    color: existing.color || '',
    body_color: existing.body_color || (!existing.trolley_color && !existing.drive_color && existing.color && !String(existing.color).includes('Body:') ? existing.color : ''),
    trolley_color: existing.trolley_color || '',
    drive_color: existing.drive_color || '',
    assigned_to: existing.assigned_to || proj?.created_by || '',
    height_display: existing.height_display || computeHeightSummary(proj, wb),
    body_total:
      typeof existing.body_total === 'number' && existing.body_total > 0
        ? existing.body_total
        : computeOrderBodyTotal(proj),
    special_notes: existing.special_notes ?? (sum.notes || ''),
    tasks: existingTasks,
    bill_no: existing.bill_no || '',
    without_bill: existing.without_bill ?? isSpecialDiscountProject(proj),
    paid_amount: resolvedPaidAmount,
    payments: existingPayments,
    fitter_id: existing.fitter_id || '',
    fitter_name: existing.fitter_name || '',
    transporter_id: existing.transporter_id || '',
    transporter_name: existing.transporter_name || '',
    pending_at: existing.pending_at || '',
    manufacturing_started_at: existing.manufacturing_started_at || '',
    ready_at: existing.ready_at || '',
    dispatched_at: existing.dispatched_at || '',
    hold_at: existing.hold_at || '',
    hold_reason: existing.hold_reason || '',
    cancelled_at: existing.cancelled_at || '',
    cancel_reason: existing.cancel_reason || '',
    previous_mfg_status: existing.previous_mfg_status,
    sort_order: typeof existing.sort_order === 'number' && Number.isFinite(existing.sort_order) ? existing.sort_order : undefined,
    last_updated_by: existing.last_updated_by || proj?.updated_by || '',
    last_updated_at: existing.last_updated_at || proj?.updated_at || '',
    last_change_note: existing.last_change_note || '',
    change_history: Array.isArray(existing.change_history) ? existing.change_history : [],
  }
}

export function recordOrderChange(
  details: OrderDetails,
  actor?: string | null,
  note?: string | null,
): OrderDetails {
  const cleanActor = String(actor || '').trim()
  const cleanNote = String(note || '').trim()
  if (!cleanActor) return details
  const nowIso = new Date().toISOString()
  const entry: OrderChangeLogEntry = {
    by: cleanActor,
    at: nowIso,
    note: cleanNote || 'Updated order',
  }
  const prevHistory = Array.isArray(details.change_history) ? details.change_history : []
  return {
    ...details,
    last_updated_by: cleanActor,
    last_updated_at: nowIso,
    last_change_note: cleanNote || 'Updated order',
    change_history: [entry, ...prevHistory].slice(0, 30),
  }
}

export function canStaffSeeOrder(
  proj: Partial<Project> | null | undefined,
  savedClients?: Array<{ id?: string; name?: string; shared_with?: string[] }> | null,
  username?: string | null,
  userId?: string | null,
): boolean {
  if (!proj) return false
  if (isSpecialDiscountProject(proj)) return false
  const uLow = (username || '').trim().toLowerCase()
  const idLow = (userId || '').trim().toLowerCase()
  const creatorLow = String(proj.created_by || '').trim().toLowerCase()
  if (uLow && creatorLow === uLow) return true
  if (idLow && creatorLow === idLow) return true

  const assignedLow = String(proj.summary?.order_details?.assigned_to || '').trim().toLowerCase()
  if (uLow && assignedLow === uLow) return true

  const matchesList = (arr: any): boolean => {
    if (!Array.isArray(arr)) return false
    return arr.some((item) => {
      const s = String(item || '').trim().toLowerCase()
      return s === 'all' || s === '*' || (uLow && s === uLow) || (idLow && s === idLow)
    })
  }
  if (matchesList(proj.summary?.shared_with) || matchesList((proj as any).shared_with)) return true

  if (Array.isArray(savedClients) && savedClients.length > 0) {
    const cid = String(proj.summary?.client_id || proj.summary?.client_info?.client_id || '').trim()
    const bName = String(proj.summary?.client_info?.buyer_name || '').trim().toLowerCase()
    const linked =
      (cid ? savedClients.find((c) => c.id === cid) : undefined) ||
      (bName ? savedClients.find((c) => String(c.name || '').trim().toLowerCase() === bName) : undefined)
    if (linked && matchesList(linked.shared_with)) return true
  }
  return false
}

export function resolveOrderColorParts(details?: Partial<OrderDetails> | null): {
  bodyColor: string
  trolleyColor: string
  driveColor: string
} {
  if (!details) return { bodyColor: '', trolleyColor: '', driveColor: '' }
  const legacy = String(details.color || '').trim()
  const parsedBody = String(details.body_color || '').trim() || (!details.trolley_color && !details.drive_color && legacy && !legacy.includes('Body:') ? legacy : '')
  const parsedTrolley = String(details.trolley_color || '').trim()
  const parsedDrive = String(details.drive_color || '').trim()
  return {
    bodyColor: parsedBody,
    trolleyColor: parsedTrolley,
    driveColor: parsedDrive,
  }
}

export function formatOrderColorSummary(details?: Partial<OrderDetails> | null): string {
  if (!details) return ''
  const { bodyColor, trolleyColor, driveColor } = resolveOrderColorParts(details)
  const parts: string[] = []
  if (bodyColor) parts.push(`Body: ${bodyColor}`)
  if (trolleyColor) parts.push(`Trolley: ${trolleyColor}`)
  if (driveColor) parts.push(`Drive: ${driveColor}`)
  if (parts.length > 0) return parts.join(' / ')
  return String(details.color || '').trim()
}

export function getFloorTaskProgress(details?: OrderDetails | null): {
  completed: number
  total: number
  allDone: boolean
} {
  const tasks = Array.isArray(details?.tasks) ? details!.tasks! : []
  const total = tasks.length
  const completed = tasks.filter((t) => t.done).length
  return { completed, total, allDone: total > 0 && completed === total }
}

/**
 * Toggles a floor task and automatically determines `'ready'` vs `'manufacturing'`.
 */
export function applyFloorTaskToggle(
  details: OrderDetails,
  taskId: string,
  actorName?: string | null,
  forceDone?: boolean,
): {
  order_details: OrderDetails
  nextStatus: 'manufacturing' | 'ready'
  allDone: boolean
  completedCount: number
  totalCount: number
} {
  const now = new Date().toISOString()
  const baseTasks = Array.isArray(details.tasks) && details.tasks.length > 0
    ? details.tasks
    : buildDefaultFloorTasks()

  const nextTasks = baseTasks.map((t) => {
    if (t.id !== taskId) return t
    const nextDone = forceDone !== undefined ? forceDone : !t.done
    return {
      ...t,
      done: nextDone,
      done_by: nextDone ? actorName || 'Admin' : null,
      done_at: nextDone ? now : null,
    }
  })

  const completedCount = nextTasks.filter((t) => t.done).length
  const totalCount = nextTasks.length
  const allDone = totalCount > 0 && completedCount === totalCount

  return {
    order_details: {
      ...details,
      tasks: nextTasks,
      ready_at: allDone ? details.ready_at || now : '',
    },
    nextStatus: allDone ? 'ready' : 'manufacturing',
    allDone,
    completedCount,
    totalCount,
  }
}

export function updateFloorTaskNote(
  details: OrderDetails,
  taskId: string,
  note: string,
): OrderDetails {
  const baseTasks = Array.isArray(details.tasks) && details.tasks.length > 0
    ? details.tasks
    : buildDefaultFloorTasks()
  const nextTasks = baseTasks.map((t) =>
    t.id === taskId ? { ...t, note: note.trim() } : t,
  )
  return {
    ...details,
    tasks: nextTasks,
  }
}

export function addCustomFloorTask(details: OrderDetails, title: string, note = ''): OrderDetails {
  const clean = title.trim()
  if (!clean) return details
  const baseTasks = Array.isArray(details.tasks) && details.tasks.length > 0
    ? details.tasks
    : buildDefaultFloorTasks()
  const nextTask: OrderFloorTask = {
    id: `custom_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
    title: clean,
    done: false,
    done_by: null,
    done_at: null,
    note: note.trim(),
  }
  return {
    ...details,
    tasks: [...baseTasks, nextTask],
    ready_at: '',
  }
}

export function removeFloorTask(details: OrderDetails, taskId: string): {
  order_details: OrderDetails
  nextStatus: 'manufacturing' | 'ready'
  allDone: boolean
  completedCount: number
  totalCount: number
} {
  const now = new Date().toISOString()
  const baseTasks = Array.isArray(details.tasks) && details.tasks.length > 0
    ? details.tasks
    : buildDefaultFloorTasks()
  const nextTasks = baseTasks.filter((t) => t.id !== taskId)
  const completedCount = nextTasks.filter((t) => t.done).length
  const totalCount = nextTasks.length
  const allDone = totalCount > 0 && completedCount === totalCount
  return {
    order_details: {
      ...details,
      tasks: nextTasks,
      ready_at: allDone ? details.ready_at || now : '',
    },
    nextStatus: allDone ? 'ready' : 'manufacturing',
    allDone,
    completedCount,
    totalCount,
  }
}

export function validateDispatchOrder(
  proj: { summary?: any; inputs?: Overrides },
  billNo?: string | null,
): { valid: boolean; withoutBill: boolean; error?: string } {
  const withoutBill = isSpecialDiscountProject(proj)
  const cleanBill = (billNo || '').trim()
  if (!withoutBill && !cleanBill) {
    return {
      valid: false,
      withoutBill: false,
      error: 'Bill No is required before dispatching this order.',
    }
  }
  return { valid: true, withoutBill }
}

export function computeOrderFinancials(
  proj: { total?: number | null; inputs?: Overrides; summary?: any },
  details?: OrderDetails | null,
): {
  totalAmount: number
  paidAmount: number
  balanceAmount: number
} {
  const totalAmount = Math.round(
    resolveQuotationAmounts({
      total: proj?.total ?? null,
      inputs: proj?.inputs,
      summary: proj?.summary,
    }).withGst || 0,
  )
  const od = details || proj?.summary?.order_details || {}
  const entries = Array.isArray(od?.payments) ? od.payments : []
  const sumEntries = entries.reduce((acc: number, p: any) => acc + (Number(p?.amount) || 0), 0)
  const paidAmount = Math.round(
    entries.length > 0 ? sumEntries : (Number(od?.paid_amount) || 0),
  )
  return {
    totalAmount,
    paidAmount,
    balanceAmount: Math.round(totalAmount - paidAmount),
  }
}

export function addOrderPayment(
  details: OrderDetails,
  amount: number,
  note?: string,
  actor?: string | null,
  date?: string,
): OrderDetails {
  const parsed = Number(amount)
  const cleanAmt = Number.isFinite(parsed) ? Math.round(parsed) : 0
  const cleanNote = (note || '').trim()
  if (cleanAmt === 0 && !cleanNote) return details
  const prevPayments = Array.isArray(details.payments) ? [...details.payments] : []
  if (prevPayments.length === 0 && Number(details.paid_amount) !== 0 && !Number.isNaN(Number(details.paid_amount))) {
    prevPayments.push({
      id: `pay_init_${Date.now()}`,
      amount: Math.round(Number(details.paid_amount)),
      date: details.order_date || new Date().toISOString().slice(0, 10),
      note: 'Previous payment',
      recorded_by: actor || null,
    })
  }
  const entry: OrderPaymentEntry = {
    id: `pay_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
    amount: cleanAmt,
    date: date || new Date().toISOString().slice(0, 10),
    note: cleanNote,
    recorded_by: actor || null,
  }
  const nextPayments = [...prevPayments, entry]
  const paid_amount = nextPayments.reduce((acc, p) => acc + (Number(p.amount) || 0), 0)
  return {
    ...details,
    payments: nextPayments,
    paid_amount,
  }
}

export function removeOrderPayment(details: OrderDetails, paymentId: string): OrderDetails {
  const prevPayments = Array.isArray(details.payments) ? details.payments : []
  const nextPayments = prevPayments.filter((p) => p.id !== paymentId)
  const paid_amount = nextPayments.reduce((acc, p) => acc + (Number(p.amount) || 0), 0)
  return {
    ...details,
    payments: nextPayments,
    paid_amount,
  }
}

export function getOrderNumberSeq(orderNo?: string | null): number {
  const m = String(orderNo || '').match(/(\d+)\s*$/)
  return m ? parseInt(m[1], 10) || 0 : 0
}

/**
 * Extracts explicit FY tag from FY-prefixed Order Nos (e.g. "ORD/27-28/0001" or "ORD-27-28-0001").
 */
export function extractOrderFiscalYear(orderNo?: string | null): string | null {
  const s = String(orderNo || '').trim()
  if (!s) return null
  const m = s.match(/^ORD[\/-](\d{2}-\d{2})(?:[\/-]|$)/i) || s.match(/\b(\d{2}-\d{2})\//)
  return m ? m[1] : null
}

export function getFiscalYearSortKey(fy?: string | null): number {
  const m = String(fy || '').trim().match(/^(\d{2})-(\d{2})$/)
  return m ? parseInt(m[1], 10) * 100 + parseInt(m[2], 10) : 0
}

/**
 * Resolves the Financial Year ("26-27", "27-28", ...) an Order belongs to:
 * 1. Explicit FY embedded inside order_no (e.g. "ORD/27-28/0001")
 * 2. Order/Pipeline date (order_date / pending_at / manufacturing_started_at / dispatched_at / completed_at)
 * 3. Legacy plain "ORD-XXXX" without dates -> "26-27"
 * 4. Quotation project FY (getProjectFiscalYear)
 */
export function getOrderFiscalYear(project?: Partial<Project> | null, details?: OrderDetails | null): string {
  const od = details ?? project?.summary?.order_details
  const explicitFromOrd = extractOrderFiscalYear(od?.order_no)
  if (explicitFromOrd) return explicitFromOrd

  const dateCandidate =
    od?.order_date ||
    od?.pending_at ||
    od?.manufacturing_started_at ||
    od?.dispatched_at ||
    od?.completed_at
  if (dateCandidate) {
    return getFiscalYear(dateCandidate)
  }
  if (project?.created_at || project?.summary?.fy || project?.summary?.client_info?.qtn_no || project?.summary?.client_info?.date) {
    return getProjectFiscalYear(project)
  }
  if (od?.order_no && /^ORD-\d+$/i.test(String(od.order_no).trim())) {
    return '26-27'
  }
  return getFiscalYear()
}

export function predictNextOrderNumber(
  projects?: Array<Partial<Project>> | null,
  targetDate?: Date | string,
): string {
  const targetFy = getFiscalYear(targetDate)
  let maxSeq = 0
  for (const p of projects || []) {
    const od = p?.summary?.order_details
    if (!od?.order_no) continue
    const ordFy = getOrderFiscalYear(p, od)
    if (ordFy !== targetFy) continue
    const seq = getOrderNumberSeq(od.order_no)
    if (seq > maxSeq) maxSeq = seq
  }

  // Keep FY 26-27 sequence floor at 240 (ORD-0240+); reset to 0001 cleanly on every subsequent FY
  if (targetFy === '26-27') {
    const nextSeq = Math.max(maxSeq + 1, 240)
    return `ORD-${String(nextSeq).padStart(4, '0')}`
  }
  const nextSeq = maxSeq + 1
  return `ORD/${targetFy}/${String(nextSeq).padStart(4, '0')}`
}

export function sortOrdersNewestFirst<T extends { project: Project; details: OrderDetails }>(
  rows: T[],
  stage: 'pending' | 'manufacturing' | 'dispatched' | 'completed',
): T[] {
  const toMs = (iso?: string | null) => {
    if (!iso) return 0
    const t = new Date(iso).getTime()
    return Number.isNaN(t) ? 0 : t
  }
  const compareOrderNoDesc = (a: T, b: T): number => {
    const aSeq = getOrderNumberSeq(a.details.order_no)
    const bSeq = getOrderNumberSeq(b.details.order_no)
    if (aSeq > 0 && bSeq > 0) {
      const fyDiff =
        getFiscalYearSortKey(getOrderFiscalYear(b.project, b.details)) -
        getFiscalYearSortKey(getOrderFiscalYear(a.project, a.details))
      if (fyDiff !== 0) return fyDiff
    }
    return bSeq - aSeq
  }
  return [...rows].sort((a, b) => {
    if (stage === 'manufacturing') {
      const aSort = typeof a.details.sort_order === 'number' && Number.isFinite(a.details.sort_order) ? a.details.sort_order : null
      const bSort = typeof b.details.sort_order === 'number' && Number.isFinite(b.details.sort_order) ? b.details.sort_order : null
      if (aSort !== null && bSort !== null && aSort !== bSort) {
        return aSort - bSort
      }
      if (aSort === null && bSort !== null) return -1
      if (aSort !== null && bSort === null) return 1
      const seqDiff = compareOrderNoDesc(a, b)
      if (seqDiff !== 0) return seqDiff
      const mfgDiff =
        toMs(b.details.manufacturing_started_at || b.project.updated_at || b.project.created_at) -
        toMs(a.details.manufacturing_started_at || a.project.updated_at || a.project.created_at)
      return mfgDiff
    }
    if (stage === 'dispatched' || stage === 'completed') {
      const seqDiff = compareOrderNoDesc(a, b)
      if (seqDiff !== 0) return seqDiff
      const timeB = stage === 'completed'
        ? (b.details.completed_at || b.details.dispatched_at || b.project.updated_at)
        : (b.details.dispatched_at || b.project.updated_at)
      const timeA = stage === 'completed'
        ? (a.details.completed_at || a.details.dispatched_at || a.project.updated_at)
        : (a.details.dispatched_at || a.project.updated_at)
      return toMs(timeB) - toMs(timeA)
    }
    const pendingSeqDiff = compareOrderNoDesc(a, b)
    if (pendingSeqDiff !== 0) return pendingSeqDiff
    const pendDiff =
      toMs(b.details.pending_at || b.details.order_date || b.project.updated_at || b.project.created_at) -
      toMs(a.details.pending_at || a.details.order_date || a.project.updated_at || a.project.created_at)
    return pendDiff
  })
}

/**
 * Sorts an entire multi-stage Order Pipeline list strictly by (FY, Order No) sequence
 * (putting numbered orders ahead of unnumbered ones, descending by default).
 */
export function sortPipelineOrdersByOrderNo<T extends { project: Project; details: OrderDetails }>(
  rows: T[],
  direction: 'desc' | 'asc' = 'desc',
): T[] {
  const toMs = (iso?: string | null) => {
    if (!iso) return 0
    const t = new Date(iso).getTime()
    return Number.isNaN(t) ? 0 : t
  }
  const getDateMs = (r: T) =>
    toMs(
      r.details.order_date ||
        r.details.pending_at ||
        r.details.manufacturing_started_at ||
        r.details.ready_at ||
        r.details.dispatched_at ||
        r.details.completed_at ||
        r.project.updated_at ||
        r.project.created_at,
    )

  return [...rows].sort((a, b) => {
    const aSeq = getOrderNumberSeq(a.details.order_no)
    const bSeq = getOrderNumberSeq(b.details.order_no)
    if (aSeq > 0 && bSeq === 0) return -1
    if (bSeq > 0 && aSeq === 0) return 1
    if (aSeq > 0 && bSeq > 0) {
      const aFy = getFiscalYearSortKey(getOrderFiscalYear(a.project, a.details))
      const bFy = getFiscalYearSortKey(getOrderFiscalYear(b.project, b.details))
      if (aFy !== bFy) {
        return direction === 'asc' ? aFy - bFy : bFy - aFy
      }
      if (aSeq !== bSeq) {
        return direction === 'asc' ? aSeq - bSeq : bSeq - aSeq
      }
    }
    const aStr = String(a.details.order_no || '').trim()
    const bStr = String(b.details.order_no || '').trim()
    if (aStr !== bStr) {
      return direction === 'asc' ? aStr.localeCompare(bStr) : bStr.localeCompare(aStr)
    }
    return direction === 'asc' ? getDateMs(a) - getDateMs(b) : getDateMs(b) - getDateMs(a)
  })
}

/**
 * Returns valid step-by-step status dropdown options for a quotation.
 * Quoted / Negotiating -> Pending Order -> (Manufacturing -> Ready -> Dispatched in Order Pipeline).
 */
export function getAllowedQuoteSelectStatuses(
  currentStatus?: string | null,
  isAdminOrOwner = false,
  canMoveToPendingOrder = true,
): Array<{ value: string; label: string }> {
  const st = String(currentStatus || 'quoted').toLowerCase()
  if (!isAdminOrOwner) {
    if (isWonOrderStatus(st)) {
      return [{ value: st, label: getOrderStageLabel(st) }]
    }
    return [
      { value: 'quoted', label: 'Quoted' },
      { value: 'negotiating', label: 'Negotiating' },
      ...(canMoveToPendingOrder ? [{ value: 'pending_order', label: 'Pending Order' }] : []),
      { value: 'loss', label: 'Loss' },
    ]
  }
  if (st === 'manufacturing' || st === 'ready') {
    return [
      { value: st, label: getOrderStageLabel(st) },
      { value: 'on_hold', label: 'On Hold' },
      { value: 'cancelled', label: 'Cancelled' },
      { value: 'loss', label: 'Loss' },
    ]
  }
  if (st === 'on_hold') {
    return [
      { value: 'on_hold', label: 'On Hold' },
      { value: 'manufacturing', label: 'Manufacturing' },
      { value: 'cancelled', label: 'Cancelled' },
      { value: 'loss', label: 'Loss' },
    ]
  }
  if (st === 'cancelled') {
    return [
      { value: 'cancelled', label: 'Cancelled' },
      { value: 'pending_order', label: 'Pending Order' },
      { value: 'loss', label: 'Loss' },
    ]
  }
  if (st === 'dispatched') {
    return [
      { value: st, label: getOrderStageLabel(st) },
      { value: 'completed', label: 'Completed' },
      { value: 'loss', label: 'Loss' },
    ]
  }
  if (st === 'completed') {
    return [
      { value: st, label: getOrderStageLabel(st) },
      { value: 'dispatched', label: 'Dispatched' },
      { value: 'loss', label: 'Loss' },
    ]
  }
  return [
    { value: 'quoted', label: 'Quoted' },
    { value: 'negotiating', label: 'Negotiating' },
    { value: 'pending_order', label: 'Pending Order' },
    { value: 'loss', label: 'Loss' },
  ]
}

export interface OrderPipelineExcelRowInput {
  project: Project
  details: OrderDetails
  financials: { totalAmount: number; paidAmount: number; balanceAmount: number }
  heightStr: string
  bodyTotal: number
  clientName: string
  referralSource?: string
  qtnNo: string
}

export interface OrderPipelineExcelCellStyle {
  rowBgRgb: string
  statusTextRgb: string
  statusLabel: string
}

export const ORDER_PIPELINE_EXCEL_HEADERS = [
  'ORDER NO',
  'DATE',
  'PO NO',
  'STATUS',
  'QTN NO',
  'Amount',
  'BILL NO',
  'PARTY NAME',
  'HT',
  'BODY',
  'COLOR',
  'SALES PERSON',
] as const

export function resolveOrderPipelineExcelRowStyle(
  status?: string | null,
  balanceAmount = 0,
): OrderPipelineExcelCellStyle {
  const st = String(status || '').toLowerCase()
  if (st === 'completed') {
    return { rowBgRgb: 'C6EFCE', statusTextRgb: '006100', statusLabel: 'COMPLETED' }
  }
  if (st === 'dispatched') {
    if (balanceAmount > 0) {
      return { rowBgRgb: 'FCE4D6', statusTextRgb: '9A3412', statusLabel: 'DISPATCHED (PAYMENT DUE)' }
    }
    return { rowBgRgb: 'D9E1F2', statusTextRgb: '1E40AF', statusLabel: 'DISPATCHED' }
  }
  if (st === 'ready') {
    return { rowBgRgb: 'FEF08A', statusTextRgb: '854D0E', statusLabel: 'READY' }
  }
  if (st === 'on_hold') {
    return { rowBgRgb: 'F3E8FF', statusTextRgb: '6B21A8', statusLabel: 'ON HOLD' }
  }
  if (st === 'manufacturing') {
    return { rowBgRgb: 'FFFFFF', statusTextRgb: '1E293B', statusLabel: 'IN MANUFACTURING' }
  }
  if (st === 'pending_order' || st === 'won' || st === 'approved') {
    return { rowBgRgb: 'FFFFFF', statusTextRgb: '475569', statusLabel: 'PENDING ORDER' }
  }
  return { rowBgRgb: 'FFFFFF', statusTextRgb: '334155', statusLabel: getOrderStageLabel(st).toUpperCase() }
}

/**
 * Builds the Order Pipeline Excel worksheet (sorted strictly order-wise 1, 2, 3...)
 * matching exact columns + color-coded status rows + AutoFilter dropdowns.
 */
export function buildOrderPipelineExcelSheet(XLSX: any, inputRows: OrderPipelineExcelRowInput[]) {
  const ordered = sortPipelineOrdersByOrderNo(inputRows, 'asc')
  const aoa: Array<Array<string | number>> = [[...ORDER_PIPELINE_EXCEL_HEADERS]]
  const rowStyles: OrderPipelineExcelCellStyle[] = []
  const rowAmountFormulas: Array<{ bal: number; formula?: string }> = []

  for (const row of ordered) {
    const { project: p, details, financials, heightStr, bodyTotal, clientName, referralSource, qtnNo } = row
    const seq = getOrderNumberSeq(details.order_no)
    const rawOrderStr = String(details.order_no || '').trim()
    const orderNoCell: string | number = seq > 0 && /^\d+$/.test(rawOrderStr) ? seq : rawOrderStr || ''
    const dateStr = details.order_date || (details.pending_at || p.created_at || '').slice(0, 10) || ''
    const salesPerson =
      referralSource && referralSource !== 'Direct'
        ? referralSource
        : details.assigned_to || p.created_by || ''
    const stInfo = resolveOrderPipelineExcelRowStyle(p.status, financials.balanceAmount)
    rowStyles.push(stInfo)

    const totalAmt = Math.round(financials.totalAmount || 0)
    const paidAmt = Math.round(financials.paidAmount || 0)
    const balAmt = Math.round(financials.balanceAmount ?? Math.max(0, totalAmt - paidAmt))
    let amtFormula: string | undefined
    const rawPayments = Array.isArray(details.payments) ? details.payments : []
    const payTerms = rawPayments
      .map((pay) => Math.round(Number(pay?.amount) || 0))
      .filter((a) => a !== 0)
    if (payTerms.length > 0) {
      const expr = `${totalAmt}${payTerms.map((a) => (a > 0 ? `-${a}` : `+${Math.abs(a)}`)).join('')}`
      const payNet = payTerms.reduce((acc, a) => acc + a, 0)
      amtFormula = totalAmt - payNet === balAmt ? expr : (paidAmt > 0 ? `${totalAmt}-${paidAmt}` : undefined)
    } else if (paidAmt !== 0) {
      amtFormula = paidAmt > 0 ? `${totalAmt}-${paidAmt}` : `${totalAmt}+${Math.abs(paidAmt)}`
    }
    rowAmountFormulas.push({ bal: balAmt, formula: amtFormula })

    aoa.push([
      orderNoCell,
      dateStr,
      details.po_no || '',
      stInfo.statusLabel,
      qtnNo || '',
      balAmt,
      details.bill_no || '',
      clientName || '',
      heightStr || '',
      bodyTotal || 0,
      formatOrderColorSummary(details) || '',
      salesPerson,
    ])
  }

  const ws = XLSX.utils.aoa_to_sheet(aoa)
  const thinBorder = {
    top: { style: 'thin', color: { rgb: 'CBD5E1' } },
    bottom: { style: 'thin', color: { rgb: 'CBD5E1' } },
    left: { style: 'thin', color: { rgb: 'CBD5E1' } },
    right: { style: 'thin', color: { rgb: 'CBD5E1' } },
  }

  for (let c = 0; c < ORDER_PIPELINE_EXCEL_HEADERS.length; c++) {
    const addr = XLSX.utils.encode_cell({ r: 0, c })
    if (!ws[addr]) continue
    ws[addr].s = {
      font: { bold: true, color: { rgb: '0F172A' }, sz: 10 },
      fill: { fgColor: { rgb: 'F1F5F9' } },
      alignment: { horizontal: 'left', vertical: 'center' },
      border: thinBorder,
    }
  }

  for (let i = 0; i < rowStyles.length; i++) {
    const r = i + 1
    const stInfo = rowStyles[i]
    const amtMeta = rowAmountFormulas[i]
    for (let c = 0; c < ORDER_PIPELINE_EXCEL_HEADERS.length; c++) {
      const addr = XLSX.utils.encode_cell({ r, c })
      if (!ws[addr]) continue
      const isStatus = c === 3
      const isAmount = c === 5
      const isBody = c === 9
      const isOrderNo = c === 0
      if (isAmount && amtMeta?.formula) {
        ws[addr].t = 'n'
        ws[addr].v = amtMeta.bal
        ws[addr].f = amtMeta.formula
      }
      ws[addr].s = {
        font: {
          bold: isStatus || isOrderNo,
          color: { rgb: isStatus ? stInfo.statusTextRgb : '0F172A' },
          sz: 10,
        },
        fill: { fgColor: { rgb: stInfo.rowBgRgb } },
        alignment: { horizontal: isAmount || isBody ? 'right' : isOrderNo ? 'center' : 'left', vertical: 'center' },
        border: thinBorder,
        ...(isAmount || isBody ? { numFmt: '#,##0' } : {}),
      }
    }
  }

  ws['!cols'] = ORDER_PIPELINE_EXCEL_HEADERS.map((h, cIdx) => ({
    wch: Math.min(
      36,
      Math.max(
        h.length + 4,
        ...aoa.slice(1, 150).map((r) => String(r[cIdx] ?? '').length + 3),
      ),
    ),
  }))
  if (ordered.length > 0) {
    ws['!autofilter'] = {
      ref: XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: ordered.length, c: ORDER_PIPELINE_EXCEL_HEADERS.length - 1 } }),
    }
  }
  return { ws, orderedCount: ordered.length }
}
