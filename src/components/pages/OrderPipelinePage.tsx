import React, { useCallback, useEffect, useMemo, useState } from 'react'
import {
  api,
  invalidateProjectListCache,
  Member,
  mergeProjectLocks,
  OrderVendor,
  OrderVendorKind,
  Org,
  Project,
  ProjectStatus,
  Session,
} from '../../lib/api'
import { Workbook } from '../../lib/engine'
import {
  extractC2CTemplateDefaults,
  extractC2CTemplateFormulaOverrides,
  extractTemplateDefaults,
  extractTemplateFormulaOverrides,
  filterCutToCutOverrides,
  filterCutToCutTemplateDefaults,
} from '../../lib/model'
import { inr, resolveQuotationAmounts, timeAgo } from '../../lib/format'
import {
  addCustomFloorTask,
  addOrderPayment,
  applyFloorTaskToggle,
  buildOrderPipelineExcelSheet,
  canStaffSeeOrder,
  computeHeightSummary,
  computeOrderBodyTotal,
  computeOrderPowderTotal,
  computeOrderFinancials,
  formatOrderColorSummary,
  getFiscalYearSortKey,
  getFloorTaskProgress,
  getOrderFiscalYear,
  getOrderNumberSeq,
  getOrderStageColors,
  isSpecialDiscountProject,
  normalizeOrderDetails,
  OrderDetails,
  predictNextOrderNumber,
  recordOrderChange,
  removeFloorTask,
  removeOrderPayment,
  resolveOrderColorParts,
  sortOrdersNewestFirst,
  sortPipelineOrdersByOrderNo,
  updateFloorTaskNote,
  validateDispatchOrder,
} from '../../lib/orderWorkflow'
import { isFloorOperatorRole } from '../../lib/permissions'
import { getFiscalYear } from '../../lib/revision'
import {
  fetchClientsFromSupabase,
  getEffectiveProjectSharedWith,
  getSavedClients,
  invalidateClientsFetchCache,
  resolveProjectReferralSource,
  resolveSharedStaffNames,
  SavedClient,
} from '../../lib/clientDirectory'
import { EmptyGuide, Spinner, useSavePulse, useUI } from '../ui'
import { getViewState, setViewState } from '../../lib/viewState'
import {
  deleteOrgOrderColor,
  mergeOrderColorOptions,
  removeLocalSavedOrderColor,
  saveOrgOrderColorIfNew,
} from '../../lib/orderColors'
import { ColorComboField } from '../ui/ColorComboField'
import { ManufacturingStartModal } from '../ui/ManufacturingStartModal'
import { PendingOrderModal } from '../ui/PendingOrderModal'
import { ShearingHardwareViewerData, ShearingHardwareViewerModal } from '../ui/ShearingHardwareViewerModal'
import { useOrgSync } from '../../lib/orgSync'

interface Props {
  session: Session
  org: Org
  wb?: Workbook | null
  c2cWb?: Workbook | null
  onOpenProject: (projectId: string) => void
  onProjectsChanged?: () => void
}

type OrderSubTab = 'pending' | 'manufacturing' | 'dispatched' | 'completed' | 'payments' | 'vendors'
type PipelineSortMode = 'default' | 'order_desc' | 'order_asc' | 'balance_desc' | 'amount_desc' | 'date_desc'

function formatPipelineStageLabel(status?: string | null): string {
  const s = String(status || '').toLowerCase()
  if (s === 'quoted' || s === 'draft') return 'Quoted'
  if (s === 'negotiating') return 'Negotiating'
  if (s === 'pending_order' || s === 'won' || s === 'approved') return 'Pending Order'
  if (s === 'manufacturing') return 'Manufacturing'
  if (s === 'ready') return 'Ready'
  if (s === 'on_hold') return 'On Hold'
  if (s === 'cancelled') return 'Cancelled'
  if (s === 'dispatched') return 'Dispatched'
  if (s === 'completed') return 'Completed'
  return status ? String(status) : 'Unknown'
}

function pushOrderFieldDiff(
  diffs: string[],
  section: string,
  label: string,
  beforeVal: unknown,
  afterVal: unknown,
) {
  const b = String(beforeVal ?? '').trim()
  const a = String(afterVal ?? '').trim()
  if (b === a) return
  diffs.push(`[${section}] ${label}: ${b || '(none)'} → ${a || '(none)'}`)
}

export function OrderPipelinePage({
  session,
  org,
  wb,
  c2cWb,
  onOpenProject,
  onProjectsChanged,
}: Props) {
  const { toast, confirm } = useUI()
  const isAdminOrOwner = org.role === 'owner' || org.role === 'admin'
  const isOffice = org.role === 'office'
  const isFloorOperator = isFloorOperatorRole(org.role)
  const isStaffMember = !isAdminOrOwner && !isOffice && !isFloorOperator
  const canAccessOrderPipeline = isAdminOrOwner || isOffice || isFloorOperator || isStaffMember
  const [justSavedEdit, triggerSaveEditPulse] = useSavePulse()

  const [subTab, setSubTab] = useState<OrderSubTab>(() =>
    isFloorOperatorRole(org.role) || org.role === 'office'
      ? 'manufacturing'
      : getViewState<OrderSubTab>('order_pipeline:subTab', 'pending'),
  )
  const [mfgFilter, setMfgFilter] = useState<'all' | 'manufacturing' | 'ready' | 'on_hold' | 'cancelled'>(() =>
    getViewState<'all' | 'manufacturing' | 'ready' | 'on_hold' | 'cancelled'>('order_pipeline:mfgFilter', 'all'),
  )
  const [projects, setProjects] = useState<Project[]>([])
  const [savedClients, setSavedClients] = useState<SavedClient[]>(() => getSavedClients(org.id))
  const [members, setMembers] = useState<Member[]>([])
  const [vendors, setVendors] = useState<OrderVendor[]>([])
  const [loading, setLoading] = useState(true)
  const [savingId, setSavingId] = useState<string | null>(null)
  const [downloadingShearingId, setDownloadingShearingId] = useState<string | null>(null)
  const [viewingShearingId, setViewingShearingId] = useState<string | null>(null)
  const [shearingViewData, setShearingViewData] = useState<ShearingHardwareViewerData | null>(null)
  const [draggingOrderId, setDraggingOrderId] = useState<string | null>(null)
  const [dragOverOrderId, setDragOverOrderId] = useState<string | null>(null)
  const [search, setSearch] = useState<string>(() => getViewState<string>('order_pipeline:search', ''))
  const [showFilters, setShowFilters] = useState<boolean>(() =>
    getViewState<boolean>('order_pipeline:showFilters', false),
  )
  const [paymentFilter, setPaymentFilter] = useState<'all' | 'due' | 'settled'>(() =>
    getViewState<'all' | 'due' | 'settled'>('order_pipeline:paymentFilter', 'all'),
  )
  const [assignedFilter, setAssignedFilter] = useState<string>(() =>
    getViewState<string>('order_pipeline:assignedFilter', 'all'),
  )
  const [fitterFilter, setFitterFilter] = useState<string>(() =>
    getViewState<string>('order_pipeline:fitterFilter', 'all'),
  )
  const [transporterFilter, setTransporterFilter] = useState<string>(() =>
    getViewState<string>('order_pipeline:transporterFilter', 'all'),
  )
  const [billTypeFilter, setBillTypeFilter] = useState<'all' | 'gst' | 'no_bill'>(() =>
    getViewState<'all' | 'gst' | 'no_bill'>('order_pipeline:billTypeFilter', 'all'),
  )
  const [referralFilter, setReferralFilter] = useState<string>(() =>
    getViewState<string>('order_pipeline:referralFilter', 'all'),
  )
  const [dateFromFilter, setDateFromFilter] = useState<string>(() =>
    getViewState<string>('order_pipeline:dateFrom', ''),
  )
  const [dateToFilter, setDateToFilter] = useState<string>(() =>
    getViewState<string>('order_pipeline:dateTo', ''),
  )
  const [fyFilter, setFyFilter] = useState<string>(() =>
    getViewState<string>('order_pipeline:fyFilter', 'all'),
  )
  const [sortMode, setSortMode] = useState<PipelineSortMode>(() =>
    getViewState<PipelineSortMode>('order_pipeline:sortMode', 'default'),
  )
  const [payTypeFilter, setPayTypeFilter] = useState<'all' | 'received' | 'adjustments'>('all')
  const [payStageFilter, setPayStageFilter] = useState<'all' | 'pending' | 'manufacturing' | 'dispatched' | 'completed' | 'hold_cancel'>('all')
  const [exportingPayments, setExportingPayments] = useState(false)
  const [exportingCompleted, setExportingCompleted] = useState(false)
  const [exportingPipeline, setExportingPipeline] = useState(false)

  useEffect(() => {
    setViewState('order_pipeline:showFilters', showFilters)
  }, [showFilters])
  useEffect(() => {
    setViewState('order_pipeline:paymentFilter', paymentFilter)
  }, [paymentFilter])
  useEffect(() => {
    setViewState('order_pipeline:assignedFilter', assignedFilter)
  }, [assignedFilter])
  useEffect(() => {
    setViewState('order_pipeline:fitterFilter', fitterFilter)
  }, [fitterFilter])
  useEffect(() => {
    setViewState('order_pipeline:transporterFilter', transporterFilter)
  }, [transporterFilter])
  useEffect(() => {
    setViewState('order_pipeline:billTypeFilter', billTypeFilter)
  }, [billTypeFilter])
  useEffect(() => {
    setViewState('order_pipeline:referralFilter', referralFilter)
  }, [referralFilter])
  useEffect(() => {
    setViewState('order_pipeline:dateFrom', dateFromFilter)
  }, [dateFromFilter])
  useEffect(() => {
    setViewState('order_pipeline:dateTo', dateToFilter)
  }, [dateToFilter])
  useEffect(() => {
    setViewState('order_pipeline:fyFilter', fyFilter)
  }, [fyFilter])
  useEffect(() => {
    setViewState('order_pipeline:sortMode', sortMode)
  }, [sortMode])

  useEffect(() => {
    if (isFloorOperator) {
      if (subTab !== 'manufacturing') setSubTab('manufacturing')
      if (mfgFilter === 'cancelled' || mfgFilter === 'on_hold') setMfgFilter('all')
      return
    }
    if (isOffice && (subTab === 'vendors' || subTab === 'pending')) {
      setSubTab('manufacturing')
    }
    if (isOffice && subTab === 'completed') {
      setSubTab('manufacturing')
    }
  }, [isOffice, isFloorOperator, subTab, mfgFilter])

  useEffect(() => {
    if (isOffice && (mfgFilter === 'on_hold' || mfgFilter === 'cancelled')) {
      setMfgFilter('all')
    }
  }, [isOffice, mfgFilter])

  useEffect(() => {
    setViewState('order_pipeline:subTab', subTab)
  }, [subTab])

  useEffect(() => {
    setViewState('order_pipeline:mfgFilter', mfgFilter)
  }, [mfgFilter])

  useEffect(() => {
    setViewState('order_pipeline:search', search)
  }, [search])

  // Modals
  const [taskModalProjectId, setTaskModalProjectId] = useState<string | null>(null)
  const [customTaskInput, setCustomTaskInput] = useState('')
  const [customTaskNoteInput, setCustomTaskNoteInput] = useState('')
  const [editingTaskNoteId, setEditingTaskNoteId] = useState<string | null>(null)
  const [taskNoteDraft, setTaskNoteDraft] = useState('')
  const [readyDownloadBar, setReadyDownloadBar] = useState<{
    orderTag: string
    pdfName: string
    hwName: string
    triggerPdf: () => void
    triggerHw: (() => void) | null
  } | null>(null)
  const [editProjectId, setEditProjectId] = useState<string | null>(null)
  const [editDraft, setEditDraft] = useState<OrderDetails>({})
  const [editReminderDate, setEditReminderDate] = useState('')
  const [editReminderNote, setEditReminderNote] = useState('')
  const [editReminderCleared, setEditReminderCleared] = useState(false)

  const [dispatchProjectId, setDispatchProjectId] = useState<string | null>(null)
  const [dispatchBillNo, setDispatchBillNo] = useState('')
  const [dispatchFitterId, setDispatchFitterId] = useState('')
  const [dispatchTransporterId, setDispatchTransporterId] = useState('')
  const [dispatchNotes, setDispatchNotes] = useState('')

  const [showMoveQuoteModal, setShowMoveQuoteModal] = useState(false)
  const [quoteSearch, setQuoteSearch] = useState('')
  const [pendingPopupProject, setPendingPopupProject] = useState<Project | null>(null)
  const [mfgStartPopupProject, setMfgStartPopupProject] = useState<Project | null>(null)
  const [paymentModalProjectId, setPaymentModalProjectId] = useState<string | null>(null)
  const [historyModalProjectId, setHistoryModalProjectId] = useState<string | null>(null)
  const [completeModalProjectId, setCompleteModalProjectId] = useState<string | null>(null)
  const [completionNoteInput, setCompletionNoteInput] = useState('')
  const [payAmountInput, setPayAmountInput] = useState('')
  const [payDateInput, setPayDateInput] = useState(() => new Date().toISOString().slice(0, 10))
  const [payNoteInput, setPayNoteInput] = useState('')

  // Quick Add Vendor (Fitter / Transporter)
  const [quickVendorModal, setQuickVendorModal] = useState<{
    kind: OrderVendorKind
    targetProjectId?: string
  } | null>(null)
  const [vendorNameInput, setVendorNameInput] = useState('')
  const [vendorPhoneInput, setVendorPhoneInput] = useState('')
  const [vendorTabName, setVendorTabName] = useState('')
  const [vendorTabPhone, setVendorTabPhone] = useState('')
  const [vendorTabKind, setVendorTabKind] = useState<OrderVendorKind>('fitter')
  const [holdCancelModal, setHoldCancelModal] = useState<{
    project: Project
    action: 'hold' | 'cancel'
    reason: string
  } | null>(null)

  const loadAll = useCallback(async (forceRefresh = true, silent = false) => {
    if (!canAccessOrderPipeline) {
      if (!silent) setLoading(false)
      return
    }
    if (!silent) setLoading(true)
    try {
      if (forceRefresh && !silent) {
        invalidateProjectListCache(org.id)
        if (!isFloorOperator && !isOffice) {
          invalidateClientsFetchCache(org.id)
        }
      }
      const [projList, memberList, vendorList, clientList] = await Promise.all([
        api.projectList(session.token, org.id, true),
        isFloorOperator ? Promise.resolve([] as Member[]) : api.orgMembers(session.token, org.id).catch(() => [] as Member[]),
        isFloorOperator ? Promise.resolve([] as OrderVendor[]) : api.orderVendorList(session.token, org.id).catch(() => [] as OrderVendor[]),
        isFloorOperator || isOffice
          ? Promise.resolve([] as SavedClient[])
          : fetchClientsFromSupabase(session.token, org.id).catch(() => getSavedClients(org.id)),
      ])
      setProjects(Array.isArray(projList) ? projList : [])
      setMembers(Array.isArray(memberList) ? memberList : [])
      setVendors(Array.isArray(vendorList) ? vendorList : [])
      if (!isFloorOperator && !isOffice && Array.isArray(clientList)) {
        setSavedClients(clientList)
      }
    } catch (e: any) {
      if (!silent) toast(e?.message || 'Failed to load orders', 'err')
    } finally {
      if (!silent) setLoading(false)
    }
  }, [canAccessOrderPipeline, isFloorOperator, isOffice, session.token, org.id, toast])

  useEffect(() => {
    setSavedClients(getSavedClients(org.id))
  }, [org.id])

  useEffect(() => {
    const onClientsUpdated = (e: any) => {
      setSavedClients(e?.detail?.clients || getSavedClients(org.id))
    }
    window.addEventListener('examcalc:clients-updated', onClientsUpdated)
    return () => window.removeEventListener('examcalc:clients-updated', onClientsUpdated)
  }, [org.id])

  useEffect(() => {
    loadAll()
  }, [loadAll])

  useEffect(() => {
    const handleFocusOrder = (ev: Event) => {
      const detail = (ev as CustomEvent<{ orderNo?: string; qtnNo?: string; projectStatus?: string }>)?.detail
      if (!detail) return
      const st = String(detail.projectStatus || '').toLowerCase()
      if (!isFloorOperator) {
        if (!isOffice && (st === 'pending_order' || st === 'won' || st === 'quoted')) {
          setSubTab('pending')
        } else if (st === 'dispatched') {
          setSubTab('dispatched')
        } else if (st === 'completed') {
          if (!isOffice) setSubTab('completed')
        } else if (st === 'manufacturing' || st === 'ready' || st === 'on_hold' || st === 'cancelled') {
          setSubTab('manufacturing')
        }
      }
      const query = String(detail.orderNo || detail.qtnNo || '').trim()
      if (query) {
        setSearch(query)
      }
    }
    window.addEventListener('apollo:focus-order', handleFocusOrder)
    return () => window.removeEventListener('apollo:focus-order', handleFocusOrder)
  }, [isFloorOperator, isOffice])

  useOrgSync(org.id, ['projects', 'locks', 'clients', 'members', 'vendors'], (changed) => {
    if (changed.includes('clients') && !isFloorOperator && !isOffice) {
      invalidateClientsFetchCache(org.id)
    }
    if (changed.includes('projects') || changed.includes('clients') || changed.includes('members') || changed.includes('vendors')) {
      void loadAll(false, true)
    } else if (changed.includes('locks')) {
      api.orgActiveLocks(session.token, org.id)
        .then((locks) => setProjects((prev) => mergeProjectLocks(prev, locks)))
        .catch(() => {})
    }
  })

  const fitters = useMemo(() => vendors.filter((v) => v.kind === 'fitter'), [vendors])
  const transporters = useMemo(() => vendors.filter((v) => v.kind === 'transporter'), [vendors])
  const [colorRevision, setColorRevision] = useState(0)
  const savedColorItems = useMemo(() => vendors.filter((v) => v.kind === 'color'), [vendors])
  const nextOrderNoPreview = useMemo(() => predictNextOrderNumber(projects), [projects])
  const colorOptions = useMemo(
    () => mergeOrderColorOptions(vendors, org.id),
    [vendors, org.id, colorRevision],
  )

  const handleSaveOrderColor = async (colorName: string, showToast = true) => {
    await saveOrgOrderColorIfNew(session.token, org.id, colorName, colorOptions, (created) => {
      setVendors((prev) => [...prev.filter((v) => v.id !== created.id), created])
    })
    setColorRevision((r) => r + 1)
    if (showToast) toast(`Saved color: ${colorName.trim()}`)
  }

  const handleDeleteOrderColor = async (colorName: string) => {
    await deleteOrgOrderColor(session.token, org.id, colorName, vendors, (deletedId) => {
      setVendors((prev) => prev.filter((v) => v.id !== deletedId))
    })
    setColorRevision((r) => r + 1)
    toast(`Deleted color: ${colorName.trim()}`)
  }

  const assignablePeople = useMemo(() => {
    const names = new Set<string>()
    for (const m of members) {
      if (m.username) names.add(m.username)
    }
    for (const p of projects) {
      if (p.created_by) names.add(p.created_by)
      if (p.summary?.order_details?.assigned_to) {
        names.add(String(p.summary.order_details.assigned_to))
      }
      const sharedRes = resolveSharedStaffNames(getEffectiveProjectSharedWith(p, savedClients), members)
      for (const sn of sharedRes.names) names.add(sn)
    }
    return Array.from(names).sort()
  }, [members, projects, savedClients])

  const resolveClientName = (p: Project): string =>
    p.summary?.client_info?.buyer_name || p.summary?.client_name || '—'

  const resolveQtnNo = (p: Project): string =>
    p.summary?.client_info?.qtn_no || p.name || '—'

  const adminOwnerUsernames = useMemo(() => {
    const set = new Set<string>()
    for (const m of members) {
      if (m?.role === 'owner' || m?.role === 'admin') {
        if (m.username) set.add(m.username.toLowerCase().trim())
        if (m.id) set.add(String(m.id).toLowerCase().trim())
        if ((m as any).user_id) set.add(String((m as any).user_id).toLowerCase().trim())
      }
    }
    return set
  }, [members])

  const getEnrichedOrder = useCallback(
    (p: Project) => {
      const details = normalizeOrderDetails(p, wb)
      const amounts = resolveQuotationAmounts(p)
      const financials = computeOrderFinancials(p, details)
      const isNoGst = isSpecialDiscountProject(p)
      const heightStr = details.height_display || computeHeightSummary(p, wb)
      const bodyTotal = details.body_total || computeOrderBodyTotal(p)
      const sharedRes = resolveSharedStaffNames(getEffectiveProjectSharedWith(p, savedClients), members)
      const sharedLabel = sharedRes.label
      const nonAdminShared = sharedRes.names.filter(
        (n) => !adminOwnerUsernames.has(n.toLowerCase().trim()),
      )
      const officeStaffLabel =
        nonAdminShared.length > 0
          ? nonAdminShared.map((n) => `@${n}`).join(', ')
          : sharedRes.isAll
            ? 'All Staff'
            : p.created_by
              ? `@${p.created_by}`
              : details.assigned_to
                ? `@${details.assigned_to}`
                : '—'
      const qtnNo = resolveQtnNo(p)
      const orderFy = getOrderFiscalYear(p, details)
      return {
        project: p,
        details,
        orderFy,
        amounts,
        financials,
        isNoGst,
        heightStr,
        bodyTotal,
        sharedLabel,
        officeStaffLabel,
        clientName: resolveClientName(p),
        referralSource: resolveProjectReferralSource(p, savedClients),
        qtnNo,
        progress: getFloorTaskProgress(details),
      }
    },
    [wb, savedClients, members, adminOwnerUsernames],
  )

  const scopedProjects = useMemo(() => {
    return (projects || []).filter((p) => {
      if (!isAdminOrOwner && isSpecialDiscountProject(p)) return false
      if (isOffice && String(p.status || '').toLowerCase() === 'completed') return false
      if (!isStaffMember) return true
      return canStaffSeeOrder(p, savedClients, session.username, session.user_id)
    })
  }, [projects, isAdminOrOwner, isOffice, isStaffMember, savedClients, session.username, session.user_id])

  const referenceOptions = useMemo(() => {
    const map = new Map<string, string>()
    const add = (val?: string | null) => {
      const clean = String(val || '').trim()
      if (!clean) return
      const key = clean.toLowerCase()
      if (!map.has(key)) map.set(key, clean)
    }
    for (const c of savedClients) add(c?.referral_source)
    for (const p of scopedProjects) add(resolveProjectReferralSource(p, savedClients))
    return Array.from(map.values()).sort((a, b) => a.localeCompare(b))
  }, [savedClients, scopedProjects])

  const orderFyOptions = useMemo(() => {
    const set = new Set<string>([getFiscalYear()])
    for (const p of scopedProjects) {
      const fy = getOrderFiscalYear(p, p.summary?.order_details)
      if (fy) set.add(fy)
    }
    return Array.from(set).sort((a, b) => getFiscalYearSortKey(b) - getFiscalYearSortKey(a))
  }, [scopedProjects])

  const activeFilterCount = useMemo(() => {
    let n = 0
    if (!isFloorOperator && fyFilter !== 'all') n++
    if (!isFloorOperator && paymentFilter !== 'all') n++
    if (!isFloorOperator && assignedFilter !== 'all') n++
    if (!isFloorOperator && !isOffice && fitterFilter !== 'all') n++
    if (!isFloorOperator && transporterFilter !== 'all') n++
    if (!isFloorOperator && !isOffice && billTypeFilter !== 'all') n++
    if (!isFloorOperator && !isOffice && referralFilter !== 'all') n++
    if (!isFloorOperator && (dateFromFilter || dateToFilter)) n++
    if (sortMode !== 'default') n++
    return n
  }, [isFloorOperator, isOffice, fyFilter, paymentFilter, assignedFilter, fitterFilter, transporterFilter, billTypeFilter, referralFilter, dateFromFilter, dateToFilter, sortMode])

  const resetPipelineFilters = () => {
    setFyFilter('all')
    setPaymentFilter('all')
    setAssignedFilter('all')
    setFitterFilter('all')
    setTransporterFilter('all')
    setBillTypeFilter('all')
    setReferralFilter('all')
    setDateFromFilter('')
    setDateToFilter('')
    setSortMode('default')
  }

  const matchesPipelineFilters = useCallback(
    (row: ReturnType<typeof getEnrichedOrder>, stage: 'pending' | 'manufacturing' | 'dispatched' | 'completed' | 'payments'): boolean => {
      if (isFloorOperator) return true
      if (fyFilter !== 'all' && row.orderFy !== fyFilter) return false
      if (paymentFilter === 'due' && row.financials.balanceAmount <= 0) return false
      if (paymentFilter === 'settled' && row.financials.balanceAmount > 0) return false
      if (assignedFilter !== 'all') {
        const assignedLower = String(row.details.assigned_to || '').trim().toLowerCase()
        const creatorLower = String(row.project.created_by || '').trim().toLowerCase()
        const targetLower = assignedFilter.trim().toLowerCase()
        if (assignedFilter === '__unassigned__') {
          if (assignedLower) return false
        } else if (
          assignedLower !== targetLower &&
          creatorLower !== targetLower &&
          !row.sharedLabel.toLowerCase().includes(targetLower)
        ) {
          return false
        }
      }
      if (!isOffice && fitterFilter !== 'all') {
        if (fitterFilter === '__none__' ? Boolean(row.details.fitter_id) : row.details.fitter_id !== fitterFilter) {
          return false
        }
      }
      if (transporterFilter !== 'all') {
        if (transporterFilter === '__none__' ? Boolean(row.details.transporter_id) : row.details.transporter_id !== transporterFilter) {
          return false
        }
      }
      if (!isOffice && billTypeFilter !== 'all') {
        if (billTypeFilter === 'no_bill' && !row.isNoGst) return false
        if (billTypeFilter === 'gst' && row.isNoGst) return false
      }
      if (!isOffice && referralFilter !== 'all') {
        const refLow = String(row.referralSource || '').trim().toLowerCase()
        if (referralFilter === '__none__') {
          if (refLow) return false
        } else if (refLow !== referralFilter.trim().toLowerCase()) {
          return false
        }
      }
      if ((dateFromFilter || dateToFilter) && stage !== 'payments') {
        const rawDateStr =
          stage === 'completed'
            ? (row.details.completed_at || row.details.dispatched_at || row.details.order_date || row.project.updated_at)
            : stage === 'dispatched'
              ? (row.details.dispatched_at || row.details.order_date || row.project.updated_at)
              : stage === 'manufacturing'
                ? (row.details.manufacturing_started_at || row.details.order_date || row.project.updated_at)
                : (row.details.order_date || row.details.pending_at || row.project.created_at)
        const datePart = String(rawDateStr || '').slice(0, 10)
        if (!datePart) return false
        if (dateFromFilter && datePart < dateFromFilter) return false
        if (dateToFilter && datePart > dateToFilter) return false
      }
      return true
    },
    [isFloorOperator, isOffice, fyFilter, paymentFilter, assignedFilter, fitterFilter, transporterFilter, billTypeFilter, referralFilter, dateFromFilter, dateToFilter],
  )

  const applyPipelineSort = useCallback(
    (rows: ReturnType<typeof getEnrichedOrder>[], stage: 'pending' | 'manufacturing' | 'dispatched' | 'completed') => {
      if (sortMode === 'default') return sortOrdersNewestFirst(rows, stage)
      const toMs = (iso?: string | null) => {
        if (!iso) return 0
        const t = new Date(iso).getTime()
        return Number.isNaN(t) ? 0 : t
      }
      const getRowDateMs = (r: ReturnType<typeof getEnrichedOrder>) =>
        toMs(
          stage === 'completed'
            ? (r.details.completed_at || r.details.dispatched_at || r.project.updated_at)
            : stage === 'dispatched'
              ? (r.details.dispatched_at || r.project.updated_at)
              : stage === 'manufacturing'
                ? (r.details.manufacturing_started_at || r.project.updated_at)
                : (r.details.pending_at || r.details.order_date || r.project.updated_at),
        )
      return [...rows].sort((a, b) => {
        if (sortMode === 'order_desc') {
          const aSeq = getOrderNumberSeq(a.details.order_no)
          const bSeq = getOrderNumberSeq(b.details.order_no)
          if (aSeq > 0 && bSeq > 0) {
            const fyDiff = getFiscalYearSortKey(b.orderFy) - getFiscalYearSortKey(a.orderFy)
            if (fyDiff !== 0) return fyDiff
          }
          const diff = bSeq - aSeq
          return diff !== 0 ? diff : getRowDateMs(b) - getRowDateMs(a)
        }
        if (sortMode === 'order_asc') {
          const aSeq = getOrderNumberSeq(a.details.order_no)
          const bSeq = getOrderNumberSeq(b.details.order_no)
          if (aSeq === 0 && bSeq > 0) return 1
          if (bSeq > 0 && aSeq > 0) {
            const fyDiff = getFiscalYearSortKey(a.orderFy) - getFiscalYearSortKey(b.orderFy)
            if (fyDiff !== 0) return fyDiff
          }
          if (bSeq === 0 && aSeq > 0) return -1
          const diff = aSeq - bSeq
          return diff !== 0 ? diff : getRowDateMs(a) - getRowDateMs(b)
        }
        if (sortMode === 'balance_desc') {
          const diff = (b.financials.balanceAmount || 0) - (a.financials.balanceAmount || 0)
          return diff !== 0 ? diff : getOrderNumberSeq(b.details.order_no) - getOrderNumberSeq(a.details.order_no)
        }
        if (sortMode === 'amount_desc') {
          const diff = (b.financials.totalAmount || 0) - (a.financials.totalAmount || 0)
          return diff !== 0 ? diff : getOrderNumberSeq(b.details.order_no) - getOrderNumberSeq(a.details.order_no)
        }
        return getRowDateMs(b) - getRowDateMs(a)
      })
    },
    [sortMode],
  )

  const pendingOrders = useMemo(() => {
    if (isOffice || isFloorOperator) return []
    const q = search.trim().toLowerCase()
    const rows = scopedProjects
      .filter((p) => {
        if (p.is_archived) return false
        const st = String(p.status || '').toLowerCase()
        if (st !== 'pending_order' && st !== 'won' && st !== 'approved') return false
        if (!q) return true
        const od = p.summary?.order_details || {}
        const sharedTxt = resolveSharedStaffNames(getEffectiveProjectSharedWith(p, savedClients), members).label
        return `${p.name} ${resolveClientName(p)} ${resolveProjectReferralSource(p, savedClients)} ${resolveQtnNo(p)} ${od.order_no || ''} ${od.pi_no || ''} ${od.po_no || ''} ${od.color || ''} ${od.body_color || ''} ${od.trolley_color || ''} ${od.drive_color || ''} ${od.assigned_to || ''} ${od.last_updated_by || p.updated_by || ''} ${sharedTxt}`
          .toLowerCase()
          .includes(q)
      })
      .map(getEnrichedOrder)
      .filter((row) => matchesPipelineFilters(row, 'pending'))
    return applyPipelineSort(rows, 'pending')
  }, [isOffice, isFloorOperator, scopedProjects, search, savedClients, members, getEnrichedOrder, matchesPipelineFilters, applyPipelineSort])

  const manufacturingOrders = useMemo(() => {
    const q = search.trim().toLowerCase()
    const rows = scopedProjects
      .filter((p) => {
        if (p.is_archived) return false
        const st = String(p.status || '').toLowerCase()
        if (isFloorOperator && (st === 'cancelled' || st === 'on_hold')) return false
        if (mfgFilter === 'all') {
          if (st !== 'manufacturing' && st !== 'ready' && st !== 'on_hold') {
            return false
          }
        } else if (st !== mfgFilter) {
          return false
        }
        if (!q) return true
        const od = p.summary?.order_details || {}
        const remNote = p.summary?.reminder?.note || ''
        const sharedTxt = resolveSharedStaffNames(getEffectiveProjectSharedWith(p, savedClients), members).label
        return `${od.order_no || ''} ${od.color || ''} ${od.body_color || ''} ${od.trolley_color || ''} ${od.drive_color || ''} ${od.special_notes || ''} ${remNote} ${od.height_display || computeHeightSummary(p, wb)} ${p.name} ${resolveClientName(p)} ${resolveProjectReferralSource(p, savedClients)} ${resolveQtnNo(p)} ${od.pi_no || ''} ${od.po_no || ''} ${od.bill_no || ''} ${isOffice ? '' : od.fitter_name || ''} ${od.transporter_name || ''} ${od.assigned_to || ''} ${od.last_updated_by || p.updated_by || ''} ${sharedTxt} ${od.hold_reason || ''} ${od.cancel_reason || ''}`
          .toLowerCase()
          .includes(q)
      })
      .map(getEnrichedOrder)
      .filter((row) => matchesPipelineFilters(row, 'manufacturing'))
    return applyPipelineSort(rows, 'manufacturing')
  }, [scopedProjects, search, mfgFilter, isFloorOperator, savedClients, members, getEnrichedOrder, matchesPipelineFilters, applyPipelineSort, wb])

  const mfgStatusCounts = useMemo(() => {
    let mfg = 0
    let ready = 0
    let onHold = 0
    let cancelled = 0
    for (const p of scopedProjects) {
      if (p.is_archived) continue
      const st = String(p.status || '').toLowerCase()
      if (st === 'manufacturing') mfg++
      else if (st === 'ready') ready++
      else if (st === 'on_hold') onHold++
      else if (st === 'cancelled') cancelled++
    }
    return {
      mfg,
      ready,
      onHold: isFloorOperator ? 0 : onHold,
      cancelled: isFloorOperator ? 0 : cancelled,
      activeTotal: isFloorOperator ? mfg + ready : mfg + ready + onHold,
    }
  }, [scopedProjects, isFloorOperator])

  const allManufacturingCount = mfgStatusCounts.activeTotal

  const dispatchedOrders = useMemo(() => {
    const q = search.trim().toLowerCase()
    const rows = scopedProjects
      .filter((p) => {
        if (p.is_archived) return false
        if (String(p.status || '').toLowerCase() !== 'dispatched') return false
        if (!q) return true
        const od = p.summary?.order_details || {}
        const sharedTxt = resolveSharedStaffNames(getEffectiveProjectSharedWith(p, savedClients), members).label
        return `${od.order_no || ''} ${od.bill_no || ''} ${p.name} ${resolveClientName(p)} ${resolveProjectReferralSource(p, savedClients)} ${resolveQtnNo(p)} ${od.pi_no || ''} ${od.po_no || ''} ${isOffice ? '' : od.fitter_name || ''} ${od.transporter_name || ''} ${od.assigned_to || ''} ${od.last_updated_by || p.updated_by || ''} ${sharedTxt}`
          .toLowerCase()
          .includes(q)
      })
      .map(getEnrichedOrder)
      .filter((row) => matchesPipelineFilters(row, 'dispatched'))
    return applyPipelineSort(rows, 'dispatched')
  }, [isOffice, isFloorOperator, scopedProjects, search, savedClients, members, getEnrichedOrder, matchesPipelineFilters, applyPipelineSort])

  const completedOrders = useMemo(() => {
    if (isFloorOperator || isOffice) return []
    const q = search.trim().toLowerCase()
    const rows = scopedProjects
      .filter((p) => {
        if (p.is_archived) return false
        if (String(p.status || '').toLowerCase() !== 'completed') return false
        if (!q) return true
        const od = p.summary?.order_details || {}
        const sharedTxt = resolveSharedStaffNames(getEffectiveProjectSharedWith(p, savedClients), members).label
        return `${od.order_no || ''} ${od.bill_no || ''} ${p.name} ${resolveClientName(p)} ${resolveProjectReferralSource(p, savedClients)} ${resolveQtnNo(p)} ${od.pi_no || ''} ${od.po_no || ''} ${isOffice ? '' : od.fitter_name || ''} ${od.transporter_name || ''} ${od.assigned_to || ''} ${od.completion_note || ''} ${od.last_updated_by || p.updated_by || ''} ${sharedTxt}`
          .toLowerCase()
          .includes(q)
      })
      .map(getEnrichedOrder)
      .filter((row) => matchesPipelineFilters(row, 'completed'))
    return applyPipelineSort(rows, 'completed')
  }, [isFloorOperator, isOffice, scopedProjects, search, savedClients, members, getEnrichedOrder, matchesPipelineFilters, applyPipelineSort])

  const allPipelineExportRows = useMemo(() => {
    if (isFloorOperator) return []
    const q = search.trim().toLowerCase()
    const rows = scopedProjects
      .filter((p) => {
        if (p.is_archived) return false
        const st = String(p.status || '').toLowerCase()
        if (st === 'cancelled' || st === 'quoted' || st === 'negotiating' || st === 'draft' || st === 'shared' || st === 'lost' || st === 'loss') {
          return false
        }
        const isPending = st === 'pending_order' || st === 'won' || st === 'approved'
        const isMfg = st === 'manufacturing' || st === 'ready' || st === 'on_hold'
        const isDisp = st === 'dispatched'
        const isComp = st === 'completed'
        if (!isPending && !isMfg && !isDisp && !isComp) return false
        if (isOffice && (isPending || isComp)) return false
        if (!q) return true
        const od = p.summary?.order_details || {}
        const remNote = p.summary?.reminder?.note || ''
        const sharedTxt = resolveSharedStaffNames(getEffectiveProjectSharedWith(p, savedClients), members).label
        return `${od.order_no || ''} ${od.color || ''} ${od.body_color || ''} ${od.trolley_color || ''} ${od.drive_color || ''} ${od.special_notes || ''} ${remNote} ${od.height_display || computeHeightSummary(p, wb)} ${p.name} ${resolveClientName(p)} ${resolveProjectReferralSource(p, savedClients)} ${resolveQtnNo(p)} ${od.pi_no || ''} ${od.po_no || ''} ${od.bill_no || ''} ${isOffice ? '' : od.fitter_name || ''} ${od.transporter_name || ''} ${od.assigned_to || ''} ${od.completion_note || ''} ${od.hold_reason || ''} ${od.last_updated_by || p.updated_by || ''} ${sharedTxt}`
          .toLowerCase()
          .includes(q)
      })
      .map(getEnrichedOrder)
      .filter((row) => {
        const st = String(row.project.status || '').toLowerCase()
        const filterStage: 'pending' | 'manufacturing' | 'dispatched' | 'completed' =
          st === 'completed'
            ? 'completed'
            : st === 'dispatched'
              ? 'dispatched'
              : st === 'manufacturing' || st === 'ready' || st === 'on_hold'
                ? 'manufacturing'
                : 'pending'
        return matchesPipelineFilters(row, filterStage)
      })
    return sortPipelineOrdersByOrderNo(rows, sortMode === 'order_asc' ? 'asc' : 'desc')
  }, [isFloorOperator, isOffice, scopedProjects, search, savedClients, members, wb, getEnrichedOrder, matchesPipelineFilters, sortMode])

  const paymentLedgerRows = useMemo(() => {
    if (isFloorOperator) return []
    const q = search.trim().toLowerCase()
    const pipelineStatuses = new Set([
      'pending_order',
      'won',
      'approved',
      'manufacturing',
      'ready',
      'on_hold',
      'cancelled',
      'dispatched',
      'completed',
    ])
    type PaymentLedgerEntry = {
      key: string
      entry: { id: string; amount: number; date: string; note?: string; recorded_by?: string | null }
      entryOrderIdx: number
      row: ReturnType<typeof getEnrichedOrder>
      stageStatus: string
    }
    const items: PaymentLedgerEntry[] = []

    for (const p of scopedProjects) {
      if (p.is_archived) continue
      const st = String(p.status || '').toLowerCase()
      if (!pipelineStatuses.has(st)) continue
      if (isOffice && st === 'completed') continue
      if (payStageFilter === 'pending' && st !== 'pending_order' && st !== 'won' && st !== 'approved') continue
      if (payStageFilter === 'manufacturing' && st !== 'manufacturing' && st !== 'ready') continue
      if (payStageFilter === 'dispatched' && st !== 'dispatched') continue
      if (payStageFilter === 'completed' && st !== 'completed') continue
      if (payStageFilter === 'hold_cancel' && st !== 'on_hold' && st !== 'cancelled') continue

      const row = getEnrichedOrder(p)
      if (!matchesPipelineFilters(row, 'payments')) continue

      const rawPayments = Array.isArray(row.details.payments) ? row.details.payments : []
      const entries =
        rawPayments.length > 0
          ? rawPayments
          : row.financials.paidAmount !== 0
            ? [
                {
                  id: `legacy-${p.id}`,
                  amount: row.financials.paidAmount,
                  date: row.details.order_date || String(p.updated_at || p.created_at || '').slice(0, 10),
                  note: 'Recorded paid balance',
                  recorded_by: row.details.assigned_to || p.updated_by || null,
                },
              ]
            : []

      entries.forEach((pm, idx) => {
        const amt = Math.round(Number(pm.amount) || 0)
        if (payTypeFilter === 'received' && amt <= 0) return
        if (payTypeFilter === 'adjustments' && amt > 0) return

        const pmDate = String(pm.date || row.details.order_date || p.updated_at || '').slice(0, 10)
        if (dateFromFilter && (!pmDate || pmDate < dateFromFilter)) return
        if (dateToFilter && (!pmDate || pmDate > dateToFilter)) return

        if (q) {
          const hay = `${row.details.order_no || ''} ${row.details.bill_no || ''} ${row.qtnNo} ${row.clientName} ${row.details.pi_no || ''} ${row.details.po_no || ''} ${row.referralSource} ${pm.note || ''} ${pm.recorded_by || ''} ${pmDate} ${amt}`.toLowerCase()
          if (!hay.includes(q)) return
        }

        items.push({
          key: `${p.id}:${pm.id}:${idx}`,
          entry: { ...pm, amount: amt, date: pmDate },
          entryOrderIdx: idx,
          row,
          stageStatus: st,
        })
      })
    }

    items.sort((a, b) => {
      if (sortMode === 'amount_desc') {
        const diff = b.entry.amount - a.entry.amount
        if (diff !== 0) return diff
      } else if (sortMode === 'balance_desc') {
        const diff = b.row.financials.balanceAmount - a.row.financials.balanceAmount
        if (diff !== 0) return diff
      } else if (sortMode === 'order_desc') {
        return getOrderNumberSeq(b.row.details.order_no) - getOrderNumberSeq(a.row.details.order_no)
      } else if (sortMode === 'order_asc') {
        return getOrderNumberSeq(a.row.details.order_no) - getOrderNumberSeq(b.row.details.order_no)
      }
      const dateCmp = String(b.entry.date || '').localeCompare(String(a.entry.date || ''))
      if (dateCmp !== 0) return dateCmp
      if (a.row.project.id === b.row.project.id) return b.entryOrderIdx - a.entryOrderIdx
      return String(b.row.project.updated_at || '').localeCompare(String(a.row.project.updated_at || ''))
    })

    return items
  }, [
    isFloorOperator,
    isOffice,
    scopedProjects,
    search,
    payStageFilter,
    payTypeFilter,
    dateFromFilter,
    dateToFilter,
    sortMode,
    getEnrichedOrder,
    matchesPipelineFilters,
  ])

  const paymentLedgerSummary = useMemo(() => {
    let totalReceived = 0
    let totalAdjustments = 0
    let receivedCount = 0
    const seenOrders = new Map<string, number>()
    for (const item of paymentLedgerRows) {
      if (item.entry.amount > 0) {
        totalReceived += item.entry.amount
        receivedCount++
      } else if (item.entry.amount < 0) {
        totalAdjustments += Math.abs(item.entry.amount)
      }
      if (!seenOrders.has(item.row.project.id)) {
        seenOrders.set(item.row.project.id, item.row.financials.balanceAmount)
      }
    }
    let totalBalanceLeft = 0
    for (const bal of seenOrders.values()) totalBalanceLeft += bal
    return {
      totalReceived,
      totalAdjustments,
      netReceived: totalReceived - totalAdjustments,
      receivedCount,
      entryCount: paymentLedgerRows.length,
      orderCount: seenOrders.size,
      totalBalanceLeft,
    }
  }, [paymentLedgerRows])

  const handleExportPaymentsExcel = async () => {
    if (paymentLedgerRows.length === 0) {
      toast('No payment entries match the current view', 'err')
      return
    }
    setExportingPayments(true)
    try {
      const mod = await import('xlsx-js-style')
      const XLSX = (mod as any).default || mod
      const rows = paymentLedgerRows.map(({ entry, row, stageStatus }) => ({
        Date: entry.date || '—',
        'Order No': row.details.order_no || '—',
        'QTN No': row.qtnNo,
        Client: row.clientName,
        Stage: formatPipelineStageLabel(stageStatus),
        'Bill No': row.details.bill_no || '—',
        'PI No': row.details.pi_no || '—',
        'PO No': row.details.po_no || '—',
        Type: entry.amount > 0 ? 'Payment Received' : entry.amount < 0 ? 'Added Back' : 'Note',
        'Amount (INR)': entry.amount,
        Note: entry.note || '',
        'Recorded By': entry.recorded_by || '—',
        ...(isOffice ? {} : { 'Order Total (INR)': row.financials.totalAmount }),
        'Balance Left (INR)': row.financials.balanceAmount,
      }))
      const ws = XLSX.utils.json_to_sheet(rows)
      const wbOut = XLSX.utils.book_new()
      XLSX.utils.book_append_sheet(wbOut, ws, 'Payments')
      const today = new Date().toISOString().slice(0, 10)
      XLSX.writeFile(wbOut, `Order_Payments_${today}.xlsx`)
      toast(`Exported ${rows.length} payment entries`)
    } catch (e) {
      toast((e as Error).message || 'Failed to export payments', 'err')
    } finally {
      setExportingPayments(false)
    }
  }

  const buildOrderExportRow = useCallback(
    (row: ReturnType<typeof getEnrichedOrder>, includeStageMeta = false) => {
      const { project: p, details, financials, heightStr, bodyTotal, clientName, referralSource, qtnNo, sharedLabel, isNoGst } = row
      const colorParts = resolveOrderColorParts(details)
      const isSettled = financials.balanceAmount <= 0 && financials.totalAmount > 0
      const st = String(p.status || '').toLowerCase()
      const stageLabel =
        st === 'ready'
          ? 'Ready to Dispatch'
          : formatPipelineStageLabel(p.status)
      const taskProg = getFloorTaskProgress(details)

      if (includeStageMeta) {
        return {
          'Order No': details.order_no || '—',
          'Financial Year': `FY ${row.orderFy}`,
          Stage: stageLabel,
          'Floor Tasks': taskProg.total > 0 ? `${taskProg.completed}/${taskProg.total} Done` : '—',
          'Order Date': details.order_date || '—',
          'Mfg Started Date': details.manufacturing_started_at ? String(details.manufacturing_started_at).slice(0, 10) : '—',
          'Ready Date': details.ready_at ? String(details.ready_at).slice(0, 10) : '—',
          'Dispatched Date': details.dispatched_at ? String(details.dispatched_at).slice(0, 10) : '—',
          'Completed Date': details.completed_at ? String(details.completed_at).slice(0, 10) : '—',
          'QTN No': qtnNo,
          'Quotation Name': p.name || qtnNo,
          Client: clientName,
          Reference: referralSource || '—',
          'PI No': details.pi_no || '—',
          'PO No': details.po_no || '—',
          'Bill No': details.bill_no || '—',
          ...(!isOffice ? { 'Bill Type': isNoGst ? 'Special Discount' : 'GST' } : {}),
          Height: heightStr || '—',
          'Body Total': bodyTotal || 0,
          Color: formatOrderColorSummary(details) || '—',
          'Body Color': colorParts.bodyColor || '—',
          'Trolley Color': colorParts.trolleyColor || '—',
          'Drive Color': colorParts.driveColor || '—',
          ...(!isOffice && { Fitter: details.fitter_name || '—' }),
          Transportation: details.transporter_name || '—',
          'Assigned Staff': details.assigned_to || '—',
          'Shared With': sharedLabel || '—',
          'Total Amount (INR)': financials.totalAmount,
          'Paid Amount (INR)': financials.paidAmount,
          'Balance Left (INR)': financials.balanceAmount,
          'Payment Status': isSettled ? 'Settled' : financials.balanceAmount > 0 ? 'Due' : 'Settled',
          'Special Notes': details.special_notes || '',
          'Stage / Completion Note': details.completion_note || details.hold_reason || '',
        }
      }

      return {
        'Order No': details.order_no || '—',
        'Financial Year': `FY ${row.orderFy}`,
        'Order Date': details.order_date || '—',
        'Dispatched Date': details.dispatched_at ? String(details.dispatched_at).slice(0, 10) : '—',
        'Completed Date': details.completed_at ? String(details.completed_at).slice(0, 10) : '—',
        'QTN No': qtnNo,
        'Quotation Name': p.name || qtnNo,
        Client: clientName,
        Reference: referralSource || '—',
        'PI No': details.pi_no || '—',
        'PO No': details.po_no || '—',
        'Bill No': details.bill_no || '—',
        'Bill Type': isNoGst ? 'Special Discount' : 'GST',
        Height: heightStr || '—',
        'Body Total': bodyTotal || 0,
        Color: formatOrderColorSummary(details) || '—',
        'Body Color': colorParts.bodyColor || '—',
        'Trolley Color': colorParts.trolleyColor || '—',
        'Drive Color': colorParts.driveColor || '—',
        ...(!isOffice && { Fitter: details.fitter_name || '—' }),
        Transportation: details.transporter_name || '—',
        'Assigned Staff': details.assigned_to || '—',
        'Shared With': sharedLabel || '—',
        'Total Amount (INR)': financials.totalAmount,
        'Paid Amount (INR)': financials.paidAmount,
        'Balance Left (INR)': financials.balanceAmount,
        'Payment Status': isSettled ? 'Settled' : financials.balanceAmount > 0 ? 'Due' : 'Settled',
        'Special Notes': details.special_notes || '',
        'Completion Note': details.completion_note || '',
      }
    },
    [isOffice],
  )

  const handleExportCompletedExcel = async () => {
    if (completedOrders.length === 0) {
      toast('No completed orders match the current filter', 'err')
      return
    }
    setExportingCompleted(true)
    try {
      const mod = await import('xlsx-js-style')
      const XLSX = (mod as any).default || mod
      const rows = completedOrders.map((row) => buildOrderExportRow(row, false))
      const ws = XLSX.utils.json_to_sheet(rows)
      const wbOut = XLSX.utils.book_new()
      XLSX.utils.book_append_sheet(wbOut, ws, 'Completed Orders')
      const today = new Date().toISOString().slice(0, 10)
      XLSX.writeFile(wbOut, `Completed_Orders_${today}.xlsx`)
      toast(`Exported ${rows.length} completed order${rows.length === 1 ? '' : 's'}`)
    } catch (e) {
      toast((e as Error).message || 'Failed to export completed orders', 'err')
    } finally {
      setExportingCompleted(false)
    }
  }

  const handleExportPipelineExcel = async () => {
    if (allPipelineExportRows.length === 0) {
      toast('No pipeline orders match the current filter', 'err')
      return
    }
    setExportingPipeline(true)
    try {
      const mod = await import('xlsx-js-style')
      const XLSX = (mod as any).default || mod
      const { ws, orderedCount } = buildOrderPipelineExcelSheet(XLSX, allPipelineExportRows)
      const wbOut = XLSX.utils.book_new()
      XLSX.utils.book_append_sheet(wbOut, ws, 'Order Pipeline')
      const today = new Date().toISOString().slice(0, 10)
      XLSX.writeFile(wbOut, `Order_Pipeline_${today}.xlsx`)
      toast(`Exported ${orderedCount} pipeline order${orderedCount === 1 ? '' : 's'} (1, 2, 3 order-wise)`)
    } catch (e) {
      toast((e as Error).message || 'Failed to export order pipeline', 'err')
    } finally {
      setExportingPipeline(false)
    }
  }

  const openQuotedDeals = useMemo(() => {
    const q = quoteSearch.trim().toLowerCase()
    return scopedProjects.filter((p) => {
      if (p.is_archived) return false
      const st = String(p.status || '').toLowerCase()
      if (st !== 'quoted' && st !== 'negotiating' && st !== 'draft' && st !== 'shared') return false
      if (!q) return true
      return `${p.name} ${resolveClientName(p)} ${resolveQtnNo(p)}`.toLowerCase().includes(q)
    })
  }, [scopedProjects, quoteSearch])

  const kpiStats = useMemo(() => {
    const sumVal = (arr: ReturnType<typeof getEnrichedOrder>[]) =>
      arr.reduce((acc, item) => acc + (item.financials.totalAmount || 0), 0)
    const sumBal = (arr: ReturnType<typeof getEnrichedOrder>[]) =>
      arr.reduce((acc, item) => acc + (item.financials.balanceAmount || 0), 0)
    const sumBodies = (arr: ReturnType<typeof getEnrichedOrder>[]) =>
      arr.reduce((acc, item) => acc + (item.bodyTotal || 0), 0)
    const allMfgReady = sortOrdersNewestFirst(
      scopedProjects
        .filter((p) => !p.is_archived && (p.status === 'manufacturing' || p.status === 'ready'))
        .map(getEnrichedOrder),
      'manufacturing',
    )
    const mfgOnly = allMfgReady.filter((o) => String(o.project.status) === 'manufacturing')
    const readyOnly = allMfgReady.filter((o) => String(o.project.status) === 'ready')
    const pendingVal = sumVal(pendingOrders)
    const pendingBal = sumBal(pendingOrders)
    const pendingBodies = sumBodies(pendingOrders)
    const mfgVal = sumVal(mfgOnly)
    const mfgBal = sumBal(mfgOnly)
    const mfgBodies = sumBodies(mfgOnly)
    const readyVal = sumVal(readyOnly)
    const readyBal = sumBal(readyOnly)
    const readyBodies = sumBodies(readyOnly)
    const dispatchedVal = sumVal(dispatchedOrders)
    const dispatchedBal = sumBal(dispatchedOrders)
    const dispatchedBodies = sumBodies(dispatchedOrders)
    const completedVal = sumVal(completedOrders)
    const completedBal = sumBal(completedOrders)
    const completedBodies = sumBodies(completedOrders)
    const totalPipelineVal = pendingVal + mfgVal + readyVal + dispatchedVal + completedVal
    const totalBalToCollect = pendingBal + mfgBal + readyBal + dispatchedBal + completedBal
    const totalCollected = totalPipelineVal - totalBalToCollect
    const totalBodies = pendingBodies + mfgBodies + readyBodies + dispatchedBodies + completedBodies
    return {
      pendingCount: pendingOrders.length,
      pendingVal,
      pendingBal,
      pendingBodies,
      mfgCount: mfgOnly.length,
      mfgVal,
      mfgBal,
      mfgBodies,
      readyCount: readyOnly.length,
      readyVal,
      readyBal,
      readyBodies,
      dispatchedCount: dispatchedOrders.length,
      dispatchedVal,
      dispatchedBal,
      dispatchedBodies,
      completedCount: completedOrders.length,
      completedVal,
      completedBal,
      completedBodies,
      totalPipelineVal,
      totalBalToCollect,
      totalCollected,
      totalBodies,
    }
  }, [scopedProjects, pendingOrders, dispatchedOrders, completedOrders, getEnrichedOrder])

  const mfgTotalBodies = useMemo(
    () => manufacturingOrders.reduce((acc, row) => acc + (row.bodyTotal || 0), 0),
    [manufacturingOrders],
  )

  const persistOrderProject = async (
    proj: Project,
    nextStatus: ProjectStatus,
    nextDetails: OrderDetails,
    note: string,
    extraSummaryPatch?: Record<string, any>,
    orderChanges?: string[],
  ) => {
    setSavingId(proj.id)
    try {
    const stampedDetails = recordOrderChange(nextDetails, session.username, note)
    const { _order_transition_only: _omitFlag, ...restExtraPatch } = extraSummaryPatch || {}
    const cleanChanges: string[] = Array.isArray(orderChanges) ? [...orderChanges] : []
    const prevStLower = String(proj.status || '').toLowerCase()
    const nextStLower = String(nextStatus || '').toLowerCase()
    if (prevStLower !== nextStLower && !cleanChanges.some((c) => c.startsWith('[Order Stage]'))) {
      cleanChanges.push(
        `[Order Stage] Status: ${formatPipelineStageLabel(proj.status)} → ${formatPipelineStageLabel(nextStatus)}`,
      )
    }
    if (cleanChanges.length === 0 && note.trim()) {
      cleanChanges.push(note.trim())
    }
    const nextSummary = {
      ...(proj.summary || {}),
      ...restExtraPatch,
      order_details: {
        ...stampedDetails,
        without_bill: isSpecialDiscountProject(proj),
      },
    }
    const payloadSummary = {
      ...nextSummary,
      ...(_omitFlag ? { _order_transition_only: true } : {}),
      log_kind: 'order_pipeline',
      order_changes: cleanChanges,
    }
    await api.projectUpdate(
      session.token,
      proj.id,
      proj.name,
      nextStatus,
      proj.inputs || {},
      proj.formula_overrides || {},
      proj.total,
      payloadSummary,
      note,
    )
      setProjects((prev) =>
        prev.map((item) =>
          item.id === proj.id
            ? {
                ...item,
                status: nextStatus,
                summary: nextSummary,
                updated_by: session.username,
                updated_at: new Date().toISOString(),
              }
            : item,
        ),
      )
      onProjectsChanged?.()
    } catch (e: any) {
      toast(e?.message || 'Failed to save order update', 'err')
      throw e
    } finally {
      setSavingId(null)
    }
  }

  const handleConfirmMoveToPendingOrder = async (
    details: OrderDetails,
    nextRem?: { date: string; note: string; dismissed?: boolean } | null,
  ) => {
    if (!pendingPopupProject) return
    const prevOd = normalizeOrderDetails(pendingPopupProject, wb)
    const diffs: string[] = [
      `[Order Stage] Status: ${formatPipelineStageLabel(pendingPopupProject.status)} → Pending Order`,
    ]
    pushOrderFieldDiff(diffs, 'Order Details', 'Order No', prevOd.order_no, details.order_no)
    pushOrderFieldDiff(diffs, 'Order Details', 'Order Date', prevOd.order_date, details.order_date)
    pushOrderFieldDiff(diffs, 'Order Details', 'PI No', prevOd.pi_no, details.pi_no)
    pushOrderFieldDiff(diffs, 'Order Details', 'PO No', prevOd.po_no, details.po_no)
    pushOrderFieldDiff(diffs, 'Order Details', 'Color', formatOrderColorSummary(prevOd), formatOrderColorSummary(details))
    pushOrderFieldDiff(diffs, 'Order Details', 'Assigned To', prevOd.assigned_to, details.assigned_to)
    pushOrderFieldDiff(diffs, 'Order Details', 'Special Notes', prevOd.special_notes, details.special_notes)
    if (nextRem && nextRem.date) {
      pushOrderFieldDiff(
        diffs,
        'Order Details',
        'Reminder',
        pendingPopupProject.summary?.reminder?.date ? `${String(pendingPopupProject.summary.reminder.date).slice(0, 10)}` : '',
        `${nextRem.date.slice(0, 10)}${nextRem.note ? ` (${nextRem.note})` : ''}`,
      )
    }
    await persistOrderProject(
      pendingPopupProject,
      'pending_order',
      details,
      'Moved quotation to Pending Order',
      {
        _order_transition_only: true,
        ...(nextRem !== undefined ? { reminder: nextRem } : {}),
      },
      diffs,
    )
    toast(`${pendingPopupProject.name} moved to Pending Orders`)
    setPendingPopupProject(null)
  }

  const handleConfirmStartManufacturing = async (draftDetails: OrderDetails) => {
    const proj = mfgStartPopupProject
    if (!proj) return
    setSavingId(proj.id)
    try {
      const prevOd = normalizeOrderDetails(proj, wb)
      const details: OrderDetails = { ...draftDetails }
      if (!details.order_no) {
        details.order_no = await api.orderAssignNextNumber(session.token, org.id)
      }
      if (!details.manufacturing_started_at) {
        details.manufacturing_started_at = new Date().toISOString()
      }
      const existingMfgSorts = projects
        .filter((item) => ['manufacturing', 'ready', 'on_hold'].includes(String(item.status || '').toLowerCase()))
        .map((item) => item.summary?.order_details?.sort_order)
        .filter((v): v is number => typeof v === 'number' && Number.isFinite(v))
      if (details.sort_order === undefined) {
        details.sort_order = existingMfgSorts.length > 0 ? Math.min(...existingMfgSorts) - 10 : 0
      }
      const diffs: string[] = [
        `[Order Stage] Status: ${formatPipelineStageLabel(proj.status)} → Manufacturing`,
      ]
      pushOrderFieldDiff(diffs, 'Order Details', 'Order No', prevOd.order_no, details.order_no)
      pushOrderFieldDiff(diffs, 'Order Details', 'PI No', prevOd.pi_no, details.pi_no)
      pushOrderFieldDiff(diffs, 'Order Details', 'PO No', prevOd.po_no, details.po_no)
      pushOrderFieldDiff(diffs, 'Order Details', 'Color', formatOrderColorSummary(prevOd), formatOrderColorSummary(details))
      pushOrderFieldDiff(diffs, 'Order Details', 'Assigned To', prevOd.assigned_to, details.assigned_to)
      pushOrderFieldDiff(diffs, 'Order Details', 'Installation Fitter', prevOd.fitter_name, details.fitter_name)
      pushOrderFieldDiff(diffs, 'Order Details', 'Transporter', prevOd.transporter_name, details.transporter_name)
      pushOrderFieldDiff(diffs, 'Order Details', 'Special Notes', prevOd.special_notes, details.special_notes)
      await persistOrderProject(
        proj,
        'manufacturing',
        details,
        `Manufacturing started (${details.order_no})`,
        undefined,
        diffs,
      )
      setMfgStartPopupProject(null)
      toast(`Started Manufacturing: ${details.order_no}`)
    } catch (e: any) {
      toast(e?.message || 'Could not start manufacturing', 'err')
    } finally {
      setSavingId(null)
    }
  }

  const handleToggleFloorTask = async (proj: Project, taskId: string) => {
    const currentDetails = normalizeOrderDetails(proj, wb)
    const prevTasks = Array.isArray(currentDetails.tasks) ? currentDetails.tasks : []
    const prevTask = prevTasks.find((t) => t.id === taskId)
    const prevDone = Boolean(prevTask?.done)
    const prevDoneCount = prevTasks.filter((t) => t.done).length
    const prevTotal = prevTasks.length
    const taskTitle = prevTask?.title || taskId
    const { order_details, nextStatus, allDone, completedCount, totalCount } = applyFloorTaskToggle(
      currentDetails,
      taskId,
      session.username,
    )
    const nextDone = !prevDone
    const orderTag = order_details.order_no || proj.name
    const diffs: string[] = [
      `[Task] ${taskTitle}: ${prevDone ? 'Done' : 'Pending'} → ${nextDone ? 'Done' : 'Pending'}`,
      `[Checklist] Progress: ${prevDoneCount}/${prevTotal} → ${completedCount}/${totalCount}`,
    ]
    if (String(proj.status || '').toLowerCase() !== nextStatus) {
      diffs.push(
        `[Order Stage] Status: ${formatPipelineStageLabel(proj.status)} → ${formatPipelineStageLabel(nextStatus)}`,
      )
    }
    const noteText = allDone
      ? `${taskTitle} marked Done (${completedCount}/${totalCount}) — ${orderTag} marked Ready`
      : nextDone
        ? `Marked task "${taskTitle}" Done (${completedCount}/${totalCount}) on ${orderTag}`
        : `Reopened task "${taskTitle}" (Done → Pending, ${completedCount}/${totalCount}) on ${orderTag}`
    await persistOrderProject(
      proj,
      nextStatus,
      order_details,
      noteText,
      undefined,
      diffs,
    )
    if (allDone) {
      toast(`All floor tasks completed — Order marked READY!`)
    }
  }

  const handleAddCustomTask = async (proj: Project) => {
    const title = customTaskInput.trim()
    if (!title) return
    const currentDetails = normalizeOrderDetails(proj, wb)
    const prevTasks = Array.isArray(currentDetails.tasks) ? currentDetails.tasks : []
    const updated = addCustomFloorTask(currentDetails, title, customTaskNoteInput)
    const nextTotal = (updated.tasks || []).length
    const noteSuffix = customTaskNoteInput.trim() ? ` (Note: ${customTaskNoteInput.trim()})` : ''
    const diffs: string[] = [
      `[Task] Added Custom Task: (none) → ${title}${noteSuffix}`,
      `[Checklist] Total Tasks: ${prevTasks.length} → ${nextTotal}`,
    ]
    await persistOrderProject(
      proj,
      'manufacturing',
      updated,
      `Added custom task "${title}" (${updated.order_no || proj.name})`,
      undefined,
      diffs,
    )
    setCustomTaskInput('')
    setCustomTaskNoteInput('')
    toast(`Task "${title}" added`)
  }

  const handleSaveTaskNote = async (proj: Project, taskId: string, note: string) => {
    const currentDetails = normalizeOrderDetails(proj, wb)
    const targetTask = (currentDetails.tasks || []).find((t) => t.id === taskId)
    const taskTitle = targetTask?.title || 'Task'
    const prevNote = String(targetTask?.note || '').trim()
    const cleanNext = note.trim()
    if (prevNote === cleanNext) {
      setEditingTaskNoteId(null)
      setTaskNoteDraft('')
      return
    }
    const updated = updateFloorTaskNote(currentDetails, taskId, note)
    const orderTag = updated.order_no || proj.name
    const diffs: string[] = [
      `[Task Note] ${taskTitle}: ${prevNote || '(empty)'} → ${cleanNext || '(cleared)'}`,
    ]
    await persistOrderProject(
      proj,
      proj.status,
      updated,
      cleanNext
        ? `Updated note on task "${taskTitle}" (${orderTag}): ${cleanNext}`
        : `Cleared note on task "${taskTitle}" (${orderTag})`,
      undefined,
      diffs,
    )
    setEditingTaskNoteId(null)
    setTaskNoteDraft('')
    toast(cleanNext ? 'Task note saved' : 'Task note cleared')
  }

  const handleDeleteFloorTask = async (proj: Project, taskId: string, taskTitle?: string) => {
    const currentDetails = normalizeOrderDetails(proj, wb)
    const prevTasks = Array.isArray(currentDetails.tasks) ? currentDetails.tasks : []
    const removedTask = prevTasks.find((t) => t.id === taskId)
    const resolvedTitle = taskTitle || removedTask?.title || taskId
    const { order_details, nextStatus, allDone, completedCount, totalCount } = removeFloorTask(currentDetails, taskId)
    const orderTag = order_details.order_no || proj.name
    const diffs: string[] = [
      `[Task] Removed Task: ${resolvedTitle} → (removed)`,
      `[Checklist] Total Tasks: ${prevTasks.length} → ${totalCount} (${completedCount}/${totalCount} done)`,
    ]
    await persistOrderProject(
      proj,
      nextStatus,
      order_details,
      `Removed floor task "${resolvedTitle}" (${orderTag})`,
      undefined,
      diffs,
    )
    toast(allDone ? 'Task removed — remaining tasks complete, order marked READY' : 'Task removed')
  }

  const resolveShearingAndHardwareData = async (proj: Project) => {
    const [{ exportShearingSizePDF, prepareShearingSizeInputsFromWorkbook }, { exportHardwareListOnlyXLSX, exportHardwareListFromWorkbook }] = await Promise.all([
      import('../../lib/shearingPdfExport'),
      import('../../lib/excelExport'),
    ])
    const od = normalizeOrderDetails(proj, wb)
    const colorParts = resolveOrderColorParts(od)
    const exportOpts = {
      orderNo: od.order_no || '',
      bodyColor: colorParts.bodyColor,
      trolleyColor: colorParts.trolleyColor,
      driveColor: colorParts.driveColor,
    }
    const orderTag = (od.order_no || resolveQtnNo(proj) || 'Order').replace(/[^a-zA-Z0-9_-]+/g, '_')
    const pdfName = `${orderTag}_SHEARING_SIZE.pdf`
    const hwName = `${orderTag}_HARDWARE_LIST.xlsx`
    const fallbackC2cWb = c2cWb && c2cWb.sheets.size > 1 ? c2cWb : wb
    const buildC2cFallbackArgs = () => {
      const tplDef = proj.template_snapshot?.definition
      const c2cDefaults = tplDef ? extractC2CTemplateDefaults(tplDef) : {}
      const tplDefs = tplDef ? filterCutToCutTemplateDefaults(extractTemplateDefaults(tplDef), c2cDefaults) : {}
      const c2cTplFormulas = tplDef ? { ...extractTemplateFormulaOverrides(tplDef), ...extractC2CTemplateFormulaOverrides(tplDef) } : {}
      const projC2cOv = (proj.summary?.c2c_overrides && typeof proj.summary.c2c_overrides === 'object') ? proj.summary.c2c_overrides : {}
      const projC2cFo = (proj.summary?.c2c_formula_overrides && typeof proj.summary.c2c_formula_overrides === 'object') ? proj.summary.c2c_formula_overrides : {}
      const rawList =
        Array.isArray(proj.summary?.systems) && proj.summary.systems.length > 0
          ? proj.summary.systems
          : [{ name: 'SYSTEM A', quantity: 1, overrides: proj.inputs || {}, formulaOverrides: proj.formula_overrides || {} }]
      const c2cSystems = rawList.map((sys: any, idx: number) => ({
        ...sys,
        overrides: {
          ...filterCutToCutOverrides((sys?.overrides && Object.keys(sys.overrides).length > 0 ? sys.overrides : (idx === 0 ? proj.inputs : {})) || {}, c2cDefaults),
          ...projC2cOv,
          ...(sys?.c2c_overrides || {}),
        },
        formulaOverrides: {
          ...c2cTplFormulas,
          ...(sys?.formulaOverrides || proj.formula_overrides || {}),
          ...projC2cFo,
          ...(sys?.c2c_formula_overrides || {}),
        },
      }))
      return { tplDefs, c2cSystems }
    }
    const runWithFallbackC2cWb = <T,>(fn: (targetWb: Workbook, systemsList: any[]) => T): T | undefined => {
      if (!fallbackC2cWb) return undefined
      const { tplDefs, c2cSystems } = buildC2cFallbackArgs()
      const origDefs = fallbackC2cWb.getTemplateDefaults()
      try {
        if (Object.keys(tplDefs).length > 0) fallbackC2cWb.setTemplateDefaults(tplDefs)
        return fn(fallbackC2cWb, c2cSystems)
      } finally {
        fallbackC2cWb.setTemplateDefaults(origDefs)
      }
    }

    try {
      const res = await api.getShearingSheet(session.token, org.id, proj.id)
      const resolvedMeta = {
        orderNo: res.order_no || exportOpts.orderNo,
        bodyColor: res.body_color || exportOpts.bodyColor,
        trolleyColor: res.trolley_color || exportOpts.trolleyColor,
        driveColor: res.drive_color || exportOpts.driveColor,
      }
      const hasEdgeHw = res.systems.some((s) => Boolean(s.hardwareSheet))
      const triggerPdf = () => exportShearingSizePDF(res.systems, pdfName, resolvedMeta)
      const triggerHw = hasEdgeHw
        ? () => exportHardwareListOnlyXLSX(res.systems, hwName, { orderNo: resolvedMeta.orderNo })
        : (isAdminOrOwner && fallbackC2cWb && fallbackC2cWb.sheets.size > 1
            ? () => runWithFallbackC2cWb((targetWb, c2cSystems) => exportHardwareListFromWorkbook(targetWb, c2cSystems, hwName, { orderNo: resolvedMeta.orderNo }))
            : null)
      return {
        od,
        orderTag: od.order_no || proj.name,
        pdfName,
        hwName,
        meta: resolvedMeta,
        systems: res.systems,
        triggerPdf,
        triggerHw,
      }
    } catch (edgeErr: any) {
      if (isAdminOrOwner && fallbackC2cWb && fallbackC2cWb.sheets.size > 1) {
        const systems = runWithFallbackC2cWb((targetWb, c2cSystems) => prepareShearingSizeInputsFromWorkbook(targetWb, c2cSystems)) || []
        const triggerPdf = () => exportShearingSizePDF(systems, pdfName, exportOpts)
        const triggerHw = () => runWithFallbackC2cWb((targetWb, c2cSystems) => exportHardwareListFromWorkbook(targetWb, c2cSystems, hwName, { orderNo: exportOpts.orderNo }))
        return {
          od,
          orderTag: od.order_no || proj.name,
          pdfName,
          hwName,
          meta: exportOpts,
          systems,
          triggerPdf,
          triggerHw,
        }
      }
      throw edgeErr
    }
  }

  const handleViewShearingAndHardware = async (proj: Project) => {
    setViewingShearingId(proj.id)
    try {
      const resolved = await resolveShearingAndHardwareData(proj)
      setShearingViewData({
        orderTag: resolved.orderTag,
        meta: resolved.meta,
        systems: resolved.systems,
        onDownloadPdf: resolved.triggerPdf,
        onDownloadHw: resolved.triggerHw,
      })
    } catch (e: any) {
      toast(e?.message || 'Could not load Shearing Size & Hardware List view', 'err')
    } finally {
      setViewingShearingId(null)
    }
  }

  const handleDownloadShearingSize = async (proj: Project) => {
    setDownloadingShearingId(proj.id)
    try {
      const resolved = await resolveShearingAndHardwareData(proj)
      const { od, pdfName, hwName, triggerPdf, triggerHw } = resolved

      const runBothDownloads = (
        runPdf: () => void,
        runHw: (() => void) | null,
      ) => {
        let pdfOk = false
        let hwOk = false
        let firstErr: string | null = null
        try {
          runPdf()
          pdfOk = true
        } catch (pdfErr: any) {
          firstErr = pdfErr?.message || 'Shearing PDF generation failed'
        }
        if (runHw) {
          try {
            runHw()
            hwOk = true
          } catch (hwErr: any) {
            firstErr = firstErr || hwErr?.message || 'Hardware Excel generation failed'
          }
        }
        setReadyDownloadBar({ orderTag: od.order_no || proj.name, pdfName, hwName, triggerPdf: runPdf, triggerHw: runHw })
        const buyerName = String(proj.summary?.client_info?.buyer_name || '').trim()
        const orderLabel = od.order_no || proj.name
        const qtnLabel = resolveQtnNo(proj) || ''
        if (pdfOk) {
          void api.logDownloadActivity(session.token, org.id, {
            kind: 'pdf',
            what: `Shearing Size PDF (${orderLabel})`,
            fileName: pdfName,
            projectId: proj.id,
            projectName: proj.name,
            buyerName: buyerName || undefined,
            qtnNo: qtnLabel || undefined,
            orderNo: od.order_no || undefined,
            source: 'order_pipeline',
            logKind: 'order_pipeline',
          })
        }
        if (hwOk) {
          void api.logDownloadActivity(session.token, org.id, {
            kind: 'excel',
            what: `Hardware List Excel (${orderLabel})`,
            fileName: hwName,
            projectId: proj.id,
            projectName: proj.name,
            buyerName: buyerName || undefined,
            qtnNo: qtnLabel || undefined,
            orderNo: od.order_no || undefined,
            source: 'order_pipeline',
            logKind: 'order_pipeline',
          })
        }
        if (pdfOk && hwOk) {
          toast(`Downloaded Shearing Size PDF & Hardware List Excel (${od.order_no || proj.name})`)
        } else if (pdfOk && !runHw) {
          toast(`Downloaded Shearing Size PDF (${od.order_no || proj.name})`)
        } else if (pdfOk || hwOk) {
          toast(`${pdfOk ? 'Shearing PDF' : 'Hardware Excel'} downloaded (${firstErr || 're-download the other from bar above'})`, 'err')
        } else {
          throw new Error(firstErr || 'Download failed')
        }
      }

      runBothDownloads(triggerPdf, triggerHw)
    } catch (e: any) {
      toast(e?.message || 'Could not download Shearing Size PDF & Hardware List Excel', 'err')
    } finally {
      setDownloadingShearingId(null)
    }
  }

  const handleReorderManufacturingList = async (sourceId: string, targetIndex: number) => {
    if (!isAdminOrOwner || manufacturingOrders.length < 2) return
    const currentIds = manufacturingOrders.map((r) => r.project.id)
    const fromIdx = currentIds.indexOf(sourceId)
    if (fromIdx === -1 || targetIndex < 0 || targetIndex >= currentIds.length || fromIdx === targetIndex) return

    const reordered = [...manufacturingOrders]
    const [moved] = reordered.splice(fromIdx, 1)
    reordered.splice(targetIndex, 0, moved)

    const orderRankMap = new Map<string, number>()
    reordered.forEach((row, idx) => {
      orderRankMap.set(row.project.id, (idx + 1) * 10)
    })

    // Ensure active mfg items hidden by a current filter keep unique ranks after the reordered block
    let nextExtraRank = (reordered.length + 1) * 10
    for (const item of projects) {
      if (item.is_archived) continue
      const st = String(item.status || '').toLowerCase()
      if ((st === 'manufacturing' || st === 'ready' || st === 'on_hold') && !orderRankMap.has(item.id)) {
        orderRankMap.set(item.id, nextExtraRank)
        nextExtraRank += 10
      }
    }

    const updatesToSave: Array<{ proj: Project; nextSummary: any }> = []
    const nextProjects = projects.map((item) => {
      const rank = orderRankMap.get(item.id)
      if (rank === undefined) return item
      const od = normalizeOrderDetails(item, wb)
      if (od.sort_order === rank) return item
      const nextSummary = {
        ...(item.summary || {}),
        order_details: {
          ...od,
          sort_order: rank,
          without_bill: isSpecialDiscountProject(item),
        },
      }
      updatesToSave.push({ proj: item, nextSummary })
      return { ...item, summary: nextSummary }
    })

    if (updatesToSave.length === 0) return
    setProjects(nextProjects)

    try {
      const movedTag = moved.details.order_no || moved.project.name
      await Promise.all(
        updatesToSave.map(({ proj, nextSummary }) => {
          const ordNo = nextSummary.order_details?.order_no || proj.name
          const oldSort = proj.summary?.order_details?.sort_order
          const newSort = nextSummary.order_details?.sort_order
          const isPrimaryMoved = proj.id === sourceId
          const seqDiff = isPrimaryMoved
            ? `[Order Queue] Priority Position: Row #${fromIdx + 1} → Row #${targetIndex + 1}`
            : `[Order Queue] Priority Position: ${oldSort ?? 'Default'} → #${Math.round((Number(newSort) || 10) / 10)}`
          return api.projectUpdate(
            session.token,
            proj.id,
            proj.name,
            proj.status,
            proj.inputs || {},
            proj.formula_overrides || {},
            proj.total,
            {
              ...nextSummary,
              log_kind: 'order_pipeline',
              order_changes: [seqDiff],
            },
            isPrimaryMoved
              ? `Moved ${movedTag} to row #${targetIndex + 1} in Manufacturing queue`
              : `Shifted manufacturing queue slot (${ordNo})`,
          )
        }),
      )
      onProjectsChanged?.()
      toast('Manufacturing order sequence updated')
    } catch (e: any) {
      toast(e?.message || 'Failed to save new sequence', 'err')
      loadAll(true)
    }
  }

  const openEditModal = (proj: Project) => {
    const od = normalizeOrderDetails(proj, wb)
    const cp = resolveOrderColorParts(od)
    setEditProjectId(proj.id)
    setEditDraft({
      ...od,
      body_color: cp.bodyColor,
      trolley_color: cp.trolleyColor,
      drive_color: cp.driveColor,
    })
    const rem = proj.summary?.reminder
    if (rem && !rem.dismissed && rem.date) {
      setEditReminderDate(String(rem.date).slice(0, 16))
      setEditReminderNote(rem.note || '')
      setEditReminderCleared(false)
    } else {
      setEditReminderDate('')
      setEditReminderNote('')
      setEditReminderCleared(false)
    }
  }

  const handleSaveEditModal = async () => {
    const proj = projects.find((p) => p.id === editProjectId)
    if (!proj) return
    const existingOd = normalizeOrderDetails(proj, wb)
    const matchedFitter = fitters.find((f) => f.id === editDraft.fitter_id)
    const matchedTrans = transporters.find((t) => t.id === editDraft.transporter_id)
    const cleanBodyColor = (editDraft.body_color || '').trim()
    const cleanTrolleyColor = (editDraft.trolley_color || '').trim()
    const cleanDriveColor = (editDraft.drive_color || '').trim()
    await Promise.all([
      cleanBodyColor ? handleSaveOrderColor(cleanBodyColor, false) : Promise.resolve(),
      cleanTrolleyColor ? handleSaveOrderColor(cleanTrolleyColor, false) : Promise.resolve(),
      cleanDriveColor ? handleSaveOrderColor(cleanDriveColor, false) : Promise.resolve(),
    ])
    const colorSummary = formatOrderColorSummary({
      body_color: cleanBodyColor,
      trolley_color: cleanTrolleyColor,
      drive_color: cleanDriveColor,
      color: editDraft.color || '',
    })
    const sanitizedDraft: OrderDetails = isOffice
      ? {
          ...existingOd,
          ...(String(proj.status || '').toLowerCase() !== 'pending_order' &&
          String(proj.status || '').toLowerCase() !== 'won' &&
          String(proj.status || '').toLowerCase() !== 'approved'
            ? { order_no: (editDraft.order_no || '').trim() }
            : {}),
          order_date: editDraft.order_date || existingOd.order_date,
          pi_no: editDraft.pi_no || '',
          po_no: editDraft.po_no || '',
          body_color: cleanBodyColor,
          trolley_color: cleanTrolleyColor,
          drive_color: cleanDriveColor,
          color: colorSummary,
          assigned_to: editDraft.assigned_to || '',
          bill_no: (editDraft.bill_no || '').trim(),
          transporter_id: editDraft.transporter_id || '',
          transporter_name: editDraft.transporter_id ? (matchedTrans?.name || editDraft.transporter_name || '') : '',
        }
      : isStaffMember
        ? {
            ...existingOd,
            order_date: editDraft.order_date || existingOd.order_date,
            pi_no: editDraft.pi_no || '',
            po_no: editDraft.po_no || '',
            body_color: cleanBodyColor,
            trolley_color: cleanTrolleyColor,
            drive_color: cleanDriveColor,
            color: colorSummary,
            bill_no: (editDraft.bill_no || '').trim(),
            fitter_id: editDraft.fitter_id || '',
            fitter_name: editDraft.fitter_id ? (matchedFitter?.name || editDraft.fitter_name || '') : '',
            transporter_id: editDraft.transporter_id || '',
            transporter_name: editDraft.transporter_id ? (matchedTrans?.name || editDraft.transporter_name || '') : '',
            special_notes: editDraft.special_notes ?? existingOd.special_notes ?? '',
          }
        : {
            ...editDraft,
            order_no: (editDraft.order_no || '').trim(),
            body_color: cleanBodyColor,
            trolley_color: cleanTrolleyColor,
            drive_color: cleanDriveColor,
            color: colorSummary,
            fitter_name: editDraft.fitter_id ? (matchedFitter?.name || editDraft.fitter_name || '') : '',
            transporter_name: editDraft.transporter_id ? (matchedTrans?.name || editDraft.transporter_name || '') : '',
          }
    const nextReminder = editReminderCleared
      ? null
      : editReminderDate
        ? { date: editReminderDate, note: editReminderNote.trim(), dismissed: false }
        : proj.summary?.reminder
    const diffs: string[] = []
    pushOrderFieldDiff(diffs, 'Order Details', 'Order No', existingOd.order_no, sanitizedDraft.order_no)
    pushOrderFieldDiff(diffs, 'Order Details', 'Order Date', existingOd.order_date, sanitizedDraft.order_date)
    pushOrderFieldDiff(diffs, 'Order Details', 'PI No', existingOd.pi_no, sanitizedDraft.pi_no)
    pushOrderFieldDiff(diffs, 'Order Details', 'PO No', existingOd.po_no, sanitizedDraft.po_no)
    const oldCp = resolveOrderColorParts(existingOd)
    pushOrderFieldDiff(diffs, 'Order Details', 'Body Color', oldCp.bodyColor, cleanBodyColor)
    pushOrderFieldDiff(diffs, 'Order Details', 'Trolley Color', oldCp.trolleyColor, cleanTrolleyColor)
    pushOrderFieldDiff(diffs, 'Order Details', 'Drive Color', oldCp.driveColor, cleanDriveColor)
    pushOrderFieldDiff(diffs, 'Order Details', 'Assigned To', existingOd.assigned_to, sanitizedDraft.assigned_to)
    pushOrderFieldDiff(diffs, 'Order Details', 'Bill No', existingOd.bill_no, sanitizedDraft.bill_no)
    pushOrderFieldDiff(diffs, 'Order Details', 'Installation Fitter', existingOd.fitter_name, sanitizedDraft.fitter_name)
    pushOrderFieldDiff(diffs, 'Order Details', 'Transporter', existingOd.transporter_name, sanitizedDraft.transporter_name)
    pushOrderFieldDiff(diffs, 'Order Details', 'Special Notes', existingOd.special_notes, sanitizedDraft.special_notes)
    const prevRemText = proj.summary?.reminder?.date
      ? `${String(proj.summary.reminder.date).slice(0, 10)}${proj.summary.reminder.note ? ` (${proj.summary.reminder.note})` : ''}`
      : ''
    const nextRemText = nextReminder?.date
      ? `${String(nextReminder.date).slice(0, 10)}${nextReminder.note ? ` (${nextReminder.note})` : ''}`
      : ''
    pushOrderFieldDiff(diffs, 'Order Details', 'Reminder', prevRemText, nextRemText)
    await persistOrderProject(
      proj,
      proj.status,
      sanitizedDraft,
      `Updated order details (${sanitizedDraft.order_no || proj.name})`,
      { reminder: nextReminder },
      diffs,
    )
    triggerSaveEditPulse()
    setEditProjectId(null)
    toast('Order details updated')
  }

  const openDispatchModal = (proj: Project) => {
    const od = normalizeOrderDetails(proj, wb)
    setDispatchProjectId(proj.id)
    setDispatchBillNo(od.bill_no || '')
    setDispatchFitterId(od.fitter_id || '')
    setDispatchTransporterId(od.transporter_id || '')
    setDispatchNotes(od.special_notes || '')
  }

  const handleConfirmDispatch = async () => {
    const proj = projects.find((p) => p.id === dispatchProjectId)
    if (!proj) return
    const check = validateDispatchOrder(proj, dispatchBillNo)
    if (!check.valid) {
      toast(check.error || 'Bill No is required to dispatch.', 'err')
      return
    }
    const od = normalizeOrderDetails(proj, wb)
    const matchedFitter = fitters.find((f) => f.id === dispatchFitterId)
    const matchedTrans = transporters.find((t) => t.id === dispatchTransporterId)
    const updated: OrderDetails = {
      ...od,
      bill_no: dispatchBillNo.trim(),
      ...(!isOffice && {
        fitter_id: dispatchFitterId || '',
        fitter_name: matchedFitter?.name || od.fitter_name || '',
      }),
      transporter_id: dispatchTransporterId || '',
      transporter_name: matchedTrans?.name || od.transporter_name || '',
      special_notes: isOffice ? (od.special_notes || '') : dispatchNotes.trim(),
      dispatched_at: new Date().toISOString(),
    }
    const diffs: string[] = [
      `[Order Stage] Status: ${formatPipelineStageLabel(proj.status)} → Dispatched`,
    ]
    pushOrderFieldDiff(diffs, 'Order Details', 'Bill No', od.bill_no, updated.bill_no)
    pushOrderFieldDiff(diffs, 'Order Details', 'Installation Fitter', od.fitter_name, updated.fitter_name)
    pushOrderFieldDiff(diffs, 'Order Details', 'Transporter', od.transporter_name, updated.transporter_name)
    pushOrderFieldDiff(diffs, 'Order Details', 'Special Notes', od.special_notes, updated.special_notes)
    await persistOrderProject(
      proj,
      'dispatched',
      updated,
      updated.bill_no
        ? `Order dispatched (${od.order_no || proj.name} · Bill No: ${updated.bill_no})`
        : `Order dispatched (${od.order_no || proj.name})`,
      undefined,
      diffs,
    )
    setDispatchProjectId(null)
    toast(
      updated.bill_no
        ? `Dispatched ${updated.order_no || proj.name} · Bill #${updated.bill_no}`
        : `Dispatched ${updated.order_no || proj.name}`,
    )
  }

  const openPaymentModal = (projId: string) => {
    setPaymentModalProjectId(projId)
    setPayAmountInput('')
    setPayDateInput(new Date().toISOString().slice(0, 10))
    setPayNoteInput('')
  }

  const handleAddOrderPayment = async (e: React.FormEvent) => {
    e.preventDefault()
    const proj = projects.find((p) => p.id === paymentModalProjectId)
    if (!proj) return
    const rawAmt = payAmountInput.trim()
    const parsed = rawAmt === '' ? 0 : Number(rawAmt)
    if (rawAmt !== '' && !Number.isFinite(parsed)) {
      toast('Enter a valid number (or leave blank to save a note)', 'err')
      return
    }
    const amt = Math.round(parsed)
    const cleanNote = payNoteInput.trim()
    if (amt === 0 && !cleanNote) {
      toast('Enter an amount (e.g. 50000 or -200) or write a note', 'err')
      return
    }
    const od = normalizeOrderDetails(proj, wb)
    const prevFin = computeOrderFinancials(proj, od)
    const updated = addOrderPayment(od, amt, cleanNote, session.username, payDateInput)
    const nextFin = computeOrderFinancials(proj, updated)
    const noteSummary =
      amt > 0
        ? `Minused ₹${amt.toLocaleString('en-IN')}`
        : amt < 0
          ? `Adjusted +₹${Math.abs(amt).toLocaleString('en-IN')}`
          : `Added note`
    const diffs: string[] = []
    if (amt !== 0) {
      diffs.push(
        `[Payment] Balance Left: ${inr(prevFin.balanceAmount)} → ${inr(nextFin.balanceAmount)} (${amt > 0 ? `-${inr(amt)}` : `+${inr(Math.abs(amt))}`})`,
      )
      diffs.push(
        `[Payment] Paid Total: ${inr(prevFin.paidAmount)} → ${inr(nextFin.paidAmount)}`,
      )
    }
    if (cleanNote) {
      diffs.push(`[Payment] Entry Note: (none) → ${cleanNote}`)
    }
    await persistOrderProject(
      proj,
      proj.status,
      updated,
      `${noteSummary} on ${od.order_no || proj.name}${cleanNote ? ` (${cleanNote})` : ''}`,
      undefined,
      diffs,
    )
    setPayAmountInput('')
    setPayNoteInput('')
    toast(
      amt > 0
        ? `Minused ${inr(amt)} from balance`
        : amt < 0
          ? `Added ${inr(Math.abs(amt))} adjustment to balance`
          : 'Note saved to payment history',
    )
  }

  const handleDeleteOrderPayment = async (proj: Project, paymentId: string) => {
    const od = normalizeOrderDetails(proj, wb)
    const prevFin = computeOrderFinancials(proj, od)
    const removedEntry = (od.payments || []).find((pm) => pm.id === paymentId)
    const updated = removeOrderPayment(od, paymentId)
    const nextFin = computeOrderFinancials(proj, updated)
    const entryAmt = Number(removedEntry?.amount || 0)
    const diffs: string[] = [
      `[Payment] Removed Entry: ${entryAmt !== 0 ? inr(entryAmt) : removedEntry?.note || 'Entry'} → (removed)`,
      `[Payment] Balance Left: ${inr(prevFin.balanceAmount)} → ${inr(nextFin.balanceAmount)}`,
    ]
    await persistOrderProject(
      proj,
      proj.status,
      updated,
      `Removed payment entry (${od.order_no || proj.name})`,
      undefined,
      diffs,
    )
    toast('Payment entry removed')
  }

  const handleInlineVendorChange = async (
    proj: Project,
    kind: OrderVendorKind,
    vendorId: string,
  ) => {
    if (isOffice && kind === 'fitter') return
    const od = normalizeOrderDetails(proj, wb)
    const matched = vendors.find((v) => v.id === vendorId)
    const prevVendorName = kind === 'fitter' ? (od.fitter_name || '') : (od.transporter_name || '')
    const nextVendorName = matched?.name || ''
    const updated: OrderDetails =
      kind === 'fitter'
        ? { ...od, fitter_id: vendorId, fitter_name: nextVendorName }
        : { ...od, transporter_id: vendorId, transporter_name: nextVendorName }
    const diffs: string[] = []
    pushOrderFieldDiff(
      diffs,
      'Order Details',
      kind === 'fitter' ? 'Installation Fitter' : 'Transporter',
      prevVendorName,
      nextVendorName,
    )
    await persistOrderProject(
      proj,
      proj.status,
      updated,
      `Assigned ${kind === 'fitter' ? 'Installation Fitter' : 'Transporter'} on ${od.order_no || proj.name}: ${nextVendorName || 'None'}`,
      undefined,
      diffs,
    )
  }

  const handleConfirmHoldOrCancel = async (e: React.FormEvent) => {
    e.preventDefault()
    if (!holdCancelModal) return
    const { project: proj, action, reason } = holdCancelModal
    const od = normalizeOrderDetails(proj, wb)
    const nowIso = new Date().toISOString()
    const cleanReason = reason.trim()
    if (action === 'hold') {
      const prevStage = proj.status === 'ready' ? 'ready' : proj.status === 'pending_order' ? 'pending_order' : 'manufacturing'
      const nextDetails: OrderDetails = {
        ...od,
        previous_mfg_status: prevStage,
        hold_at: nowIso,
        hold_reason: cleanReason,
      }
      const diffs: string[] = [
        `[Order Stage] Status: ${formatPipelineStageLabel(proj.status)} → On Hold`,
      ]
      if (cleanReason) diffs.push(`[Order] Hold Reason: (none) → ${cleanReason}`)
      await persistOrderProject(
        proj,
        'on_hold',
        nextDetails,
        `Order placed On Hold (${od.order_no || proj.name})${cleanReason ? `: ${cleanReason}` : ''}`,
        undefined,
        diffs,
      )
      setHoldCancelModal(null)
      toast(`${od.order_no || proj.name} placed On Hold`)
    } else {
      const nextDetails: OrderDetails = {
        ...od,
        cancelled_at: nowIso,
        cancel_reason: cleanReason,
      }
      const diffs: string[] = [
        `[Order Stage] Status: ${formatPipelineStageLabel(proj.status)} → Cancelled`,
      ]
      if (cleanReason) diffs.push(`[Order] Cancel Reason: (none) → ${cleanReason}`)
      await persistOrderProject(
        proj,
        'cancelled',
        nextDetails,
        `Order cancelled (${od.order_no || proj.name})${cleanReason ? `: ${cleanReason}` : ''}`,
        undefined,
        diffs,
      )
      setHoldCancelModal(null)
      toast(`${od.order_no || proj.name} cancelled`)
    }
  }

  const handleResumeFromHold = async (proj: Project) => {
    const od = normalizeOrderDetails(proj, wb)
    const progress = getFloorTaskProgress(od)
    const restoredStatus: ProjectStatus =
      progress.allDone || od.previous_mfg_status === 'ready' ? 'ready' : 'manufacturing'
    const nextDetails: OrderDetails = {
      ...od,
      hold_at: '',
      hold_reason: '',
    }
    const diffs: string[] = [
      `[Order Stage] Status: On Hold → ${restoredStatus === 'ready' ? 'Ready' : 'Manufacturing'}`,
    ]
    await persistOrderProject(
      proj,
      restoredStatus,
      nextDetails,
      `Resumed manufacturing (${od.order_no || proj.name})`,
      undefined,
      diffs,
    )
    toast(`${od.order_no || proj.name} resumed to ${restoredStatus === 'ready' ? 'Ready' : 'Manufacturing'}`)
  }

  const handleRestoreCancelledOrder = async (proj: Project) => {
    const od = normalizeOrderDetails(proj, wb)
    const nextDetails: OrderDetails = {
      ...od,
      cancelled_at: '',
      cancel_reason: '',
    }
    const diffs: string[] = [
      `[Order Stage] Status: Cancelled → Pending Order`,
    ]
    await persistOrderProject(
      proj,
      'pending_order',
      nextDetails,
      `Restored cancelled order (${od.order_no || proj.name}) to Pending Order`,
      undefined,
      diffs,
    )
    toast(`${od.order_no || proj.name} restored to Pending Orders`)
  }

  const handleRevertPendingToQuoted = async (proj: Project) => {
    if (!isAdminOrOwner) return
    if (proj.active_lock && !proj.active_lock.is_mine) {
      toast(`"${proj.name}" is currently open by @${proj.active_lock.username}. Wait until they close it first.`, 'err')
      return
    }
    const od = normalizeOrderDetails(proj, wb)
    const label = proj.name || od.order_no || 'this order'
    const ok = await confirm({
      title: `Move "${label}" back to Quoted?`,
      body: 'This removes the order from Pending Orders in Order Pipeline and sets its status back to Quoted. Any saved PI/PO or payment notes remain intact.',
      confirmLabel: 'Move to Quoted',
      danger: true,
    })
    if (!ok) return
    const diffs: string[] = [
      `[Order Stage] Status: ${formatPipelineStageLabel(proj.status)} → Quoted`,
    ]
    await persistOrderProject(
      proj,
      'quoted',
      od,
      `Moved from Pending Order back to Quoted (${proj.name})`,
      { _order_transition_only: true },
      diffs,
    )
    toast(`${proj.name} moved back to Quoted`)
  }

  const openCompleteOrderModal = (proj: Project) => {
    if (!isAdminOrOwner) return
    if (proj.active_lock && !proj.active_lock.is_mine) {
      toast(`"${proj.name}" is currently open by @${proj.active_lock.username}. Wait until they close it first.`, 'err')
      return
    }
    const od = normalizeOrderDetails(proj, wb)
    setCompleteModalProjectId(proj.id)
    setCompletionNoteInput(od.completion_note || '')
  }

  const handleConfirmCompleteOrder = async (e: React.FormEvent) => {
    e.preventDefault()
    if (!isAdminOrOwner || !completeModalProjectId) return
    const proj = projects.find((p) => p.id === completeModalProjectId)
    if (!proj) return
    const od = normalizeOrderDetails(proj, wb)
    const cleanNote = completionNoteInput.trim()
    const nowIso = new Date().toISOString()
    const nextDetails: OrderDetails = {
      ...od,
      completed_at: od.completed_at || nowIso,
      completion_note: cleanNote,
    }
    const diffs: string[] = [
      `[Order Stage] Status: ${formatPipelineStageLabel(proj.status)} → Completed`,
    ]
    if (cleanNote) {
      diffs.push(`[Order] Completion Note: ${od.completion_note || '(none)'} → ${cleanNote}`)
    }
    await persistOrderProject(
      proj,
      'completed',
      nextDetails,
      `Order marked Completed (${od.order_no || proj.name})${cleanNote ? `: ${cleanNote}` : ''}`,
      { _order_transition_only: true },
      diffs,
    )
    setCompleteModalProjectId(null)
    setCompletionNoteInput('')
    toast(`${od.order_no || proj.name} moved to Completed`)
  }

  const handleRevertCompletedToDispatched = async (proj: Project) => {
    if (!isAdminOrOwner) return
    if (proj.active_lock && !proj.active_lock.is_mine) {
      toast(`"${proj.name}" is currently open by @${proj.active_lock.username}. Wait until they close it first.`, 'err')
      return
    }
    const od = normalizeOrderDetails(proj, wb)
    const label = od.order_no || proj.name || 'this order'
    const ok = await confirm({
      title: `Move "${label}" back to Dispatched?`,
      body: 'This returns the order from Completed back to Dispatched so you can update dispatch or payment settlement details.',
      confirmLabel: 'Move to Dispatched',
    })
    if (!ok) return
    const nextDetails: OrderDetails = {
      ...od,
      completed_at: '',
    }
    const diffs: string[] = [
      `[Order Stage] Status: Completed → Dispatched`,
    ]
    await persistOrderProject(
      proj,
      'dispatched',
      nextDetails,
      `Moved from Completed back to Dispatched (${od.order_no || proj.name})`,
      { _order_transition_only: true },
      diffs,
    )
    toast(`${od.order_no || proj.name} moved back to Dispatched`)
  }

  const handleQuickAddVendor = async () => {
    if (!quickVendorModal) return
    const clean = vendorNameInput.trim()
    if (!clean) {
      toast('Enter a name first', 'err')
      return
    }
    try {
      const created = await api.orderVendorUpsert(
        session.token,
        org.id,
        quickVendorModal.kind,
        clean,
        vendorPhoneInput.trim(),
      )
      setVendors((prev) => [...prev.filter((v) => v.id !== created.id), created])
      if (dispatchProjectId) {
        if (quickVendorModal.kind === 'fitter') setDispatchFitterId(created.id)
        else setDispatchTransporterId(created.id)
      } else if (quickVendorModal.targetProjectId) {
        const targetProj = projects.find((p) => p.id === quickVendorModal.targetProjectId)
        if (targetProj) {
          const od = normalizeOrderDetails(targetProj, wb)
          const updated =
            quickVendorModal.kind === 'fitter'
              ? { ...od, fitter_id: created.id, fitter_name: created.name }
              : { ...od, transporter_id: created.id, transporter_name: created.name }
          await persistOrderProject(
            targetProj,
            targetProj.status,
            updated,
            `Assigned ${quickVendorModal.kind}: ${created.name}`,
          )
        }
      }
      setQuickVendorModal(null)
      setVendorNameInput('')
      setVendorPhoneInput('')
      toast(`Added ${created.kind === 'fitter' ? 'Installation Fitter' : 'Transporter'}: ${created.name}`)
    } catch (e: any) {
      toast(e?.message || 'Could not add vendor', 'err')
    }
  }

  const handleAddVendorFromTab = async (e: React.FormEvent) => {
    e.preventDefault()
    const clean = vendorTabName.trim()
    if (!clean) return
    try {
      const created = await api.orderVendorUpsert(
        session.token,
        org.id,
        vendorTabKind,
        clean,
        vendorTabPhone.trim(),
      )
      setVendors((prev) => [...prev.filter((v) => v.id !== created.id), created])
      setVendorTabName('')
      setVendorTabPhone('')
      toast(`Saved ${created.name}`)
    } catch (err: any) {
      toast(err?.message || 'Failed to save', 'err')
    }
  }

  const handleDeleteVendor = async (id: string) => {
    try {
      const targetVendor = vendors.find((v) => v.id === id)
      await api.orderVendorDelete(session.token, org.id, id)
      setVendors((prev) => prev.filter((v) => v.id !== id))
      if (targetVendor?.kind === 'color' && targetVendor.name) {
        removeLocalSavedOrderColor(org.id, targetVendor.name)
        setColorRevision((r) => r + 1)
      }
      toast('Removed entry')
    } catch (err: any) {
      toast(err?.message || 'Delete failed', 'err')
    }
  }

  if (!canAccessOrderPipeline) {
    return (
      <div className="page-container" style={{ padding: '28px 20px', maxWidth: 680, margin: '0 auto' }}>
        <div className="card" style={{ padding: 28, textAlign: 'center', border: '1px solid #e2e8f0' }}>
          <h2 style={{ margin: '0 0 6px', fontSize: 18 }}>Authorized Access Only</h2>
          <p className="muted" style={{ margin: 0, fontSize: 13 }}>
            Order Pipeline is restricted to Organisation Owners, Administrators, and Office staff.
          </p>
        </div>
      </div>
    )
  }

  if (loading) {
    return (
      <div className="page-loading" style={{ minHeight: 360, display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
        <Spinner size={28} />
      </div>
    )
  }

  const activeTaskProject = taskModalProjectId ? projects.find((p) => p.id === taskModalProjectId) : null
  const activeTaskEnriched = activeTaskProject ? getEnrichedOrder(activeTaskProject) : null
  const dispatchTargetProject = dispatchProjectId ? projects.find((p) => p.id === dispatchProjectId) : null
  const dispatchTargetEnriched = dispatchTargetProject ? getEnrichedOrder(dispatchTargetProject) : null
  const paymentTargetProject = paymentModalProjectId ? projects.find((p) => p.id === paymentModalProjectId) : null
  const paymentTargetEnriched = paymentTargetProject ? getEnrichedOrder(paymentTargetProject) : null
  const historyTargetProject = historyModalProjectId ? projects.find((p) => p.id === historyModalProjectId) : null
  const historyTargetEnriched = historyTargetProject ? getEnrichedOrder(historyTargetProject) : null
  const completeTargetProject = completeModalProjectId ? projects.find((p) => p.id === completeModalProjectId) : null
  const completeTargetEnriched = completeTargetProject ? getEnrichedOrder(completeTargetProject) : null

  const editTargetProject = editProjectId ? projects.find((p) => p.id === editProjectId) || null : null
  const editTargetStatus = String(editTargetProject?.status || '').toLowerCase()
  const isEditTargetPending =
    editTargetStatus === 'pending_order' || editTargetStatus === 'won' || editTargetStatus === 'approved'

  const renderOrderNoteBadge = (details: OrderDetails) => {
    const note = String(details.special_notes || '').trim()
    if (!note) return null
    return (
      <div
        style={{
          marginTop: 4,
          padding: '3px 6px',
          borderRadius: 4,
          background: '#f8fafc',
          border: '1px solid #cbd5e1',
          color: '#334155',
          fontSize: 11,
          maxWidth: 210,
          whiteSpace: 'normal',
          lineHeight: 1.35,
        }}
      >
        📝 {note}
      </div>
    )
  }

  const renderLastChangeBadge = (row: ReturnType<typeof getEnrichedOrder>, align: 'left' | 'right' = 'left') => {
    if (isOffice) return null
    const actor = row.details.last_updated_by || row.project.updated_by || ''
    const at = row.details.last_updated_at || row.project.updated_at
    const note = row.details.last_change_note || ''
    const histCount = Array.isArray(row.details.change_history) ? row.details.change_history.length : 0
    if (!actor && histCount === 0) return null
    return (
      <div style={{ marginTop: 3, textAlign: align }}>
        <button
          type="button"
          onClick={() => setHistoryModalProjectId(row.project.id)}
          title={note ? `${note}${at ? ` (${timeAgo(at)})` : ''} — Click for full change history` : 'Click to view change history'}
          style={{
            background: '#f8fafc',
            border: '1px solid #e2e8f0',
            borderRadius: 4,
            padding: '1px 6px',
            fontSize: 10.5,
            color: '#475569',
            cursor: 'pointer',
            display: 'inline-flex',
            alignItems: 'center',
            gap: 4,
          }}
        >
          <span>By <strong style={{ color: '#0f172a' }}>@{actor || 'team'}</strong></span>
          {at && <span style={{ color: '#94a3b8' }}>· {timeAgo(at)}</span>}
        </button>
        {note && (
          <div className="tiny muted" style={{ fontSize: 10, maxWidth: 210, whiteSpace: 'normal', lineHeight: 1.25, marginTop: 1, marginLeft: align === 'right' ? 'auto' : 0 }}>
            {note}
          </div>
        )}
      </div>
    )
  }

  const renderPowderCost = (p: Project) => {
    if (!isAdminOrOwner) return null
    const amount = computeOrderPowderTotal(p)
    return (
      <div className="font-mono" style={{ fontSize: 11, color: '#475569' }}>
        Powder coating: {amount == null ? '\u2014' : inr(amount)}
      </div>
    )
  }

  const renderAmountCell = (row: ReturnType<typeof getEnrichedOrder>, showActual: boolean = !isOffice) => {
    const { project: p, financials } = row
    const isSettled = financials.balanceAmount <= 0 && financials.totalAmount > 0
    return (
      <div style={{ textAlign: 'right', whiteSpace: 'nowrap' }}>
        <div>
          <button
            type="button"
            onClick={() => openPaymentModal(p.id)}
            className="font-mono"
            style={{
              background: 'transparent',
              border: 'none',
              borderBottom: '1px dashed #cbd5e1',
              padding: 0,
              fontSize: 12.5,
              fontWeight: 700,
              color: isSettled ? '#15803d' : '#0f172a',
              cursor: 'pointer',
            }}
            title={
              isOffice
                ? `Paid: ${inr(financials.paidAmount)} — Click to view payment history or minus amount`
                : `Actual Total: ${inr(financials.totalAmount)} · Paid: ${inr(financials.paidAmount)} — Click to view payment history or minus amount`
            }
          >
            Bal: {inr(financials.balanceAmount)}
          </button>
        </div>
        {renderPowderCost(p)}
        {showActual && (
          <div className="font-mono" style={{ fontSize: 10.5, color: '#64748b', marginTop: 2 }}>
            Actual: {inr(financials.totalAmount)}
          </div>
        )}
      </div>
    )
  }

  return (
    <div className="op-page-pad">
      {/* Minimal Header */}
      <div
        style={{
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'space-between',
          flexWrap: 'wrap',
          gap: 10,
          marginBottom: 14,
        }}
      >
        <div>
          <h1 style={{ margin: 0, fontSize: 19, fontWeight: 700, color: '#0f172a' }}>
            {isFloorOperator ? 'Production — Manufacturing' : 'Order Pipeline'}
          </h1>
          <div style={{ fontSize: 12, color: '#64748b', marginTop: 2 }}>
            {isFloorOperator
              ? 'Trolley Fab · Trolley Fitting · Laser · Bending · Spot · PC'
              : isOffice
                ? 'Manufacturing → Ready → Dispatched'
                : 'Pending Order → Manufacturing → Ready → Dispatched → Completed'}
          </div>
        </div>
        <div className="op-search-wrap" style={{ display: 'flex', alignItems: 'flex-end', gap: 8, flexWrap: 'wrap' }}>
          <label className="field-stack" style={{ flex: 1 }}>
            <span className="field-stack-label">{isFloorOperator ? 'Search Order' : 'Search Orders'}</span>
            <input
              type="search"
              className="input sm"
              placeholder={isFloorOperator ? 'Order no, height, colour...' : 'Order no, QTN, client, PI/PO...'}
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              style={{ width: 220, fontSize: 12 }}
            />
          </label>
          <button
            type="button"
            className={`btn sm ${showFilters || activeFilterCount > 0 ? 'primary' : 'ghost'}`}
            onClick={() => setShowFilters((v) => !v)}
            title="Filter and sort Order Pipeline"
            style={{ fontSize: 12 }}
          >
            Filters{activeFilterCount > 0 ? ` (${activeFilterCount})` : ''}
          </button>
          {activeFilterCount > 0 && (
            <button
              type="button"
              className="btn ghost sm"
              onClick={resetPipelineFilters}
              title="Clear all Order Pipeline filters"
              style={{ fontSize: 12, color: '#b91c1c' }}
            >
              Reset
            </button>
          )}
          <button
            type="button"
            className="btn ghost sm"
            onClick={() => loadAll(true)}
            disabled={loading}
            title="Refresh latest order queue"
            style={{ fontSize: 12 }}
          >
            {loading ? 'Refreshing…' : '🔄 Refresh'}
          </button>
          {!isFloorOperator && (
            <button
              type="button"
              className="btn ghost sm"
              onClick={handleExportPipelineExcel}
              disabled={exportingPipeline || allPipelineExportRows.length === 0}
              title="Download entire Order Pipeline (Pending, Manufacturing, Ready, Dispatched, Completed) in Excel sorted by Order No"
              style={{ fontSize: 12 }}
            >
              {exportingPipeline ? 'Exporting…' : `⬇ Export Pipeline (${allPipelineExportRows.length})`}
            </button>
          )}
          {(isAdminOrOwner || isStaffMember) && (
            <button
              type="button"
              className="btn primary sm"
              onClick={() => setShowMoveQuoteModal(true)}
              style={{ fontSize: 12 }}
            >
              + Move Quote to Pending Order
            </button>
          )}
        </div>
      </div>

      {/* Clean Collapsible Filter & Sort Bar */}
      {(showFilters || activeFilterCount > 0) && subTab !== 'vendors' && (
        <div
          className="card"
          style={{
            padding: '10px 12px',
            marginBottom: 12,
            border: '1px solid #e2e8f0',
            background: '#f8fafc',
            display: 'grid',
            gridTemplateColumns: 'repeat(auto-fit, minmax(145px, 1fr))',
            gap: 8,
            alignItems: 'end',
          }}
        >
          {!isFloorOperator && (
            <>
              <label className="field-stack" style={{ margin: 0 }}>
                <span className="field-stack-label">Financial Year</span>
                <select
                  className="select-input compact"
                  value={fyFilter}
                  onChange={(e) => setFyFilter(e.target.value)}
                  style={{ width: '100%', fontSize: 12 }}
                >
                  <option value="all">All FY</option>
                  {orderFyOptions.map((fy) => (
                    <option key={fy} value={fy}>FY {fy}</option>
                  ))}
                </select>
              </label>

              <label className="field-stack" style={{ margin: 0 }}>
                <span className="field-stack-label">Payment</span>
                <select
                  className="select-input compact"
                  value={paymentFilter}
                  onChange={(e) => setPaymentFilter(e.target.value as 'all' | 'due' | 'settled')}
                  style={{ width: '100%', fontSize: 12 }}
                >
                  <option value="all">All Payments</option>
                  <option value="due">Balance Left (&gt; ₹0)</option>
                  <option value="settled">Fully Settled (₹0)</option>
                </select>
              </label>

              <label className="field-stack" style={{ margin: 0 }}>
                <span className="field-stack-label">Staff</span>
                <select
                  className="select-input compact"
                  value={assignedFilter}
                  onChange={(e) => setAssignedFilter(e.target.value)}
                  style={{ width: '100%', fontSize: 12 }}
                >
                  <option value="all">All Staff</option>
                  <option value="__unassigned__">Unassigned</option>
                  {assignablePeople.map((u) => (
                    <option key={u} value={u}>{u}</option>
                  ))}
                </select>
              </label>

              {!isOffice && (
                <label className="field-stack" style={{ margin: 0 }}>
                  <span className="field-stack-label">Fitter</span>
                  <select
                    className="select-input compact"
                    value={fitterFilter}
                    onChange={(e) => setFitterFilter(e.target.value)}
                    style={{ width: '100%', fontSize: 12 }}
                  >
                    <option value="all">All Fitters</option>
                    <option value="__none__">No Fitter</option>
                    {fitters.map((f) => (
                      <option key={f.id} value={f.id}>{f.name}</option>
                    ))}
                  </select>
                </label>
              )}

              <label className="field-stack" style={{ margin: 0 }}>
                <span className="field-stack-label">Transport</span>
                <select
                  className="select-input compact"
                  value={transporterFilter}
                  onChange={(e) => setTransporterFilter(e.target.value)}
                  style={{ width: '100%', fontSize: 12 }}
                >
                  <option value="all">All Transporters</option>
                  <option value="__none__">No Transporter</option>
                  {transporters.map((t) => (
                    <option key={t.id} value={t.id}>{t.name}</option>
                  ))}
                </select>
              </label>

              {!isOffice && (
                <>
                  <label className="field-stack" style={{ margin: 0 }}>
                    <span className="field-stack-label">Category</span>
                    <select
                      className="select-input compact"
                      value={billTypeFilter}
                      onChange={(e) => setBillTypeFilter(e.target.value as 'all' | 'gst' | 'no_bill')}
                      style={{ width: '100%', fontSize: 12 }}
                    >
                      <option value="all">All Orders</option>
                      <option value="gst">Standard Orders</option>
                      <option value="no_bill">Special Discount</option>
                    </select>
                  </label>

                  <label className="field-stack" style={{ margin: 0 }}>
                    <span className="field-stack-label">Reference</span>
                    <select
                      className="select-input compact"
                      value={referralFilter}
                      onChange={(e) => setReferralFilter(e.target.value)}
                      style={{ width: '100%', fontSize: 12 }}
                    >
                      <option value="all">All References</option>
                      <option value="__none__">No Reference</option>
                      {referenceOptions.map((r) => (
                        <option key={r} value={r}>{r}</option>
                      ))}
                    </select>
                  </label>
                </>
              )}

              <label className="field-stack" style={{ margin: 0 }}>
                <span className="field-stack-label">Date From</span>
                <input
                  type="date"
                  className="input sm"
                  value={dateFromFilter}
                  onChange={(e) => setDateFromFilter(e.target.value)}
                  style={{ width: '100%', fontSize: 12 }}
                />
              </label>

              <label className="field-stack" style={{ margin: 0 }}>
                <span className="field-stack-label">Date To</span>
                <input
                  type="date"
                  className="input sm"
                  value={dateToFilter}
                  onChange={(e) => setDateToFilter(e.target.value)}
                  style={{ width: '100%', fontSize: 12 }}
                />
              </label>
            </>
          )}

          <label className="field-stack" style={{ margin: 0 }}>
            <span className="field-stack-label">Sort By</span>
            <select
              className="select-input compact"
              value={sortMode}
              onChange={(e) => setSortMode(e.target.value as PipelineSortMode)}
              style={{ width: '100%', fontSize: 12 }}
            >
              <option value="default">Order No ↓ (Queue on Mfg)</option>
              <option value="order_desc">Order No (High → Low)</option>
              <option value="order_asc">Order No (Low → High)</option>
              {!isFloorOperator && <option value="balance_desc">Balance Left (High → Low)</option>}
              {!isFloorOperator && <option value="amount_desc">Amount (High → Low)</option>}
              <option value="date_desc">Latest Date</option>
            </select>
          </label>
        </div>
      )}

      {/* Compact Minimal Summary Row */}
      {!isFloorOperator && !isOffice && (
      <div className="op-kpi-grid">
        {[
          { tab: 'pending' as OrderSubTab, label: 'Pending Orders', count: kpiStats.pendingCount, val: kpiStats.pendingVal, bal: kpiStats.pendingBal, bodies: kpiStats.pendingBodies },
          { tab: 'manufacturing' as OrderSubTab, label: 'Manufacturing', count: kpiStats.mfgCount, val: kpiStats.mfgVal, bal: kpiStats.mfgBal, bodies: kpiStats.mfgBodies },
          { tab: 'manufacturing' as OrderSubTab, label: 'Ready to Dispatch', count: kpiStats.readyCount, val: kpiStats.readyVal, bal: kpiStats.readyBal, bodies: kpiStats.readyBodies },
          { tab: 'dispatched' as OrderSubTab, label: 'Dispatched', count: kpiStats.dispatchedCount, val: kpiStats.dispatchedVal, bal: kpiStats.dispatchedBal, bodies: kpiStats.dispatchedBodies },
          { tab: 'completed' as OrderSubTab, label: 'Completed', count: kpiStats.completedCount, val: kpiStats.completedVal, bal: kpiStats.completedBal, bodies: kpiStats.completedBodies },
        ].map((kpi) => (
          <button
            key={kpi.label}
            type="button"
            onClick={() => setSubTab(kpi.tab)}
            style={{
              textAlign: 'left',
              background: '#ffffff',
              border: '1px solid #e2e8f0',
              borderRadius: 8,
              padding: '10px 12px',
              cursor: 'pointer',
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'space-between',
              gap: 8,
            }}
          >
            <div>
              <div style={{ fontSize: 11, color: '#64748b', fontWeight: 600 }}>{kpi.label}</div>
              {isAdminOrOwner && (
                <>
                  <div style={{ fontSize: 13, fontWeight: 700, color: kpi.bal > 0 ? '#b45309' : '#15803d', fontFamily: 'monospace', marginTop: 2 }}>
                    Left: {inr(kpi.bal)}
                  </div>
                  <div style={{ fontSize: 10.5, color: '#475569', fontFamily: 'monospace', fontWeight: 600, marginTop: 1 }}>
                    Total: {inr(kpi.val)}
                  </div>
                </>
              )}
            </div>
            <div style={{ textAlign: 'right', flexShrink: 0 }}>
              <span
                style={{
                  display: 'inline-block',
                  fontSize: 16,
                  fontWeight: 700,
                  color: '#0f172a',
                  background: '#f8fafc',
                  border: '1px solid #e2e8f0',
                  borderRadius: 6,
                  padding: '3px 9px',
                }}
              >
                {kpi.count}
              </span>
              <div style={{ fontSize: 10.5, color: '#64748b', marginTop: 3, fontWeight: 600 }}>
                {kpi.bodies} {kpi.bodies === 1 ? 'body' : 'bodies'}
              </div>
            </div>
          </button>
        ))}

        {isAdminOrOwner && (
          <div
            style={{
              textAlign: 'left',
              background: '#f8fafc',
              border: '1px solid #cbd5e1',
              borderRadius: 8,
              padding: '10px 12px',
              display: 'flex',
              flexDirection: 'column',
              justifyContent: 'center',
              gap: 2,
            }}
          >
            <div style={{ fontSize: 11, color: '#475569', fontWeight: 700 }}>Left to Collect (All)</div>
            <div style={{ fontSize: 15, fontWeight: 800, color: kpiStats.totalBalToCollect > 0 ? '#b45309' : '#15803d', fontFamily: 'monospace' }}>
              {inr(kpiStats.totalBalToCollect)}
            </div>
            <div style={{ fontSize: 10.5, color: '#64748b', fontFamily: 'monospace' }}>
              Coll: {inr(kpiStats.totalCollected)} / {inr(kpiStats.totalPipelineVal)}
            </div>
            <div style={{ fontSize: 10.5, color: '#334155', fontWeight: 700, marginTop: 1 }}>
              Total Bodies: {kpiStats.totalBodies}
            </div>
          </div>
        )}
      </div>
      )}

      {/* Minimal Underline Tabs */}
      {!isFloorOperator && (
      <div className="op-tabs-scroll">
            {(
              [
                ...(!isOffice ? [{ id: 'pending' as OrderSubTab, label: 'Pending Orders', count: pendingOrders.length }] : []),
                { id: 'manufacturing', label: 'Manufacturing & Ready', count: allManufacturingCount },
                { id: 'dispatched', label: 'Dispatched', count: dispatchedOrders.length },
                ...(!isOffice ? [{ id: 'completed' as OrderSubTab, label: 'Completed', count: completedOrders.length }] : []),
                { id: 'payments', label: 'Payments', count: paymentLedgerRows.length },
                ...(isAdminOrOwner ? [{ id: 'vendors', label: 'Fitters & Transporters', count: vendors.length }] : []),
              ] as Array<{ id: OrderSubTab; label: string; count: number }>
            ).map((t) => {
          const active = subTab === t.id
          return (
            <button
              key={t.id}
              type="button"
              onClick={() => setSubTab(t.id)}
              style={{
                background: 'transparent',
                border: 'none',
                borderBottom: active ? '2px solid #0f172a' : '2px solid transparent',
                padding: '7px 12px',
                cursor: 'pointer',
                fontSize: 12.5,
                fontWeight: active ? 700 : 500,
                color: active ? '#0f172a' : '#64748b',
                display: 'inline-flex',
                alignItems: 'center',
                gap: 6,
              }}
            >
              <span>{t.label}</span>
              <span
                style={{
                  fontSize: 11,
                  padding: '0 6px',
                  borderRadius: 999,
                  background: active ? '#0f172a' : '#f1f5f9',
                  color: active ? '#ffffff' : '#475569',
                  fontWeight: 600,
                }}
              >
                {t.count}
              </span>
            </button>
          )
        })}
      </div>
      )}

      {/* 1. PENDING ORDERS — DESKTOP TABLE + MOBILE CARDS */}
      {!isFloorOperator && !isOffice && subTab === 'pending' && (
        <>
        <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', marginBottom: 8, fontSize: 12, color: '#475569' }}>
          <span>
            <strong>{pendingOrders.length}</strong> pending order{pendingOrders.length === 1 ? '' : 's'} · Total Bodies: <strong>{kpiStats.pendingBodies}</strong>
          </span>
        </div>
        <div className="card op-desktop-table" style={{ padding: 0, overflowX: 'auto', border: '1px solid #e2e8f0' }}>
          <table className="tbl" style={{ width: '100%', fontSize: 12, borderCollapse: 'collapse' }}>
            <thead>
              <tr style={{ background: '#f8fafc', borderBottom: '1px solid #e2e8f0' }}>
                <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>QTN &amp; Date</th>
                {!isOffice && (
                  <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>Client &amp; Spec</th>
                )}
                <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>PI / PO</th>
                <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>Color</th>
                <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>Assigned / Reminder</th>
                <th style={{ padding: '8px 10px', textAlign: 'right', fontSize: 11, color: '#64748b' }}>Amount</th>
                <th style={{ padding: '8px 10px', textAlign: 'right', fontSize: 11, color: '#64748b' }}>Actions</th>
              </tr>
            </thead>
            <tbody>
              {pendingOrders.length === 0 ? (
                <tr>
                  <td colSpan={isOffice ? 6 : 7}>
                    <EmptyGuide
                      title={search ? 'No matching Pending Orders' : 'No pending orders right now'}
                      nextStep={
                        search
                          ? 'Clear your search query or check the Manufacturing & Ready tab.'
                          : isOffice
                            ? 'Pending orders appear here once an Owner, Administrator, or Staff moves a quotation into Order Pipeline.'
                            : 'Switch any own or shared quotation to "Pending Order" in the Calculator, or click "+ Move Quote to Pending Order" above to enter PI/PO and client details.'
                      }
                      actionLabel={search ? 'Clear Search' : isOffice ? undefined : '+ Move Quote to Pending Order'}
                      onAction={search ? () => setSearch('') : isOffice ? undefined : () => setShowMoveQuoteModal(true)}
                    />
                  </td>
                </tr>
              ) : (
                pendingOrders.map((row) => {
                  const { project: p, details, heightStr, bodyTotal, clientName, qtnNo, sharedLabel } = row
                  const rem = p.summary?.reminder
                  const hasRem = Boolean(rem && !rem.dismissed && rem.date)
                  return (
                    <tr key={p.id} style={{ borderBottom: '1px solid #f1f5f9' }}>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top' }}>
                        {isOffice ? (
                          <strong style={{ fontSize: 12.5, color: '#0f172a' }}>{qtnNo}</strong>
                        ) : (
                          <button
                            type="button"
                            className="proj-title-btn"
                            onClick={() => onOpenProject(p.id)}
                            style={{ fontWeight: 700, fontSize: 12.5, textAlign: 'left', color: '#0f172a', padding: 0 }}
                          >
                            {qtnNo}
                            {p.active_lock && !p.active_lock.is_mine && (
                              <span style={{ marginLeft: 5, fontSize: 10, fontWeight: 700, color: '#991b1b', background: '#fef2f2', border: '1px solid #fecaca', borderRadius: 4, padding: '1px 4px' }}>
                                🔒 @{p.active_lock.username}
                              </span>
                            )}
                          </button>
                        )}
                        <div style={{ fontSize: 11, color: '#64748b', marginTop: 1 }}>{details.order_date || '—'}</div>
                        {details.order_no && (
                          <div className="font-mono" style={{ fontSize: 11, fontWeight: 700, color: '#1d4ed8', marginTop: 2 }}>
                            {details.order_no}
                          </div>
                        )}
                        {renderOrderNoteBadge(details)}
                      </td>
                      {!isOffice && (
                        <td style={{ padding: '8px 10px', verticalAlign: 'top' }}>
                          <div style={{ fontWeight: 600, color: '#0f172a' }}>{clientName}</div>
                          <div style={{ fontSize: 11, color: '#64748b', marginTop: 1 }}>
                            Ht: {heightStr} · Body: <strong style={{ color: '#334155' }}>{bodyTotal || '—'}</strong>
                          </div>
                        </td>
                      )}
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', fontSize: 11.5 }}>
                        <div><span style={{ color: '#64748b' }}>PI:</span> {details.pi_no || '—'}</div>
                        <div><span style={{ color: '#64748b' }}>PO:</span> {details.po_no || '—'}</div>
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', fontSize: 11.5, color: '#334155' }}>
                        {(() => {
                          const cp = resolveOrderColorParts(details)
                          if (!cp.bodyColor && !cp.trolleyColor && !cp.driveColor) {
                            return <span style={{ color: '#94a3b8' }}>—</span>
                          }
                          return (
                            <div style={{ display: 'flex', flexDirection: 'column', gap: 1 }}>
                              {cp.bodyColor && <div><span style={{ color: '#64748b' }}>Body:</span> {cp.bodyColor}</div>}
                              {cp.trolleyColor && <div><span style={{ color: '#64748b' }}>Trolley:</span> {cp.trolleyColor}</div>}
                              {cp.driveColor && <div><span style={{ color: '#64748b' }}>Drive:</span> {cp.driveColor}</div>}
                            </div>
                          )
                        })()}
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', fontSize: 11.5 }}>
                        <div style={{ color: '#334155' }}>{details.assigned_to || '—'}</div>
                        {sharedLabel && (
                          <div style={{ fontSize: 10.5, color: '#2563eb', marginTop: 1 }}>
                            Shared: {sharedLabel}
                          </div>
                        )}
                        {hasRem && (
                          <div style={{ fontSize: 10.5, color: '#b45309', marginTop: 1 }}>
                            🔔 {new Date(rem.date).toLocaleDateString('en-IN', { day: 'numeric', month: 'short' })}
                          </div>
                        )}
                        {renderLastChangeBadge(row)}
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top' }}>
                        {renderAmountCell(row, !isOffice)}
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', textAlign: 'right', whiteSpace: 'nowrap' }}>
                        <div style={{ display: 'inline-flex', alignItems: 'center', gap: 5 }}>
                          <button type="button" className="btn ghost sm" style={{ padding: '4px 8px', fontSize: 11.5 }} onClick={() => openEditModal(p)}>
                            Edit
                          </button>
                          {isAdminOrOwner && (
                            <>
                              <button
                                type="button"
                                className="btn ghost sm"
                                style={{ padding: '4px 8px', fontSize: 11.5, color: '#b45309', borderColor: '#fde68a' }}
                                disabled={savingId === p.id}
                                title={savingId === p.id ? 'Saving changes…' : 'Move this order back to Quoted status'}
                                onClick={() => handleRevertPendingToQuoted(p)}
                              >
                                ← Quoted
                              </button>
                              <span className="action-sep" aria-hidden />
                              <button
                                type="button"
                                className="btn primary sm"
                                style={{ padding: '4px 9px', fontSize: 11.5 }}
                                disabled={savingId === p.id}
                                onClick={() => setMfgStartPopupProject(p)}
                              >
                                Start Mfg →
                              </button>
                            </>
                          )}
                        </div>
                      </td>
                    </tr>
                  )
                })
              )}
            </tbody>
          </table>
        </div>

        <div className="op-mobile-cards">
          {pendingOrders.length === 0 ? (
            <div className="card">
              <EmptyGuide
                title={search ? 'No matching Pending Orders' : 'No pending orders right now'}
                nextStep={
                  search
                    ? 'Clear your search query or check the Manufacturing & Ready tab.'
                    : isOffice
                      ? 'Pending orders appear here once an Owner, Administrator, or Staff moves a quotation into Order Pipeline.'
                      : 'Switch any own or shared quotation to "Pending Order" or click "+ Move Quote to Pending Order".'
                }
                actionLabel={search ? 'Clear Search' : isOffice ? undefined : '+ Move Quote to Pending Order'}
                onAction={search ? () => setSearch('') : isOffice ? undefined : () => setShowMoveQuoteModal(true)}
              />
            </div>
          ) : (
            pendingOrders.map((row) => {
              const { project: p, details, heightStr, bodyTotal, clientName, qtnNo, sharedLabel } = row
              const rem = p.summary?.reminder
              const hasRem = Boolean(rem && !rem.dismissed && rem.date)
              return (
                <div key={p.id} className="op-mobile-card">
                  <div className="op-mobile-card-head">
                    <div>
                      {isOffice ? (
                        <strong style={{ fontSize: 14, color: '#0f172a' }}>{qtnNo}</strong>
                      ) : (
                        <button
                          type="button"
                          className="proj-title-btn"
                          onClick={() => onOpenProject(p.id)}
                          style={{ fontWeight: 700, fontSize: 14, color: '#0f172a', padding: 0, textAlign: 'left' }}
                        >
                          {qtnNo}
                        </button>
                      )}
                      <div className="tiny muted">{details.order_date || '—'}</div>
                      {details.order_no && (
                        <div className="tiny font-mono" style={{ color: '#1d4ed8', fontWeight: 700, marginTop: 1 }}>
                          {details.order_no}
                        </div>
                      )}
                      {renderOrderNoteBadge(details)}
                    </div>
                    {renderAmountCell(row, !isOffice)}
                  </div>
                  <div className="op-mc-grid">
                    {!isOffice && (
                      <>
                        <div>
                          <div className="op-mc-label">Client</div>
                          <div className="op-mc-val">{clientName}</div>
                        </div>
                        <div>
                          <div className="op-mc-label">Height / Body</div>
                          <div className="op-mc-val">{heightStr} · {bodyTotal || '—'}</div>
                        </div>
                      </>
                    )}
                    <div>
                      <div className="op-mc-label">PI / PO</div>
                      <div className="op-mc-val">{details.pi_no || '—'} / {details.po_no || '—'}</div>
                    </div>
                    <div>
                      <div className="op-mc-label">Color</div>
                      <div className="op-mc-val">{formatOrderColorSummary(details) || '—'}</div>
                    </div>
                    <div>
                      <div className="op-mc-label">{isOffice ? 'Staff' : 'Assigned'}</div>
                      <div className="op-mc-val">
                        {isOffice ? (
                          <div style={{ fontWeight: 600 }}>{row.officeStaffLabel}</div>
                        ) : (
                          <>
                            <div>{details.assigned_to || '—'}</div>
                            {sharedLabel && (
                              <div style={{ fontSize: 11, color: '#2563eb', marginTop: 1 }}>Shared: {sharedLabel}</div>
                            )}
                            {renderLastChangeBadge(row)}
                          </>
                        )}
                      </div>
                    </div>
                    <div>
                      <div className="op-mc-label">Reminder</div>
                      <div className="op-mc-val">
                        {hasRem ? `🔔 ${new Date(rem.date).toLocaleDateString('en-IN', { day: 'numeric', month: 'short' })}` : '—'}
                      </div>
                    </div>
                  </div>
                  <div className="op-mc-actions">
                    <button type="button" className="btn ghost sm" onClick={() => openEditModal(p)}>
                      Edit
                    </button>
                    {isAdminOrOwner && (
                      <>
                        <button
                          type="button"
                          className="btn ghost sm"
                          style={{ color: '#b45309', borderColor: '#fde68a' }}
                          disabled={savingId === p.id}
                          title={savingId === p.id ? 'Saving changes…' : 'Move this order back to Quoted status'}
                          onClick={() => handleRevertPendingToQuoted(p)}
                        >
                          ← Quoted
                        </button>
                        <button
                          type="button"
                          className="btn primary sm"
                          disabled={savingId === p.id}
                          onClick={() => setMfgStartPopupProject(p)}
                        >
                          Start Mfg →
                        </button>
                      </>
                    )}
                  </div>
                </div>
              )
            })
          )}
        </div>
        </>
      )}

      {/* 2. MANUFACTURING & READY — DESKTOP TABLE + MOBILE CARDS */}
      {(isFloorOperator || subTab === 'manufacturing') && (
        <div>
          <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', marginBottom: 8, gap: 8, flexWrap: 'wrap' }}>
            <div className="op-filter-scroll">
              {(
                isFloorOperator
                  ? [
                      { id: 'all', label: `All Active (${mfgStatusCounts.activeTotal})` },
                      { id: 'manufacturing', label: `In Manufacturing (${mfgStatusCounts.mfg})` },
                      { id: 'ready', label: `Ready (${mfgStatusCounts.ready})` },
                    ]
                  : [
                      { id: 'all', label: `All Active (${mfgStatusCounts.activeTotal})` },
                      { id: 'manufacturing', label: `In Manufacturing (${mfgStatusCounts.mfg})` },
                      { id: 'ready', label: `Ready (${mfgStatusCounts.ready})` },
                      { id: 'on_hold', label: `On Hold (${mfgStatusCounts.onHold})` },
                      { id: 'cancelled', label: `Cancelled (${mfgStatusCounts.cancelled})` },
                    ]
              ).map((f) => (
                <button
                  key={f.id}
                  type="button"
                  onClick={() => setMfgFilter(f.id as any)}
                  style={{
                    border: 'none',
                    borderRadius: 5,
                    padding: '5px 10px',
                    fontSize: 11.5,
                    fontWeight: mfgFilter === f.id ? 700 : 500,
                    background: mfgFilter === f.id ? '#0f172a' : 'transparent',
                    color: mfgFilter === f.id ? '#ffffff' : '#475569',
                    cursor: 'pointer',
                  }}
                >
                  {f.label}
                </button>
              ))}
            </div>
            <span style={{ fontSize: 11.5, color: '#475569' }}>
              Total Bodies: <strong style={{ color: '#0f172a' }}>{mfgTotalBodies}</strong>
              {' · '}
              <span style={{ color: '#64748b' }}>
                {isAdminOrOwner ? 'Drag rows (⋮⋮) or click ⤒ to bring an order to top' : 'Active manufacturing sequence'}
              </span>
            </span>
          </div>

          {readyDownloadBar && (
            <div
              style={{
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'space-between',
                gap: 8,
                flexWrap: 'wrap',
                padding: '7px 12px',
                marginBottom: 8,
                borderRadius: 6,
                background: '#f0fdf4',
                border: '1px solid #86efac',
                fontSize: 12,
              }}
            >
              <span style={{ color: '#166534', fontWeight: 600 }}>
                ✓ Export ready for <strong>{readyDownloadBar.orderTag}</strong> (click individually if browser blocked 2nd file):
              </span>
              <div style={{ display: 'inline-flex', gap: 6, alignItems: 'center', flexWrap: 'wrap' }}>
                <button
                  type="button"
                  className="btn ghost xs"
                  onClick={() => readyDownloadBar.triggerPdf()}
                >
                  ⬇ {readyDownloadBar.pdfName}
                </button>
                {readyDownloadBar.triggerHw && (
                  <button
                    type="button"
                    className="btn ghost xs"
                    onClick={() => readyDownloadBar.triggerHw?.()}
                  >
                    ⬇ {readyDownloadBar.hwName}
                  </button>
                )}
                <button
                  type="button"
                  className="btn ghost xs"
                  onClick={() => setReadyDownloadBar(null)}
                  aria-label="Dismiss download bar"
                >
                  ✕
                </button>
              </div>
            </div>
          )}

          <div className="card op-desktop-table" style={{ padding: 0, overflowX: 'auto', border: '1px solid #e2e8f0' }}>
          <table className="tbl" style={{ width: '100%', fontSize: 12, borderCollapse: 'collapse' }}>
            <thead>
              {isFloorOperator ? (
                <tr style={{ background: '#f8fafc', borderBottom: '1px solid #e2e8f0' }}>
                  <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>Order No</th>
                  <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>Height</th>
                  <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>Body</th>
                  <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>Colour</th>
                  <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>Tasks</th>
                  <th style={{ padding: '8px 10px', textAlign: 'right', fontSize: 11, color: '#64748b' }}>Shearing / HW</th>
                </tr>
              ) : (
                <tr style={{ background: '#f8fafc', borderBottom: '1px solid #e2e8f0' }}>
                  <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>Order &amp; QTN</th>
                  {!isOffice && (
                    <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>Tasks / Status</th>
                  )}
                  {!isOffice && (
                    <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>Client &amp; Specs</th>
                  )}
                  <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>PI / PO / Bill</th>
                  <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>{isOffice ? 'Transport' : 'Fitter & Transport'}</th>
                  <th style={{ padding: '8px 10px', textAlign: 'right', fontSize: 11, color: '#64748b' }}>{isOffice ? 'Amount Balance / Staff' : 'Amount / Staff'}</th>
                  <th style={{ padding: '8px 10px', textAlign: 'right', fontSize: 11, color: '#64748b' }}>Actions</th>
                </tr>
              )}
            </thead>
            <tbody>
              {manufacturingOrders.length === 0 ? (
                <tr>
                  <td colSpan={isFloorOperator ? 6 : isOffice ? 5 : 7}>
                    <EmptyGuide
                      title={
                        mfgFilter === 'on_hold'
                          ? 'No orders On Hold'
                          : mfgFilter === 'cancelled'
                            ? 'No cancelled orders'
                            : mfgFilter === 'ready'
                              ? 'No orders Ready for Dispatch yet'
                              : 'No orders in Manufacturing'
                      }
                      nextStep={
                        isFloorOperator
                          ? 'Manufacturing orders appear here once scheduled by Admin.'
                          : mfgFilter === 'all'
                            ? isOffice
                              ? 'Orders moved into Manufacturing by Admin appear here for PI/PO, Bill No, Transporter, Balance & Dispatch updates.'
                              : 'Open the Pending Orders tab and click "Start Mfg →" to assign an Order No and track TROLLEY FAB, TROLLEY FITTING, LASER, BENDING, SPOT, and PC.'
                            : 'Switch filter back to "All Active".'
                      }
                      actionLabel={
                        isFloorOperator || isOffice
                          ? (mfgFilter === 'all' ? undefined : 'Show All Active')
                          : (mfgFilter === 'all' ? 'Go to Pending Orders' : 'Show All Active')
                      }
                      onAction={
                        isFloorOperator || isOffice
                          ? (mfgFilter === 'all' ? undefined : () => setMfgFilter('all'))
                          : (mfgFilter === 'all' ? () => setSubTab('pending') : () => setMfgFilter('all'))
                      }
                    />
                  </td>
                </tr>
              ) : (
                manufacturingOrders.map((row, rowIdx) => {
                  const { project: p, details, isNoGst, heightStr, bodyTotal, clientName, qtnNo, progress, sharedLabel } = row
                  const st = String(p.status || '').toLowerCase()
                  const isReady = st === 'ready'
                  const isOnHold = st === 'on_hold'
                  const isCancelled = st === 'cancelled'
                  const canDragMfg = isAdminOrOwner && sortMode === 'default' && activeFilterCount === 0
                  const pct = progress.total > 0 ? Math.round((progress.completed / progress.total) * 100) : 0
                  const statusLabel = isReady
                    ? '✓ Ready'
                    : progress.completed > 0
                      ? `Partly Ready (${progress.completed}/${progress.total})`
                      : `0/${progress.total} Tasks`

                  if (isFloorOperator) {
                    const rem = p.summary?.reminder
                    const hasFloorReminder = Boolean(rem && !rem.dismissed && (rem.note || rem.date))
                    const cp = resolveOrderColorParts(details)
                    const taskNoteCount = (details.tasks || []).filter((t) => Boolean(t.note && t.note.trim())).length
                    return (
                      <tr
                        key={p.id}
                        style={{
                          borderBottom: '1px solid #f1f5f9',
                        }}
                      >
                        <td style={{ padding: '8px 10px', verticalAlign: 'top', whiteSpace: 'nowrap' }}>
                          <div className="font-mono" style={{ fontWeight: 700, color: '#0f172a', fontSize: 13 }}>
                            {details.order_no || 'ORD-PENDING'}
                          </div>
                          {hasFloorReminder && (
                            <div
                              style={{
                                marginTop: 4,
                                padding: '3px 6px',
                                borderRadius: 4,
                                background: '#fffbeb',
                                border: '1px solid #fde68a',
                                color: '#92400e',
                                fontSize: 11,
                                maxWidth: 220,
                                whiteSpace: 'normal',
                                lineHeight: 1.35,
                              }}
                            >
                              🔔 {rem.date ? `${new Date(rem.date).toLocaleDateString('en-IN', { day: 'numeric', month: 'short' })}: ` : ''}
                              {rem.note || 'Reminder scheduled'}
                            </div>
                          )}
                          {details.special_notes && (
                            <div
                              style={{
                                marginTop: 4,
                                padding: '3px 6px',
                                borderRadius: 4,
                                background: '#f8fafc',
                                border: '1px solid #cbd5e1',
                                color: '#334155',
                                fontSize: 11,
                                maxWidth: 220,
                                whiteSpace: 'normal',
                                lineHeight: 1.35,
                              }}
                            >
                              📝 {details.special_notes}
                            </div>
                          )}
                        </td>
                        <td style={{ padding: '8px 10px', verticalAlign: 'top', fontSize: 12, color: '#0f172a', fontWeight: 600 }}>
                          {heightStr || '—'}
                        </td>
                        <td style={{ padding: '8px 10px', verticalAlign: 'top', fontSize: 12, fontWeight: 700, color: '#334155' }}>
                          {bodyTotal || '—'}
                        </td>
                        <td style={{ padding: '8px 10px', verticalAlign: 'top', fontSize: 11.5, color: '#334155', whiteSpace: 'nowrap' }}>
                          {cp.bodyColor || cp.trolleyColor || cp.driveColor ? (
                            <div style={{ display: 'flex', flexDirection: 'column', gap: 2 }}>
                              {cp.bodyColor && <div><span style={{ color: '#64748b' }}>Body:</span> <strong>{cp.bodyColor}</strong></div>}
                              {cp.trolleyColor && <div><span style={{ color: '#64748b' }}>Trolley:</span> <strong>{cp.trolleyColor}</strong></div>}
                              {cp.driveColor && <div><span style={{ color: '#64748b' }}>Drive:</span> <strong>{cp.driveColor}</strong></div>}
                            </div>
                          ) : (
                            '—'
                          )}
                        </td>
                        <td style={{ padding: '8px 10px', verticalAlign: 'top', whiteSpace: 'nowrap' }}>
                          <button
                            type="button"
                            onClick={() => setTaskModalProjectId(p.id)}
                            title="Click to update Floor Production Stages"
                            style={{
                              cursor: 'pointer',
                              border: `1px solid ${isReady ? '#86efac' : progress.completed > 0 ? '#93c5fd' : '#cbd5e1'}`,
                              background: isReady ? '#f0fdf4' : progress.completed > 0 ? '#eff6ff' : '#f8fafc',
                              color: isReady ? '#166534' : progress.completed > 0 ? '#1e40af' : '#334155',
                              borderRadius: 6,
                              padding: '5px 9px',
                              fontSize: 11.5,
                              fontWeight: 700,
                              display: 'flex',
                              flexDirection: 'column',
                              gap: 3,
                              minWidth: 120,
                              textAlign: 'left',
                            }}
                          >
                            <span>{statusLabel}{taskNoteCount > 0 ? ` · 📝 ${taskNoteCount}` : ''}</span>
                            <span style={{ display: 'block', width: '100%', height: 3, borderRadius: 99, background: '#e2e8f0', overflow: 'hidden' }}>
                              <span style={{ display: 'block', width: `${pct}%`, height: '100%', background: isReady ? '#16a34a' : '#2563eb' }} />
                            </span>
                          </button>
                        </td>
                        <td style={{ padding: '8px 10px', verticalAlign: 'top', textAlign: 'right', whiteSpace: 'nowrap' }}>
                          <button
                            type="button"
                            className="btn ghost sm"
                            style={{ padding: '5px 10px', fontSize: 11.5 }}
                            disabled={viewingShearingId === p.id}
                            title="View Shearing Size & Hardware List on screen"
                            onClick={() => handleViewShearingAndHardware(p)}
                          >
                            {viewingShearingId === p.id ? 'Loading…' : '👁 View Shearing & HW'}
                          </button>
                        </td>
                      </tr>
                    )
                  }

                  return (
                    <tr
                      key={p.id}
                      draggable={canDragMfg}
                      onDragStart={() => canDragMfg && setDraggingOrderId(p.id)}
                      onDragOver={(e) => {
                        if (!canDragMfg || !draggingOrderId) return
                        e.preventDefault()
                        if (dragOverOrderId !== p.id) setDragOverOrderId(p.id)
                      }}
                      onDragLeave={() => {
                        if (dragOverOrderId === p.id) setDragOverOrderId(null)
                      }}
                      onDrop={(e) => {
                        if (!canDragMfg || !draggingOrderId) return
                        e.preventDefault()
                        const srcId = draggingOrderId
                        setDraggingOrderId(null)
                        setDragOverOrderId(null)
                        handleReorderManufacturingList(srcId, rowIdx)
                      }}
                      onDragEnd={() => {
                        setDraggingOrderId(null)
                        setDragOverOrderId(null)
                      }}
                      className={dragOverOrderId === p.id && draggingOrderId !== p.id ? 'op-drag-row-over' : undefined}
                      style={{
                        borderBottom: '1px solid #f1f5f9',
                        background: isCancelled ? '#fef2f2' : isOnHold ? '#fffaf5' : undefined,
                      }}
                    >
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', whiteSpace: 'nowrap' }}>
                        <div style={{ display: 'flex', alignItems: 'center', gap: 5 }}>
                          {canDragMfg && (
                            <span className="op-drag-handle" title="Drag row to reorder">⋮⋮</span>
                          )}
                          <div>
                            <div style={{ display: 'flex', alignItems: 'center', gap: 4 }}>
                              <span className="font-mono" style={{ fontWeight: 700, color: '#0f172a', fontSize: 12.5 }}>
                                {details.order_no || 'ORD-PENDING'}
                              </span>
                              {canDragMfg && rowIdx > 0 && (
                                <button
                                  type="button"
                                  className="btn ghost xs"
                                  title="Bring order to top"
                                  onClick={() => handleReorderManufacturingList(p.id, 0)}
                                  style={{ padding: '0 4px', fontSize: 10, lineHeight: '16px', height: 18 }}
                                >
                                  ⤒
                                </button>
                              )}
                            </div>
                            {isOffice ? (
                              <>
                                <div style={{ fontSize: 11, color: '#475569' }}>{qtnNo}</div>
                                {renderOrderNoteBadge(details)}
                                {isOnHold && (
                                  <div style={{ marginTop: 3 }}>
                                    <span className="status-pill status-on_hold" style={{ fontSize: 10, padding: '1px 6px' }}>⏸ On Hold</span>
                                    {details.hold_reason && <div className="tiny muted" style={{ maxWidth: 150, whiteSpace: 'normal', marginTop: 2 }}>{details.hold_reason}</div>}
                                  </div>
                                )}
                                {isCancelled && (
                                  <div style={{ marginTop: 3 }}>
                                    <span className="status-pill status-cancelled" style={{ fontSize: 10, padding: '1px 6px' }}>✕ Cancelled</span>
                                    {details.cancel_reason && <div className="tiny muted" style={{ maxWidth: 150, whiteSpace: 'normal', marginTop: 2 }}>{details.cancel_reason}</div>}
                                  </div>
                                )}
                              </>
                            ) : (
                              <>
                                <button
                                  type="button"
                                  className="proj-title-btn"
                                  onClick={() => onOpenProject(p.id)}
                                  style={{ fontSize: 11, color: '#475569', padding: 0, textAlign: 'left' }}
                                >
                                  {qtnNo}
                                </button>
                                {renderOrderNoteBadge(details)}
                              </>
                            )}
                          </div>
                        </div>
                      </td>
                      {!isOffice && (
                        <td style={{ padding: '8px 10px', verticalAlign: 'top', whiteSpace: 'nowrap' }}>
                          <button
                            type="button"
                            onClick={() => setTaskModalProjectId(p.id)}
                            title="Click to update Floor Production Stages"
                            style={{
                              cursor: 'pointer',
                              border: `1px solid ${isReady ? '#86efac' : progress.completed > 0 ? '#93c5fd' : '#cbd5e1'}`,
                              background: isReady ? '#f0fdf4' : progress.completed > 0 ? '#eff6ff' : '#f8fafc',
                              color: isReady ? '#166534' : progress.completed > 0 ? '#1e40af' : '#334155',
                              borderRadius: 6,
                              padding: '4px 8px',
                              fontSize: 11,
                              fontWeight: 700,
                              display: 'flex',
                              flexDirection: 'column',
                              gap: 3,
                              minWidth: 118,
                              textAlign: 'left',
                            }}
                          >
                            <span>
                              {statusLabel}
                              {(details.tasks || []).some((t) => Boolean(t.note && t.note.trim()))
                                ? ` · 📝 ${(details.tasks || []).filter((t) => Boolean(t.note && t.note.trim())).length}`
                                : ''}
                            </span>
                            <span style={{ display: 'block', width: '100%', height: 3, borderRadius: 99, background: '#e2e8f0', overflow: 'hidden' }}>
                              <span style={{ display: 'block', width: `${pct}%`, height: '100%', background: isReady ? '#16a34a' : '#2563eb' }} />
                            </span>
                          </button>
                          {isOnHold && (
                            <div style={{ marginTop: 4 }}>
                              <span className="status-pill status-on_hold" style={{ fontSize: 10, padding: '1px 6px' }}>
                                ⏸ On Hold
                              </span>
                              {details.hold_reason && (
                                <div className="tiny muted" style={{ maxWidth: 140, whiteSpace: 'normal', marginTop: 2 }}>
                                  {details.hold_reason}
                                </div>
                              )}
                            </div>
                          )}
                          {isCancelled && (
                            <div style={{ marginTop: 4 }}>
                              <span className="status-pill status-cancelled" style={{ fontSize: 10, padding: '1px 6px' }}>
                                ✕ Cancelled
                              </span>
                              {details.cancel_reason && (
                                <div className="tiny muted" style={{ maxWidth: 140, whiteSpace: 'normal', marginTop: 2 }}>
                                  {details.cancel_reason}
                                </div>
                              )}
                            </div>
                          )}
                        </td>
                      )}
                      {!isOffice && (
                        <td style={{ padding: '8px 10px', verticalAlign: 'top', maxWidth: 230 }}>
                          <div style={{ fontWeight: 600, color: '#0f172a' }}>{clientName}</div>
                          <div style={{ fontSize: 11, color: '#64748b', marginTop: 1 }}>
                            Ht: {heightStr} · Body: {bodyTotal || '—'}{' '}
                            {formatOrderColorSummary(details) ? `· ${formatOrderColorSummary(details)}` : ''}
                          </div>
                        </td>
                      )}
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', fontSize: 11.5 }}>
                        <div><span style={{ color: '#64748b' }}>PI:</span> {details.pi_no || '—'}</div>
                        <div><span style={{ color: '#64748b' }}>PO:</span> {details.po_no || '—'}</div>
                        <div><span style={{ color: '#64748b' }}>Bill:</span> {details.bill_no || (isNoGst ? '—' : 'At Dispatch')}</div>
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top' }}>
                        <div style={{ display: 'flex', flexDirection: 'column', gap: 4, maxWidth: 165 }}>
                          {!isOffice && (
                            <div style={{ display: 'flex', alignItems: 'center', gap: 3 }}>
                              <select
                                className="select-input compact"
                                aria-label="Installation Fitter"
                                value={details.fitter_id || ''}
                                onChange={(e) => handleInlineVendorChange(p, 'fitter', e.target.value)}
                                style={{ flex: 1, fontSize: 11, padding: '2px 5px', height: 24 }}
                              >
                                <option value="">Fitter...</option>
                                {fitters.map((f) => (
                                  <option key={f.id} value={f.id}>{f.name}</option>
                                ))}
                              </select>
                              {(isAdminOrOwner || isOffice) && (
                                <button
                                  type="button"
                                  className="btn ghost sm"
                                  title="Add Fitter"
                                  onClick={() => setQuickVendorModal({ kind: 'fitter', targetProjectId: p.id })}
                                  style={{ padding: '0 6px', height: 24, fontSize: 11 }}
                                >
                                  +
                                </button>
                              )}
                            </div>
                          )}
                          <div style={{ display: 'flex', alignItems: 'center', gap: 3 }}>
                            <select
                              className="select-input compact"
                              aria-label="Transportation"
                              value={details.transporter_id || ''}
                              onChange={(e) => handleInlineVendorChange(p, 'transporter', e.target.value)}
                              style={{ flex: 1, fontSize: 11, padding: '2px 5px', height: 24 }}
                            >
                              <option value="">Transport...</option>
                              {transporters.map((t) => (
                                <option key={t.id} value={t.id}>{t.name}</option>
                              ))}
                            </select>
                            {(isAdminOrOwner || isOffice) && (
                              <button
                                type="button"
                                className="btn ghost sm"
                                title="Add Transporter"
                                onClick={() => setQuickVendorModal({ kind: 'transporter', targetProjectId: p.id })}
                                style={{ padding: '0 6px', height: 24, fontSize: 11 }}
                              >
                                +
                              </button>
                            )}
                          </div>
                        </div>
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', textAlign: 'right' }}>
                        {renderAmountCell(row, !isOffice)}
                        {isOffice ? (
                          <div style={{ fontSize: 11, color: '#334155', fontWeight: 600, marginTop: 3 }}>
                            {row.officeStaffLabel}
                          </div>
                        ) : (
                          <>
                            <div style={{ fontSize: 11, color: '#64748b', marginTop: 2 }}>{details.assigned_to || '—'}</div>
                            {sharedLabel && (
                              <div style={{ fontSize: 10.5, color: '#2563eb', marginTop: 1 }}>
                                Shared: {sharedLabel}
                              </div>
                            )}
                            {renderLastChangeBadge(row, 'right')}
                          </>
                        )}
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', textAlign: 'right', whiteSpace: 'nowrap' }}>
                        <div style={{ display: 'inline-flex', gap: 5, flexWrap: 'wrap', justifyContent: 'flex-end' }}>
                          {(isAdminOrOwner || isStaffMember) && (
                            <>
                              <button
                                type="button"
                                className="btn ghost sm"
                                style={{ padding: '4px 8px', fontSize: 11.5 }}
                                disabled={viewingShearingId === p.id}
                                title="View Shearing Size & Hardware List"
                                onClick={() => handleViewShearingAndHardware(p)}
                              >
                                {viewingShearingId === p.id ? '…' : '👁 View'}
                              </button>
                              <button
                                type="button"
                                className="btn ghost sm"
                                style={{ padding: '4px 8px', fontSize: 11.5 }}
                                disabled={downloadingShearingId === p.id}
                                title="Download Shearing Size PDF & Hardware List Excel"
                                onClick={() => handleDownloadShearingSize(p)}
                              >
                                {downloadingShearingId === p.id ? '…' : '⬇ Shearing + HW'}
                              </button>
                            </>
                          )}
                          <button type="button" className="btn ghost sm" style={{ padding: '4px 8px', fontSize: 11.5 }} onClick={() => openEditModal(p)}>
                            Edit
                          </button>
                          {!isOnHold && !isCancelled && (
                            <>
                              <button
                                type="button"
                                className="btn primary sm"
                                style={{ padding: '4px 9px', fontSize: 11.5 }}
                                disabled={savingId === p.id}
                                title={savingId === p.id ? 'Saving changes…' : 'Enter Bill No / Transport and dispatch'}
                                onClick={() => openDispatchModal(p)}
                              >
                                Dispatch →
                              </button>
                              {isAdminOrOwner && (
                                <>
                                  <span className="action-sep" aria-hidden />
                                  <button
                                    type="button"
                                    className="btn ghost sm"
                                    style={{ padding: '4px 8px', fontSize: 11.5, color: '#9a3412', borderColor: '#fdba74' }}
                                    disabled={savingId === p.id}
                                    title={savingId === p.id ? 'Saving changes…' : 'Pause production and move order On Hold'}
                                    onClick={() => setHoldCancelModal({ project: p, action: 'hold', reason: details.hold_reason || '' })}
                                  >
                                    Hold
                                  </button>
                                  <button
                                    type="button"
                                    className="btn ghost sm"
                                    style={{ padding: '4px 8px', fontSize: 11.5, color: '#b91c1c', borderColor: '#fca5a5' }}
                                    disabled={savingId === p.id}
                                    title={savingId === p.id ? 'Saving changes…' : 'Cancel this manufacturing order'}
                                    onClick={() => setHoldCancelModal({ project: p, action: 'cancel', reason: details.cancel_reason || '' })}
                                  >
                                    Cancel
                                  </button>
                                </>
                              )}
                            </>
                          )}
                          {isAdminOrOwner && isOnHold && (
                            <>
                              <button
                                type="button"
                                className="btn primary sm"
                                style={{ padding: '4px 9px', fontSize: 11.5 }}
                                disabled={savingId === p.id}
                                title={savingId === p.id ? 'Saving changes…' : 'Resume production back to Manufacturing/Ready'}
                                onClick={() => handleResumeFromHold(p)}
                              >
                                Resume Mfg
                              </button>
                              <span className="action-sep" aria-hidden />
                              <button
                                type="button"
                                className="btn ghost sm"
                                style={{ padding: '4px 8px', fontSize: 11.5, color: '#b91c1c', borderColor: '#fca5a5' }}
                                disabled={savingId === p.id}
                                title={savingId === p.id ? 'Saving changes…' : 'Cancel this order'}
                                onClick={() => setHoldCancelModal({ project: p, action: 'cancel', reason: details.cancel_reason || '' })}
                              >
                                Cancel
                              </button>
                            </>
                          )}
                          {isAdminOrOwner && isCancelled && (
                            <button
                              type="button"
                              className="btn ghost sm"
                              style={{ padding: '4px 9px', fontSize: 11.5 }}
                              disabled={savingId === p.id}
                              onClick={() => handleRestoreCancelledOrder(p)}
                            >
                              Restore to Pending
                            </button>
                          )}
                        </div>
                      </td>
                    </tr>
                  )
                })
              )}
            </tbody>
          </table>
          </div>

          <div className="op-mobile-cards">
            {manufacturingOrders.length === 0 ? (
              <div className="card">
                <EmptyGuide
                  title={
                    mfgFilter === 'on_hold'
                      ? 'No orders On Hold'
                      : mfgFilter === 'cancelled'
                        ? 'No cancelled orders'
                        : mfgFilter === 'ready'
                          ? 'No orders Ready for Dispatch yet'
                          : 'No orders in Manufacturing'
                  }
                  nextStep={
                    isFloorOperator
                      ? 'Manufacturing orders appear here once scheduled by Admin.'
                      : isOffice
                        ? 'Orders moved into Manufacturing by Admin appear here.'
                        : 'Switch filter back to "All Active" or check Pending Orders.'
                  }
                  actionLabel={mfgFilter === 'all' ? (isFloorOperator || isOffice ? undefined : 'Go to Pending Orders') : 'Show All Active'}
                  onAction={mfgFilter === 'all' ? (isFloorOperator || isOffice ? undefined : () => setSubTab('pending')) : () => setMfgFilter('all')}
                />
              </div>
            ) : (
              manufacturingOrders.map((row, rowIdx) => {
                const { project: p, details, isNoGst, heightStr, bodyTotal, clientName, qtnNo, progress, sharedLabel } = row
                const st = String(p.status || '').toLowerCase()
                const isReady = st === 'ready'
                const isOnHold = st === 'on_hold'
                const isCancelled = st === 'cancelled'
                const pct = progress.total > 0 ? Math.round((progress.completed / progress.total) * 100) : 0
                const statusLabel = isReady
                  ? '✓ Ready'
                  : progress.completed > 0
                    ? `Partly Ready (${progress.completed}/${progress.total})`
                    : `0/${progress.total} Tasks`
                return (
                  <div
                    key={p.id}
                    className="op-mobile-card"
                    style={{ background: isCancelled ? '#fef2f2' : isOnHold ? '#fffaf5' : '#ffffff' }}
                  >
                    <div className="op-mobile-card-head">
                      <div>
                        <div className="font-mono" style={{ fontWeight: 800, fontSize: 15, color: '#0f172a' }}>
                          {details.order_no || 'ORD-PENDING'}
                        </div>
                        {!isFloorOperator && (
                          <>
                            <div className="tiny muted">{qtnNo}</div>
                            {renderOrderNoteBadge(details)}
                            {isOffice && isOnHold && (
                              <span className="status-pill status-on_hold" style={{ fontSize: 10, padding: '1px 6px', marginTop: 3, display: 'inline-block' }}>⏸ On Hold</span>
                            )}
                            {isOffice && isCancelled && (
                              <span className="status-pill status-cancelled" style={{ fontSize: 10, padding: '1px 6px', marginTop: 3, display: 'inline-block' }}>✕ Cancelled</span>
                            )}
                          </>
                        )}
                      </div>
                      {isFloorOperator ? (
                        <div>
                          <span className="chip sm" style={{ background: isReady ? '#dcfce7' : '#eff6ff', color: isReady ? '#166534' : '#1e40af', fontWeight: 700 }}>
                            {statusLabel}
                          </span>
                        </div>
                      ) : (
                        renderAmountCell(row, !isOffice)
                      )}
                    </div>

                    {isFloorOperator ? (
                      <>
                        {(() => {
                          const rem = p.summary?.reminder
                          const hasFloorReminder = Boolean(rem && !rem.dismissed && (rem.note || rem.date))
                          const cp = resolveOrderColorParts(details)
                          return (
                            <>
                              <div className="op-mc-grid">
                                <div>
                                  <div className="op-mc-label">Height</div>
                                  <div className="op-mc-val">{heightStr || '—'}</div>
                                </div>
                                <div>
                                  <div className="op-mc-label">Body</div>
                                  <div className="op-mc-val">{bodyTotal || '—'}</div>
                                </div>
                                <div style={{ gridColumn: '1 / -1' }}>
                                  <div className="op-mc-label">Colour</div>
                                  <div className="op-mc-val">
                                    {cp.bodyColor || cp.trolleyColor || cp.driveColor ? (
                                      <div style={{ display: 'flex', flexDirection: 'column', gap: 2 }}>
                                        {cp.bodyColor && <div>Body: <strong>{cp.bodyColor}</strong></div>}
                                        {cp.trolleyColor && <div>Trolley: <strong>{cp.trolleyColor}</strong></div>}
                                        {cp.driveColor && <div>Drive: <strong>{cp.driveColor}</strong></div>}
                                      </div>
                                    ) : '—'}
                                  </div>
                                </div>
                                {hasFloorReminder && (
                                  <div style={{ gridColumn: '1 / -1', padding: '5px 8px', borderRadius: 6, background: '#fffbeb', border: '1px solid #fde68a', color: '#92400e', fontSize: 12 }}>
                                    <strong>🔔 Reminder:</strong>{' '}
                                    {rem.date ? `${new Date(rem.date).toLocaleDateString('en-IN', { day: 'numeric', month: 'short' })} — ` : ''}
                                    {rem.note || 'Reminder scheduled'}
                                  </div>
                                )}
                                {details.special_notes && (
                                  <div style={{ gridColumn: '1 / -1', padding: '5px 8px', borderRadius: 6, background: '#f8fafc', border: '1px solid #cbd5e1', color: '#334155', fontSize: 12 }}>
                                    <strong>📝 Note:</strong> {details.special_notes}
                                  </div>
                                )}
                              </div>
                              <div className="op-mc-actions">
                                <button
                                  type="button"
                                  className="btn primary sm"
                                  onClick={() => setTaskModalProjectId(p.id)}
                                >
                                  Tasks ({progress.completed}/{progress.total})
                                  {(details.tasks || []).some((t) => Boolean(t.note && t.note.trim()))
                                    ? ` · 📝 ${(details.tasks || []).filter((t) => Boolean(t.note && t.note.trim())).length}`
                                    : ''}
                                </button>
                                <button
                                  type="button"
                                  className="btn ghost sm"
                                  disabled={viewingShearingId === p.id}
                                  title="View Shearing Size & Hardware List on screen"
                                  onClick={() => handleViewShearingAndHardware(p)}
                                >
                                  {viewingShearingId === p.id ? 'Loading…' : '👁 View Shearing & HW'}
                                </button>
                              </div>
                            </>
                          )
                        })()}
                      </>
                    ) : (
                      <>
                        <div className="op-mc-grid">
                          {!isOffice && (
                            <>
                              <div>
                                <div className="op-mc-label">Client</div>
                                <div className="op-mc-val">{clientName}</div>
                              </div>
                              <div>
                                <div className="op-mc-label">Height / Body</div>
                                <div className="op-mc-val">{heightStr} · {bodyTotal || '—'}</div>
                              </div>
                            </>
                          )}
                          <div>
                            <div className="op-mc-label">PI / PO</div>
                            <div className="op-mc-val">{details.pi_no || '—'} / {details.po_no || '—'}</div>
                          </div>
                          <div>
                            <div className="op-mc-label">Bill No</div>
                            <div className="op-mc-val">{details.bill_no || (isNoGst ? '—' : 'At Dispatch')}</div>
                          </div>
                          <div>
                            <div className="op-mc-label">Staff</div>
                            <div className="op-mc-val">
                              {isOffice ? (
                                <div style={{ fontWeight: 600 }}>{row.officeStaffLabel}</div>
                              ) : (
                                <>
                                  <div>{details.assigned_to || '—'}</div>
                                  {sharedLabel && (
                                    <div style={{ fontSize: 11, color: '#2563eb', marginTop: 1 }}>Shared: {sharedLabel}</div>
                                  )}
                                  {renderLastChangeBadge(row)}
                                </>
                              )}
                            </div>
                          </div>
                          {!isOffice && (
                            <div>
                              <div className="op-mc-label">Tasks</div>
                              <div className="op-mc-val">
                                <button
                                  type="button"
                                  className="btn ghost xs"
                                  onClick={() => setTaskModalProjectId(p.id)}
                                  style={{ padding: '2px 6px' }}
                                >
                                  {statusLabel} ({pct}%)
                                </button>
                              </div>
                            </div>
                          )}
                          {!isOffice && (
                            <div>
                              <div className="op-mc-label">Fitter</div>
                              <select
                                className="select-input compact"
                                value={details.fitter_id || ''}
                                onChange={(e) => handleInlineVendorChange(p, 'fitter', e.target.value)}
                                style={{ width: '100%', marginTop: 2, fontSize: 12 }}
                              >
                                <option value="">Fitter...</option>
                                {fitters.map((f) => <option key={f.id} value={f.id}>{f.name}</option>)}
                              </select>
                            </div>
                          )}
                          <div>
                            <div className="op-mc-label">Transport</div>
                            <select
                              className="select-input compact"
                              value={details.transporter_id || ''}
                              onChange={(e) => handleInlineVendorChange(p, 'transporter', e.target.value)}
                              style={{ width: '100%', marginTop: 2, fontSize: 12 }}
                            >
                              <option value="">Transport...</option>
                              {transporters.map((t) => <option key={t.id} value={t.id}>{t.name}</option>)}
                            </select>
                          </div>
                        </div>
                        <div className="op-mc-actions">
                          {isAdminOrOwner && rowIdx > 0 && (
                            <button type="button" className="btn ghost sm" onClick={() => handleReorderManufacturingList(p.id, 0)}>
                              ⤒ Top
                            </button>
                          )}
                          {(isAdminOrOwner || isStaffMember) && (
                            <>
                              <button type="button" className="btn ghost sm" disabled={viewingShearingId === p.id} title="View Shearing Size & Hardware List" onClick={() => handleViewShearingAndHardware(p)}>
                                {viewingShearingId === p.id ? '…' : '👁 View'}
                              </button>
                              <button type="button" className="btn ghost sm" disabled={downloadingShearingId === p.id} title="Download Shearing Size PDF & Hardware List Excel" onClick={() => handleDownloadShearingSize(p)}>
                                {downloadingShearingId === p.id ? 'Exporting…' : '⬇ Shearing + HW'}
                              </button>
                            </>
                          )}
                          <button type="button" className="btn ghost sm" onClick={() => openEditModal(p)}>Edit</button>
                          {!isOnHold && !isCancelled && (
                            <button type="button" className="btn primary sm" disabled={savingId === p.id} onClick={() => openDispatchModal(p)}>
                              Dispatch →
                            </button>
                          )}
                          {isAdminOrOwner && !isOnHold && !isCancelled && (
                            <>
                              <button type="button" className="btn ghost sm" style={{ color: '#9a3412', borderColor: '#fdba74' }} onClick={() => setHoldCancelModal({ project: p, action: 'hold', reason: details.hold_reason || '' })}>
                                Hold
                              </button>
                              <button type="button" className="btn ghost sm" style={{ color: '#b91c1c', borderColor: '#fca5a5' }} onClick={() => setHoldCancelModal({ project: p, action: 'cancel', reason: details.cancel_reason || '' })}>
                                Cancel
                              </button>
                            </>
                          )}
                        </div>
                      </>
                    )}
                  </div>
                )
              })
            )}
          </div>
        </div>
      )}

      {/* 3. DISPATCHED ORDERS — DESKTOP TABLE + MOBILE CARDS */}
      {!isFloorOperator && subTab === 'dispatched' && (
        <>
        <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', marginBottom: 8, fontSize: 12, color: '#475569' }}>
          <span>
            <strong>{dispatchedOrders.length}</strong> dispatched order{dispatchedOrders.length === 1 ? '' : 's'} · Total Bodies: <strong>{kpiStats.dispatchedBodies}</strong>
          </span>
        </div>
        <div className="card op-desktop-table" style={{ padding: 0, overflowX: 'auto', border: '1px solid #e2e8f0' }}>
          <table className="tbl" style={{ width: '100%', fontSize: 12, borderCollapse: 'collapse' }}>
            <thead>
              <tr style={{ background: '#f8fafc', borderBottom: '1px solid #e2e8f0' }}>
                <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>Order &amp; Bill No</th>
                <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>QTN &amp; PI/PO</th>
                <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>Client &amp; Specs</th>
                <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>{isOffice ? 'Transport' : 'Fitter & Transport'}</th>
                <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>Assigned &amp; Date</th>
                <th style={{ padding: '8px 10px', textAlign: 'right', fontSize: 11, color: '#64748b' }}>Amount</th>
                <th style={{ padding: '8px 10px', textAlign: 'right', fontSize: 11, color: '#64748b' }}>Action</th>
              </tr>
            </thead>
            <tbody>
              {dispatchedOrders.length === 0 ? (
                <tr>
                  <td colSpan={7}>
                    <EmptyGuide
                      title="No dispatched orders yet"
                      nextStep="Once manufacturing tasks are complete, open Manufacturing & Ready and click Dispatch → to assign a Transporter, and Bill No."
                      actionLabel="Go to Manufacturing & Ready"
                      onAction={() => setSubTab('manufacturing')}
                    />
                  </td>
                </tr>
              ) : (
                dispatchedOrders.map((row) => {
                  const { project: p, details, heightStr, bodyTotal, clientName, qtnNo, sharedLabel } = row
                  return (
                    <tr key={p.id} style={{ borderBottom: '1px solid #f1f5f9' }}>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top' }}>
                        <div className="font-mono" style={{ fontWeight: 700, color: '#0f172a' }}>{details.order_no || '—'}</div>
                        <span className="tiny font-mono" style={{ color: '#475569' }}>FY {row.orderFy}</span>
                        <div style={{ fontSize: 11, marginTop: 1 }}>
                          {details.bill_no ? (
                            <span className="font-mono" style={{ color: '#334155' }}>Bill: {details.bill_no}</span>
                          ) : (
                            <span style={{ color: '#94a3b8' }}>—</span>
                          )}
                        </div>
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', fontSize: 11.5 }}>
                        {isOffice ? (
                          <strong style={{ color: '#0f172a' }}>{qtnNo}</strong>
                        ) : (
                          <button
                            type="button"
                            className="proj-title-btn"
                            onClick={() => onOpenProject(p.id)}
                            style={{ fontWeight: 700, padding: 0, textAlign: 'left', color: '#0f172a' }}
                          >
                            {qtnNo}
                          </button>
                        )}
                        {renderOrderNoteBadge(details)}
                        <div style={{ color: '#64748b' }}>
                          PI: {details.pi_no || '—'} · PO: {details.po_no || '—'}
                        </div>
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', maxWidth: 230 }}>
                        <div style={{ fontWeight: 600, color: '#0f172a' }}>{clientName}</div>
                        <div style={{ fontSize: 11, color: '#64748b' }}>
                          Ht: {heightStr} · Body: {bodyTotal || '—'}{' '}
                          {formatOrderColorSummary(details) ? `· ${formatOrderColorSummary(details)}` : ''}
                        </div>
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', fontSize: 11.5 }}>
                        {!isOffice && (
                          <div><span style={{ color: '#64748b' }}>Fitter:</span> {details.fitter_name || '—'}</div>
                        )}
                        <div><span style={{ color: '#64748b' }}>Transport:</span> {details.transporter_name || '—'}</div>
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', fontSize: 11.5 }}>
                        {isOffice ? (
                          <>
                            <div style={{ fontWeight: 600, color: '#334155' }}>{row.officeStaffLabel}</div>
                            <div style={{ color: '#64748b', marginTop: 1 }}>{details.dispatched_at ? timeAgo(details.dispatched_at) : '—'}</div>
                          </>
                        ) : (
                          <>
                            <div>{details.assigned_to || '—'}</div>
                            {sharedLabel && (
                              <div style={{ fontSize: 10.5, color: '#2563eb', marginTop: 1 }}>
                                Shared: {sharedLabel}
                              </div>
                            )}
                            <div style={{ color: '#64748b' }}>{details.dispatched_at ? timeAgo(details.dispatched_at) : '—'}</div>
                            {renderLastChangeBadge(row)}
                          </>
                        )}
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top' }}>
                        {renderAmountCell(row, true)}
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', textAlign: 'right', whiteSpace: 'nowrap' }}>
                        <div style={{ display: 'inline-flex', alignItems: 'center', gap: 5 }}>
                          <button type="button" className="btn ghost sm" style={{ padding: '4px 8px', fontSize: 11.5 }} onClick={() => openEditModal(p)}>
                            Edit
                          </button>
                          {isAdminOrOwner && (
                            <button
                              type="button"
                              className="btn primary sm"
                              style={{ padding: '4px 9px', fontSize: 11.5, background: '#059669', borderColor: '#059669' }}
                              disabled={savingId === p.id}
                              title="Mark order as Completed after payments and handover are done"
                              onClick={() => openCompleteOrderModal(p)}
                            >
                              Complete ✓
                            </button>
                          )}
                        </div>
                      </td>
                    </tr>
                  )
                })
              )}
            </tbody>
          </table>
        </div>

        <div className="op-mobile-cards">
          {dispatchedOrders.length === 0 ? (
            <div className="card">
              <EmptyGuide
                title="No dispatched orders yet"
                nextStep="Open Manufacturing & Ready and click Dispatch → to dispatch an order."
                actionLabel="Go to Manufacturing & Ready"
                onAction={() => setSubTab('manufacturing')}
              />
            </div>
          ) : (
            dispatchedOrders.map((row) => {
              const { project: p, details, heightStr, bodyTotal, clientName, qtnNo, sharedLabel } = row
              return (
                <div key={p.id} className="op-mobile-card">
                  <div className="op-mobile-card-head">
                    <div>
                      <div className="font-mono" style={{ fontWeight: 800, fontSize: 14, color: '#0f172a' }}>
                        {details.order_no || '—'}
                      </div>
                      <div className="tiny muted">
                        {details.bill_no ? `Bill: ${details.bill_no}` : '—'} · {qtnNo}
                      </div>
                      {renderOrderNoteBadge(details)}
                    </div>
                    {renderAmountCell(row, true)}
                  </div>
                  <div className="op-mc-grid">
                    <div>
                      <div className="op-mc-label">Client</div>
                      <div className="op-mc-val">{clientName}</div>
                    </div>
                    <div>
                      <div className="op-mc-label">Height / Body</div>
                      <div className="op-mc-val">{heightStr} · {bodyTotal || '—'}</div>
                    </div>
                    <div>
                      <div className="op-mc-label">PI / PO</div>
                      <div className="op-mc-val">{details.pi_no || '—'} / {details.po_no || '—'}</div>
                    </div>
                    <div>
                      <div className="op-mc-label">{isOffice ? 'Transport' : 'Fitter / Transport'}</div>
                      <div className="op-mc-val">{!isOffice && `${details.fitter_name || '—'} / `}{details.transporter_name || '—'}</div>
                    </div>
                    <div>
                      <div className="op-mc-label">{isOffice ? 'Staff' : 'Assigned'}</div>
                      <div className="op-mc-val">
                        {isOffice ? (
                          <div style={{ fontWeight: 600 }}>{row.officeStaffLabel}</div>
                        ) : (
                          <>
                            <div>{details.assigned_to || '—'}</div>
                            {sharedLabel && (
                              <div style={{ fontSize: 11, color: '#2563eb', marginTop: 1 }}>Shared: {sharedLabel}</div>
                            )}
                            {renderLastChangeBadge(row)}
                          </>
                        )}
                      </div>
                    </div>
                    <div>
                      <div className="op-mc-label">Dispatched</div>
                      <div className="op-mc-val">{details.dispatched_at ? timeAgo(details.dispatched_at) : '—'}</div>
                    </div>
                  </div>
                  <div className="op-mc-actions">
                    <button type="button" className="btn ghost sm" onClick={() => openEditModal(p)}>Edit</button>
                    {isAdminOrOwner && (
                      <button
                        type="button"
                        className="btn primary sm"
                        style={{ background: '#059669', borderColor: '#059669' }}
                        disabled={savingId === p.id}
                        onClick={() => openCompleteOrderModal(p)}
                      >
                        Complete ✓
                      </button>
                    )}
                  </div>
                </div>
              )
            })
          )}
        </div>
        </>
      )}

      {/* 3B. COMPLETED ORDERS — DESKTOP TABLE + MOBILE CARDS */}
      {!isFloorOperator && !isOffice && subTab === 'completed' && (
        <>
        <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', flexWrap: 'wrap', gap: 8, marginBottom: 8 }}>
          <span style={{ fontSize: 12, color: '#475569' }}>
            <strong>{completedOrders.length}</strong> completed order{completedOrders.length === 1 ? '' : 's'} · Total Bodies: <strong>{kpiStats.completedBodies}</strong>
          </span>
          <button
            type="button"
            className="btn ghost sm"
            onClick={handleExportCompletedExcel}
            disabled={exportingCompleted || completedOrders.length === 0}
            style={{ fontSize: 12 }}
          >
            {exportingCompleted ? 'Exporting…' : 'Export Completed (.xlsx)'}
          </button>
        </div>
        <div className="card op-desktop-table" style={{ padding: 0, overflowX: 'auto', border: '1px solid #e2e8f0' }}>
          <table className="tbl" style={{ width: '100%', fontSize: 12, borderCollapse: 'collapse' }}>
            <thead>
              <tr style={{ background: '#ecfdf5', borderBottom: '1px solid #a7f3d0' }}>
                <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#065f46' }}>Order &amp; Bill No</th>
                <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#065f46' }}>QTN &amp; PI/PO</th>
                <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#065f46' }}>Client &amp; Specs</th>
                <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#065f46' }}>{isOffice ? 'Transport' : 'Fitter & Transport'}</th>
                <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#065f46' }}>Completed &amp; Note</th>
                <th style={{ padding: '8px 10px', textAlign: 'right', fontSize: 11, color: '#065f46' }}>Amount</th>
                <th style={{ padding: '8px 10px', textAlign: 'right', fontSize: 11, color: '#065f46' }}>Actions</th>
              </tr>
            </thead>
            <tbody>
              {completedOrders.length === 0 ? (
                <tr>
                  <td colSpan={7}>
                    <EmptyGuide
                      title={activeFilterCount > 0 || search ? 'No matching completed orders' : 'No completed orders yet'}
                      nextStep={
                        activeFilterCount > 0 || search
                          ? 'Try clearing your search or filters to view all completed orders.'
                          : 'Once a dispatched order has all payments and handover settled, click "Complete ✓" in the Dispatched tab to move it here.'
                      }
                      actionLabel={activeFilterCount > 0 || search ? 'Reset Filters' : 'Go to Dispatched'}
                      onAction={activeFilterCount > 0 || search ? () => { setSearch(''); resetPipelineFilters() } : () => setSubTab('dispatched')}
                    />
                  </td>
                </tr>
              ) : (
                completedOrders.map((row) => {
                  const { project: p, details, financials, heightStr, bodyTotal, clientName, qtnNo, sharedLabel } = row
                  const isSettled = financials.balanceAmount <= 0 && financials.totalAmount > 0
                  return (
                    <tr key={p.id} style={{ borderBottom: '1px solid #f1f5f9' }}>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top' }}>
                        <div className="font-mono" style={{ fontWeight: 700, color: '#065f46' }}>{details.order_no || '—'}</div>
                        <span className="tiny font-mono" style={{ color: '#047857' }}>FY {row.orderFy}</span>
                        <div style={{ fontSize: 11, marginTop: 1 }}>
                          {details.bill_no ? (
                            <span className="font-mono" style={{ color: '#334155' }}>Bill: {details.bill_no}</span>
                          ) : (
                            <span style={{ color: '#94a3b8' }}>—</span>
                          )}
                        </div>
                        <span
                          style={{
                            display: 'inline-block',
                            marginTop: 3,
                            fontSize: 10,
                            fontWeight: 700,
                            padding: '1px 6px',
                            borderRadius: 999,
                            background: '#ecfdf5',
                            color: '#065f46',
                            border: '1px solid #6ee7b7',
                          }}
                        >
                          ✓ Completed
                        </span>
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', fontSize: 11.5 }}>
                        {isOffice ? (
                          <strong style={{ color: '#0f172a' }}>{qtnNo}</strong>
                        ) : (
                          <button
                            type="button"
                            className="proj-title-btn"
                            onClick={() => onOpenProject(p.id)}
                            style={{ fontWeight: 700, padding: 0, textAlign: 'left', color: '#0f172a' }}
                          >
                            {qtnNo}
                          </button>
                        )}
                        {renderOrderNoteBadge(details)}
                        <div style={{ color: '#64748b' }}>
                          PI: {details.pi_no || '—'} · PO: {details.po_no || '—'}
                        </div>
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', maxWidth: 230 }}>
                        <div style={{ fontWeight: 600, color: '#0f172a' }}>{clientName}</div>
                        <div style={{ fontSize: 11, color: '#64748b' }}>
                          Ht: {heightStr} · Body: {bodyTotal || '—'}{' '}
                          {formatOrderColorSummary(details) ? `· ${formatOrderColorSummary(details)}` : ''}
                        </div>
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', fontSize: 11.5 }}>
                        {!isOffice && (
                          <div><span style={{ color: '#64748b' }}>Fitter:</span> {details.fitter_name || '—'}</div>
                        )}
                        <div><span style={{ color: '#64748b' }}>Transport:</span> {details.transporter_name || '—'}</div>
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', fontSize: 11.5 }}>
                        {isOffice ? (
                          <>
                            <div style={{ fontWeight: 600, color: '#334155' }}>{row.officeStaffLabel}</div>
                            <div style={{ color: '#64748b', marginTop: 1 }}>{details.completed_at ? timeAgo(details.completed_at) : (details.dispatched_at ? timeAgo(details.dispatched_at) : '—')}</div>
                            {details.completion_note && (
                              <div style={{ fontSize: 11, color: '#065f46', marginTop: 2 }}>{details.completion_note}</div>
                            )}
                          </>
                        ) : (
                          <>
                            <div>{details.assigned_to || '—'}</div>
                            {sharedLabel && (
                              <div style={{ fontSize: 10.5, color: '#2563eb', marginTop: 1 }}>
                                Shared: {sharedLabel}
                              </div>
                            )}
                            <div style={{ color: '#64748b' }}>
                              {details.completed_at ? `Done ${timeAgo(details.completed_at)}` : (details.dispatched_at ? timeAgo(details.dispatched_at) : '—')}
                            </div>
                            {details.completion_note && (
                              <div style={{ fontSize: 11, color: '#065f46', marginTop: 2 }}>
                                ✓ {details.completion_note}
                              </div>
                            )}
                            {renderLastChangeBadge(row)}
                          </>
                        )}
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top' }}>
                        {renderAmountCell(row, true)}
                        {isSettled && (
                          <div style={{ textAlign: 'right', fontSize: 10, fontWeight: 700, color: '#15803d', marginTop: 2 }}>
                            ✓ Settled
                          </div>
                        )}
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', textAlign: 'right', whiteSpace: 'nowrap' }}>
                        <div style={{ display: 'inline-flex', alignItems: 'center', gap: 5 }}>
                          <button type="button" className="btn ghost sm" style={{ padding: '4px 8px', fontSize: 11.5 }} onClick={() => openEditModal(p)}>
                            Edit
                          </button>
                          {isAdminOrOwner && (
                            <button
                              type="button"
                              className="btn ghost sm"
                              style={{ padding: '4px 8px', fontSize: 11.5, color: '#475569' }}
                              disabled={savingId === p.id}
                              title="Move back to Dispatched"
                              onClick={() => handleRevertCompletedToDispatched(p)}
                            >
                              ← Dispatched
                            </button>
                          )}
                        </div>
                      </td>
                    </tr>
                  )
                })
              )}
            </tbody>
          </table>
        </div>

        <div className="op-mobile-cards">
          {completedOrders.length === 0 ? (
            <div className="card">
              <EmptyGuide
                title={activeFilterCount > 0 || search ? 'No matching completed orders' : 'No completed orders yet'}
                nextStep="Click Complete ✓ on any Dispatched order once payments and handover are done."
                actionLabel={activeFilterCount > 0 || search ? 'Reset Filters' : 'Go to Dispatched'}
                onAction={activeFilterCount > 0 || search ? () => { setSearch(''); resetPipelineFilters() } : () => setSubTab('dispatched')}
              />
            </div>
          ) : (
            completedOrders.map((row) => {
              const { project: p, details, financials, heightStr, bodyTotal, clientName, qtnNo, sharedLabel } = row
              const isSettled = financials.balanceAmount <= 0 && financials.totalAmount > 0
              return (
                <div key={p.id} className="op-mobile-card" style={{ borderColor: '#a7f3d0' }}>
                  <div className="op-mobile-card-head">
                    <div>
                      <div className="font-mono" style={{ fontWeight: 800, fontSize: 14, color: '#065f46' }}>
                        {details.order_no || '—'} · ✓ Completed
                      </div>
                      <div className="tiny muted">
                        {details.bill_no ? `Bill: ${details.bill_no}` : '—'} · {qtnNo}
                      </div>
                      {renderOrderNoteBadge(details)}
                    </div>
                    <div>
                      {renderAmountCell(row, true)}
                      {isSettled && (
                        <div style={{ textAlign: 'right', fontSize: 10, fontWeight: 700, color: '#15803d', marginTop: 2 }}>
                          ✓ Settled
                        </div>
                      )}
                    </div>
                  </div>
                  <div className="op-mc-grid">
                    <div>
                      <div className="op-mc-label">Client</div>
                      <div className="op-mc-val">{clientName}</div>
                    </div>
                    <div>
                      <div className="op-mc-label">Height / Body</div>
                      <div className="op-mc-val">{heightStr} · {bodyTotal || '—'}</div>
                    </div>
                    <div>
                      <div className="op-mc-label">PI / PO</div>
                      <div className="op-mc-val">{details.pi_no || '—'} / {details.po_no || '—'}</div>
                    </div>
                    <div>
                      <div className="op-mc-label">{isOffice ? 'Transport' : 'Fitter / Transport'}</div>
                      <div className="op-mc-val">{!isOffice && `${details.fitter_name || '—'} / `}{details.transporter_name || '—'}</div>
                    </div>
                    <div>
                      <div className="op-mc-label">{isOffice ? 'Staff' : 'Assigned'}</div>
                      <div className="op-mc-val">
                        {isOffice ? (
                          <div style={{ fontWeight: 600 }}>{row.officeStaffLabel}</div>
                        ) : (
                          <>
                            <div>{details.assigned_to || '—'}</div>
                            {sharedLabel && (
                              <div style={{ fontSize: 11, color: '#2563eb', marginTop: 1 }}>Shared: {sharedLabel}</div>
                            )}
                            {renderLastChangeBadge(row)}
                          </>
                        )}
                      </div>
                    </div>
                    <div>
                      <div className="op-mc-label">Completed</div>
                      <div className="op-mc-val">{details.completed_at ? timeAgo(details.completed_at) : '—'}</div>
                    </div>
                    {details.completion_note && (
                      <div style={{ gridColumn: '1 / -1' }}>
                        <div className="op-mc-label">Completion Note</div>
                        <div className="op-mc-val" style={{ color: '#065f46' }}>{details.completion_note}</div>
                      </div>
                    )}
                  </div>
                  <div className="op-mc-actions">
                    <button type="button" className="btn ghost sm" onClick={() => openEditModal(p)}>Edit</button>
                    {isAdminOrOwner && (
                      <button
                        type="button"
                        className="btn ghost sm"
                        disabled={savingId === p.id}
                        onClick={() => handleRevertCompletedToDispatched(p)}
                      >
                        ← Dispatched
                      </button>
                    )}
                  </div>
                </div>
              )
            })
          )}
        </div>
        </>
      )}

      {/* 3C. ALL PAYMENTS RECEIVED LEDGER — DESKTOP TABLE + MOBILE CARDS */}
      {!isFloorOperator && subTab === 'payments' && (
        <div style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(190px, 1fr))', gap: 8 }}>
            <div style={{ background: '#ffffff', border: '1px solid #e2e8f0', borderRadius: 8, padding: '10px 12px' }}>
              <div style={{ fontSize: 11, color: '#64748b', fontWeight: 600 }}>Payments Received</div>
              <div className="font-mono" style={{ fontSize: 17, fontWeight: 800, color: '#15803d', marginTop: 2 }}>
                +{inr(paymentLedgerSummary.totalReceived)}
              </div>
              <div style={{ fontSize: 11, color: '#64748b', marginTop: 2 }}>
                {paymentLedgerSummary.receivedCount} receipt{paymentLedgerSummary.receivedCount === 1 ? '' : 's'} · {paymentLedgerSummary.orderCount} order{paymentLedgerSummary.orderCount === 1 ? '' : 's'}
              </div>
            </div>

            <div style={{ background: '#ffffff', border: '1px solid #e2e8f0', borderRadius: 8, padding: '10px 12px' }}>
              <div style={{ fontSize: 11, color: '#64748b', fontWeight: 600 }}>Net Collected</div>
              <div className="font-mono" style={{ fontSize: 17, fontWeight: 800, color: '#0f172a', marginTop: 2 }}>
                {inr(paymentLedgerSummary.netReceived)}
              </div>
              <div style={{ fontSize: 11, color: '#64748b', marginTop: 2 }}>
                {paymentLedgerSummary.totalAdjustments > 0
                  ? `Adjusted back: +${inr(paymentLedgerSummary.totalAdjustments)}`
                  : `${paymentLedgerSummary.entryCount} total log entr${paymentLedgerSummary.entryCount === 1 ? 'y' : 'ies'}`}
              </div>
            </div>

            <div style={{ background: '#ffffff', border: '1px solid #e2e8f0', borderRadius: 8, padding: '10px 12px' }}>
              <div style={{ fontSize: 11, color: '#64748b', fontWeight: 600 }}>Balance Left (Matching Orders)</div>
              <div className="font-mono" style={{ fontSize: 17, fontWeight: 800, color: paymentLedgerSummary.totalBalanceLeft > 0 ? '#b45309' : '#15803d', marginTop: 2 }}>
                {inr(paymentLedgerSummary.totalBalanceLeft)}
              </div>
              <div style={{ fontSize: 11, color: '#64748b', marginTop: 2 }}>
                Across {paymentLedgerSummary.orderCount} order{paymentLedgerSummary.orderCount === 1 ? '' : 's'} in current view
              </div>
            </div>
          </div>

          <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', flexWrap: 'wrap', gap: 8 }}>
            <div style={{ display: 'inline-flex', background: '#f1f5f9', borderRadius: 7, padding: 3, gap: 2 }}>
              {(
                [
                  { id: 'all', label: 'All Entries' },
                  { id: 'received', label: 'Received Only' },
                  { id: 'adjustments', label: 'Adjustments & Notes' },
                ] as const
              ).map((opt) => {
                const active = payTypeFilter === opt.id
                return (
                  <button
                    key={opt.id}
                    type="button"
                    onClick={() => setPayTypeFilter(opt.id)}
                    style={{
                      border: 'none',
                      borderRadius: 5,
                      padding: '4px 10px',
                      fontSize: 11.5,
                      fontWeight: active ? 700 : 500,
                      background: active ? '#ffffff' : 'transparent',
                      color: active ? '#0f172a' : '#475569',
                      boxShadow: active ? '0 1px 2px rgba(15,23,42,0.06)' : 'none',
                      cursor: 'pointer',
                    }}
                  >
                    {opt.label}
                  </button>
                )
              })}
            </div>

            <div style={{ display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}>
              <select
                className="select-input compact"
                value={payStageFilter}
                onChange={(e) => setPayStageFilter(e.target.value as any)}
                aria-label="Filter payments by order stage"
                style={{ fontSize: 12 }}
              >
                <option value="all">All Order Stages</option>
                {!isOffice && <option value="pending">Pending Order</option>}
                <option value="manufacturing">Manufacturing &amp; Ready</option>
                <option value="dispatched">Dispatched</option>
                {!isOffice && <option value="completed">Completed</option>}
                <option value="hold_cancel">On Hold &amp; Cancelled</option>
              </select>

              <button
                type="button"
                className="btn ghost sm"
                onClick={handleExportPaymentsExcel}
                disabled={exportingPayments || paymentLedgerRows.length === 0}
                style={{ fontSize: 12 }}
              >
                {exportingPayments ? 'Exporting…' : 'Export Excel (.xlsx)'}
              </button>
            </div>
          </div>

          <div className="card op-desktop-table" style={{ padding: 0, overflowX: 'auto', border: '1px solid #e2e8f0' }}>
            <table className="tbl" style={{ width: '100%', fontSize: 12, borderCollapse: 'collapse' }}>
              <thead>
                <tr style={{ background: '#f8fafc', borderBottom: '1px solid #e2e8f0' }}>
                  <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>Date &amp; Recorded By</th>
                  <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>Order &amp; Stage</th>
                  <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>Client &amp; QTN</th>
                  <th style={{ padding: '8px 10px', textAlign: 'right', fontSize: 11, color: '#64748b' }}>Payment</th>
                  <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>Note</th>
                  <th style={{ padding: '8px 10px', textAlign: 'right', fontSize: 11, color: '#64748b' }}>Order Balance</th>
                  <th style={{ padding: '8px 10px', textAlign: 'right', fontSize: 11, color: '#64748b' }}>Action</th>
                </tr>
              </thead>
              <tbody>
                {paymentLedgerRows.length === 0 ? (
                  <tr>
                    <td colSpan={7}>
                      <EmptyGuide
                        title={activeFilterCount > 0 || search || payTypeFilter !== 'all' || payStageFilter !== 'all' ? 'No matching payment entries' : 'No payments recorded yet'}
                        nextStep={
                          activeFilterCount > 0 || search || payTypeFilter !== 'all' || payStageFilter !== 'all'
                            ? 'Clear your search or filters to see all received payments across orders.'
                            : 'Click any order balance in Pending, Manufacturing, or Dispatched to record a received payment or note.'
                        }
                        actionLabel={activeFilterCount > 0 || search || payTypeFilter !== 'all' || payStageFilter !== 'all' ? 'Clear Filters' : 'Go to Manufacturing'}
                        onAction={() => {
                          if (activeFilterCount > 0 || search || payTypeFilter !== 'all' || payStageFilter !== 'all') {
                            setSearch('')
                            resetPipelineFilters()
                            setPayTypeFilter('all')
                            setPayStageFilter('all')
                          } else {
                            setSubTab('manufacturing')
                          }
                        }}
                      />
                    </td>
                  </tr>
                ) : (
                  paymentLedgerRows.map(({ key, entry, row, stageStatus }) => {
                    const { project: p, details, financials, clientName, qtnNo } = row
                    const stageColors = getOrderStageColors(stageStatus)
                    const isSettled = financials.balanceAmount <= 0 && financials.totalAmount > 0
                    return (
                      <tr key={key} style={{ borderBottom: '1px solid #f1f5f9' }}>
                        <td style={{ padding: '8px 10px', verticalAlign: 'top', whiteSpace: 'nowrap' }}>
                          <div className="font-mono" style={{ fontWeight: 600, color: '#0f172a' }}>{entry.date || '—'}</div>
                          <div style={{ fontSize: 11, color: '#64748b' }}>{entry.recorded_by ? `@${entry.recorded_by}` : '—'}</div>
                        </td>
                        <td style={{ padding: '8px 10px', verticalAlign: 'top', whiteSpace: 'nowrap' }}>
                          <div className="font-mono" style={{ fontWeight: 700, color: '#0f172a' }}>{details.order_no || '—'}</div>
                          <div style={{ display: 'flex', alignItems: 'center', gap: 5, marginTop: 2, flexWrap: 'wrap' }}>
                            <span
                              style={{
                                fontSize: 10,
                                fontWeight: 700,
                                padding: '1px 6px',
                                borderRadius: 999,
                                background: stageColors.bg,
                                color: stageColors.color,
                                border: `1px solid ${stageColors.border}`,
                              }}
                            >
                              {formatPipelineStageLabel(stageStatus)}
                            </span>
                            {details.bill_no && <span className="font-mono" style={{ fontSize: 10.5, color: '#475569' }}>Bill: {details.bill_no}</span>}
                          </div>
                        </td>
                        <td style={{ padding: '8px 10px', verticalAlign: 'top', maxWidth: 230 }}>
                          <div style={{ fontWeight: 600, color: '#0f172a' }}>{clientName}</div>
                          <div style={{ fontSize: 11, color: '#64748b' }}>
                            {isOffice ? (
                              <span>{qtnNo}</span>
                            ) : (
                              <button
                                type="button"
                                className="proj-title-btn"
                                onClick={() => onOpenProject(p.id)}
                                style={{ fontSize: 11, fontWeight: 600, padding: 0, textAlign: 'left', color: '#2563eb' }}
                              >
                                {qtnNo}
                              </button>
                            )}
                            {details.pi_no ? ` · PI: ${details.pi_no}` : ''}
                            {details.po_no ? ` · PO: ${details.po_no}` : ''}
                          </div>
                        </td>
                        <td style={{ padding: '8px 10px', verticalAlign: 'top', textAlign: 'right', whiteSpace: 'nowrap' }}>
                          {entry.amount > 0 ? (
                            <span className="font-mono" style={{ fontWeight: 800, color: '#15803d', fontSize: 12.5 }}>
                              +{inr(entry.amount)}
                            </span>
                          ) : entry.amount < 0 ? (
                            <span className="font-mono" style={{ fontWeight: 700, color: '#b45309', fontSize: 12 }}>
                              Adj +{inr(Math.abs(entry.amount))}
                            </span>
                          ) : (
                            <span className="chip sm" style={{ background: '#f1f5f9', color: '#475569', fontSize: 10.5, padding: '1px 6px' }}>
                              Note
                            </span>
                          )}
                        </td>
                        <td style={{ padding: '8px 10px', verticalAlign: 'top', maxWidth: 240, color: '#334155' }}>
                          {entry.note || <span style={{ color: '#94a3b8' }}>—</span>}
                        </td>
                        <td style={{ padding: '8px 10px', verticalAlign: 'top', textAlign: 'right', whiteSpace: 'nowrap' }}>
                          <div className="font-mono" style={{ fontWeight: 700, color: isSettled ? '#15803d' : '#0f172a' }}>
                            Bal: {inr(financials.balanceAmount)}
                          </div>
                          {renderPowderCost(p)}
                          {(!isOffice || stageStatus === 'dispatched') && (
                            <div className="font-mono" style={{ fontSize: 10.5, color: '#64748b' }}>
                              Total: {inr(financials.totalAmount)}
                            </div>
                          )}
                        </td>
                        <td style={{ padding: '8px 10px', verticalAlign: 'top', textAlign: 'right', whiteSpace: 'nowrap' }}>
                          <button
                            type="button"
                            className="btn ghost sm"
                            style={{ padding: '4px 8px', fontSize: 11.5 }}
                            onClick={() => openPaymentModal(p.id)}
                          >
                            + Payment / Log
                          </button>
                        </td>
                      </tr>
                    )
                  })
                )}
              </tbody>
            </table>
          </div>

          <div className="op-mobile-cards">
            {paymentLedgerRows.length === 0 ? (
              <div className="card">
                <EmptyGuide
                  title="No matching payment entries"
                  nextStep="Clear filters or open any order balance to record a payment."
                  actionLabel="Clear Filters"
                  onAction={() => {
                    setSearch('')
                    resetPipelineFilters()
                    setPayTypeFilter('all')
                    setPayStageFilter('all')
                  }}
                />
              </div>
            ) : (
              paymentLedgerRows.map(({ key, entry, row, stageStatus }) => {
                const { project: p, details, financials, clientName, qtnNo } = row
                const stageColors = getOrderStageColors(stageStatus)
                return (
                  <div key={key} className="op-mobile-card">
                    <div className="op-mobile-card-head">
                      <div>
                        <div className="font-mono" style={{ fontWeight: 800, fontSize: 13.5, color: '#0f172a' }}>
                          {details.order_no || qtnNo} · {entry.date || '—'}
                        </div>
                        <div className="tiny muted">{clientName}</div>
                      </div>
                      <div style={{ textAlign: 'right' }}>
                        {entry.amount > 0 ? (
                          <div className="font-mono" style={{ fontWeight: 800, color: '#15803d', fontSize: 14 }}>
                            +{inr(entry.amount)}
                          </div>
                        ) : entry.amount < 0 ? (
                          <div className="font-mono" style={{ fontWeight: 700, color: '#b45309', fontSize: 13 }}>
                            Adj +{inr(Math.abs(entry.amount))}
                          </div>
                        ) : (
                          <span className="chip sm" style={{ background: '#f1f5f9', color: '#475569', fontSize: 10.5, padding: '1px 6px' }}>Note</span>
                        )}
                      </div>
                    </div>
                    <div className="op-mc-grid">
                      <div>
                        <div className="op-mc-label">Stage / Bill</div>
                        <div className="op-mc-val">
                          <span style={{ color: stageColors.color, fontWeight: 700 }}>{formatPipelineStageLabel(stageStatus)}</span>
                          {details.bill_no ? ` · Bill ${details.bill_no}` : ''}
                        </div>
                      </div>
                      <div>
                        <div className="op-mc-label">Recorded By</div>
                        <div className="op-mc-val">{entry.recorded_by ? `@${entry.recorded_by}` : '—'}</div>
                      </div>
                      <div>
                        <div className="op-mc-label">QTN / PI</div>
                        <div className="op-mc-val">{qtnNo}{details.pi_no ? ` · ${details.pi_no}` : ''}</div>
                      </div>
                      <div>
                        <div className="op-mc-label">Balance Left</div>
                        <div className="op-mc-val font-mono">{inr(financials.balanceAmount)}</div>
                        {renderPowderCost(p)}
                      </div>
                      {entry.note && (
                        <div style={{ gridColumn: '1 / -1' }}>
                          <div className="op-mc-label">Note</div>
                          <div className="op-mc-val">{entry.note}</div>
                        </div>
                      )}
                    </div>
                    <div className="op-mc-actions">
                      <button type="button" className="btn ghost sm" onClick={() => openPaymentModal(p.id)}>
                        + Payment / Log
                      </button>
                    </div>
                  </div>
                )
              })
            )}
          </div>
        </div>
      )}

      {/* 4. FITTERS & TRANSPORTERS MASTER */}
      {isAdminOrOwner && subTab === 'vendors' && (
        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(280px, 1fr))', gap: 12 }}>
          <div className="card" style={{ padding: 14, border: '1px solid #e2e8f0' }}>
            <h3 style={{ margin: '0 0 10px', fontSize: 14 }}>Add Fitter or Transporter</h3>
            <form onSubmit={handleAddVendorFromTab} style={{ display: 'flex', flexDirection: 'column', gap: 8 }}>
              <label className="tiny font-bold">
                Type
                <select
                  className="select-input compact"
                  value={vendorTabKind}
                  onChange={(e) => setVendorTabKind(e.target.value as OrderVendorKind)}
                  style={{ width: '100%', marginTop: 3 }}
                >
                  <option value="fitter">Installation Fitter</option>
                  <option value="transporter">Transportation Partner</option>
                  <option value="color">Saved Order Color</option>
                </select>
              </label>
              <label className="tiny font-bold">
                Name
                <input
                  type="text"
                  className="input sm"
                  placeholder={vendorTabKind === 'color' ? 'e.g. Signal Red / RAL 3020' : 'e.g. Ramesh Fitter / VRL Logistics'}
                  value={vendorTabName}
                  onChange={(e) => setVendorTabName(e.target.value)}
                  required
                  style={{ width: '100%', marginTop: 3 }}
                />
              </label>
              {vendorTabKind !== 'color' && (
                <label className="tiny font-bold">
                  Phone (Optional)
                  <input
                    type="text"
                    className="input sm"
                    placeholder="Contact number"
                    value={vendorTabPhone}
                    onChange={(e) => setVendorTabPhone(e.target.value)}
                    style={{ width: '100%', marginTop: 3 }}
                  />
                </label>
              )}
              <button type="submit" className="btn primary sm">
                + Save {vendorTabKind === 'fitter' ? 'Fitter' : vendorTabKind === 'transporter' ? 'Transporter' : 'Color'}
              </button>
            </form>
          </div>

          <div className="card" style={{ padding: 14, border: '1px solid #e2e8f0' }}>
            <h3 style={{ margin: '0 0 10px', fontSize: 14 }}>Installation Fitters ({fitters.length})</h3>
            {fitters.length === 0 ? (
              <p className="tiny muted">No fitters added yet.</p>
            ) : (
              <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
                {fitters.map((v) => (
                  <div key={v.id} className="row between" style={{ padding: '6px 10px', border: '1px solid #f1f5f9', borderRadius: 6, fontSize: 12 }}>
                    <div>
                      <strong>{v.name}</strong>
                      {v.phone && <div className="tiny muted">{v.phone}</div>}
                    </div>
                    <button type="button" className="btn ghost sm" style={{ fontSize: 11 }} onClick={() => handleDeleteVendor(v.id)}>
                      Remove
                    </button>
                  </div>
                ))}
              </div>
            )}
          </div>

          <div className="card" style={{ padding: 14, border: '1px solid #e2e8f0' }}>
            <h3 style={{ margin: '0 0 10px', fontSize: 14 }}>Transporters ({transporters.length})</h3>
            {transporters.length === 0 ? (
              <p className="tiny muted">No transporters added yet.</p>
            ) : (
              <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
                {transporters.map((v) => (
                  <div key={v.id} className="row between" style={{ padding: '6px 10px', border: '1px solid #f1f5f9', borderRadius: 6, fontSize: 12 }}>
                    <div>
                      <strong>{v.name}</strong>
                      {v.phone && <div className="tiny muted">{v.phone}</div>}
                    </div>
                    <button type="button" className="btn ghost sm" style={{ fontSize: 11 }} onClick={() => handleDeleteVendor(v.id)}>
                      Remove
                    </button>
                  </div>
                ))}
              </div>
            )}
          </div>

          <div className="card" style={{ padding: 14, border: '1px solid #e2e8f0' }}>
            <h3 style={{ margin: '0 0 10px', fontSize: 14 }}>Saved Order Colors ({savedColorItems.length})</h3>
            {savedColorItems.length === 0 ? (
              <p className="tiny muted">No custom colors saved yet. Custom colors typed on orders are saved automatically.</p>
            ) : (
              <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
                {savedColorItems.map((v) => (
                  <div key={v.id} className="row between" style={{ padding: '6px 10px', border: '1px solid #f1f5f9', borderRadius: 6, fontSize: 12 }}>
                    <strong>{v.name}</strong>
                    <button type="button" className="btn ghost sm" style={{ fontSize: 11 }} onClick={() => handleDeleteVendor(v.id)}>
                      Remove
                    </button>
                  </div>
                ))}
              </div>
            )}
          </div>
        </div>
      )}

      {/* MODAL: FLOOR PRODUCTION TASK CHECKLIST */}
      {activeTaskEnriched && (
        <div className="overlay" onMouseDown={() => setTaskModalProjectId(null)}>
          <div className="dialog" role="dialog" onMouseDown={(e) => e.stopPropagation()} style={{ maxWidth: 500, width: '94vw' }}>
            <div className="dialog-header">
              <div>
                <h3 style={{ margin: 0, fontSize: 15 }}>
                  {activeTaskEnriched.details.order_no || 'Manufacturing'} — Floor Tasks
                </h3>
                <div className="tiny muted">
                  {activeTaskEnriched.clientName} · Ht: {activeTaskEnriched.heightStr} · Bodies: {activeTaskEnriched.bodyTotal}
                </div>
              </div>
              <button type="button" className="btn ghost sm" onClick={() => setTaskModalProjectId(null)}>✕</button>
            </div>
            <div className="dialog-body" style={{ padding: '12px 18px', display: 'flex', flexDirection: 'column', gap: 8 }}>
              <div className="tiny muted">
                When all tasks are ticked, the order automatically moves to <strong>Ready</strong>.
              </div>
              {(activeTaskEnriched.details.tasks || []).map((t) => {
                const isEditingThisNote = editingTaskNoteId === t.id
                const savedNote = String(t.note || '').trim()
                return (
                  <div
                    key={t.id}
                    style={{
                      display: 'flex',
                      flexDirection: 'column',
                      gap: 6,
                      padding: '8px 10px',
                      borderRadius: 6,
                      border: `1px solid ${t.done ? '#86efac' : '#e2e8f0'}`,
                      background: t.done ? '#f0fdf4' : '#ffffff',
                      fontSize: 12.5,
                    }}
                  >
                    <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 8 }}>
                      <label style={{ display: 'flex', alignItems: 'center', gap: 8, flex: 1, cursor: 'pointer' }}>
                        <input
                          type="checkbox"
                          checked={t.done}
                          disabled={savingId === activeTaskEnriched.project.id}
                          onChange={() => handleToggleFloorTask(activeTaskEnriched.project, t.id)}
                          style={{ width: 16, height: 16 }}
                        />
                        <span style={{ fontWeight: 600, color: t.done ? '#166534' : '#0f172a', textDecoration: t.done ? 'line-through' : 'none' }}>
                          {t.title}
                        </span>
                      </label>
                      <div style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
                        {t.done && t.done_by && <span className="tiny muted">✓ {t.done_by}</span>}
                        <button
                          type="button"
                          className="btn ghost xs"
                          disabled={savingId === activeTaskEnriched.project.id}
                          onClick={() => {
                            if (isEditingThisNote) {
                              setEditingTaskNoteId(null)
                              setTaskNoteDraft('')
                            } else {
                              setEditingTaskNoteId(t.id)
                              setTaskNoteDraft(savedNote)
                            }
                          }}
                          style={{ padding: '2px 7px', fontSize: 11 }}
                        >
                          {isEditingThisNote ? 'Cancel' : savedNote ? 'Edit Note' : '+ Note'}
                        </button>
                        {isAdminOrOwner && (
                          <button
                            type="button"
                            className="btn ghost xs"
                            disabled={savingId === activeTaskEnriched.project.id}
                            title={`Delete task "${t.title}"`}
                            onClick={() => handleDeleteFloorTask(activeTaskEnriched.project, t.id, t.title)}
                            style={{ color: '#b91c1c', padding: '2px 6px' }}
                          >
                            ✕
                          </button>
                        )}
                      </div>
                    </div>
                    {savedNote && !isEditingThisNote && (
                      <div
                        style={{
                          marginLeft: 24,
                          padding: '4px 8px',
                          borderRadius: 5,
                          background: '#f8fafc',
                          border: '1px solid #e2e8f0',
                          color: '#334155',
                          fontSize: 11.5,
                          whiteSpace: 'pre-wrap',
                        }}
                      >
                        📝 {savedNote}
                      </div>
                    )}
                    {isEditingThisNote && (
                      <div style={{ marginLeft: 24, display: 'flex', gap: 6, alignItems: 'center' }}>
                        <input
                          type="text"
                          className="input sm"
                          placeholder={`Add note for ${t.title}...`}
                          value={taskNoteDraft}
                          onChange={(e) => setTaskNoteDraft(e.target.value)}
                          onKeyDown={(e) => {
                            if (e.key === 'Enter') {
                              e.preventDefault()
                              handleSaveTaskNote(activeTaskEnriched.project, t.id, taskNoteDraft)
                            }
                          }}
                          style={{ flex: 1, fontSize: 12 }}
                          autoFocus
                        />
                        <button
                          type="button"
                          className="btn primary xs"
                          disabled={savingId === activeTaskEnriched.project.id}
                          onClick={() => handleSaveTaskNote(activeTaskEnriched.project, t.id, taskNoteDraft)}
                        >
                          Save
                        </button>
                      </div>
                    )}
                  </div>
                )
              })}
              {isAdminOrOwner && (
                <div style={{ display: 'flex', flexDirection: 'column', gap: 6, marginTop: 4 }}>
                  <div className="row gap">
                    <input
                      type="text"
                      className="input sm"
                      placeholder="Add custom task..."
                      value={customTaskInput}
                      onChange={(e) => setCustomTaskInput(e.target.value)}
                      style={{ flex: 1 }}
                    />
                    <input
                      type="text"
                      className="input sm"
                      placeholder="Task note (optional)..."
                      value={customTaskNoteInput}
                      onChange={(e) => setCustomTaskNoteInput(e.target.value)}
                      style={{ flex: 1 }}
                    />
                    <button type="button" className="btn ghost sm" onClick={() => handleAddCustomTask(activeTaskEnriched.project)}>
                      + Add
                    </button>
                  </div>
                </div>
              )}
            </div>
            <div className="dialog-footer">
              <button type="button" className="btn primary sm" onClick={() => setTaskModalProjectId(null)}>Done</button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL: EDIT ORDER DETAILS */}
      {editProjectId && (
        <div className="overlay" onMouseDown={() => setEditProjectId(null)}>
          <div className="dialog" role="dialog" aria-label="Edit Order Details" onMouseDown={(e) => e.stopPropagation()} style={{ maxWidth: 540, width: '94vw', maxHeight: '90dvh' }}>
            <div className="dialog-header">
              <h3 style={{ margin: 0, fontSize: 15 }}>Edit Order Details {editDraft.order_no ? `(${editDraft.order_no})` : ''}</h3>
              <button type="button" className="btn ghost sm" onClick={() => setEditProjectId(null)}>✕</button>
            </div>
            <div className="dialog-body" style={{ padding: '12px 18px', display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: 10, overflowY: 'auto' }}>
              {(!isStaffMember && (!isOffice || !isEditTargetPending)) && (
                <label className="tiny font-bold">
                  Order No
                  <input
                    type="text"
                    className="input sm font-mono"
                    value={editDraft.order_no || ''}
                    onChange={(e) => setEditDraft((d) => ({ ...d, order_no: e.target.value }))}
                    placeholder="e.g. ORD-0001"
                    style={{ width: '100%', marginTop: 3 }}
                  />
                </label>
              )}
              {!isEditTargetPending && (
                <label className="tiny font-bold">
                  Bill No
                  <input
                    type="text"
                    className="input sm font-mono"
                    value={editDraft.bill_no || ''}
                    onChange={(e) => setEditDraft((d) => ({ ...d, bill_no: e.target.value }))}
                    placeholder="Invoice / Bill No"
                    style={{ width: '100%', marginTop: 3 }}
                  />
                </label>
              )}
              <label className="tiny font-bold">
                Order Date
                <input
                  type="date"
                  className="input sm"
                  value={editDraft.order_date || ''}
                  onChange={(e) => setEditDraft((d) => ({ ...d, order_date: e.target.value }))}
                  style={{ width: '100%', marginTop: 3 }}
                />
              </label>
              <label className="tiny font-bold">
                Assigned Person
                <select
                  className="select-input compact"
                  value={editDraft.assigned_to || ''}
                  disabled={isStaffMember}
                  onChange={(e) => setEditDraft((d) => ({ ...d, assigned_to: e.target.value }))}
                  style={{ width: '100%', marginTop: 3 }}
                >
                  <option value="">Select Staff...</option>
                  {assignablePeople.map((u) => (
                    <option key={u} value={u}>{u}</option>
                  ))}
                </select>
                {editTargetProject && (() => {
                  const sLabel = resolveSharedStaffNames(getEffectiveProjectSharedWith(editTargetProject, savedClients), members).label
                  return sLabel ? (
                    <span className="tiny" style={{ display: 'block', color: '#2563eb', fontWeight: 500, marginTop: 2 }}>
                      Shared with: {sLabel}
                    </span>
                  ) : null
                })()}
              </label>
              <label className="tiny font-bold">
                PI No (Optional)
                <input
                  type="text"
                  className="input sm"
                  value={editDraft.pi_no || ''}
                  onChange={(e) => setEditDraft((d) => ({ ...d, pi_no: e.target.value }))}
                  style={{ width: '100%', marginTop: 3 }}
                />
              </label>
              <label className="tiny font-bold">
                PO No (Optional)
                <input
                  type="text"
                  className="input sm"
                  value={editDraft.po_no || ''}
                  onChange={(e) => setEditDraft((d) => ({ ...d, po_no: e.target.value }))}
                  style={{ width: '100%', marginTop: 3 }}
                />
              </label>
              {!isEditTargetPending && (
                <>
                  {!isOffice && (
                    <label className="tiny font-bold">
                      Installation Fitter
                      <select
                        className="select-input compact"
                        value={editDraft.fitter_id || ''}
                        onChange={(e) => setEditDraft((d) => ({ ...d, fitter_id: e.target.value }))}
                        style={{ width: '100%', marginTop: 3 }}
                      >
                        <option value="">Select Fitter...</option>
                        {fitters.map((f) => (
                          <option key={f.id} value={f.id}>{f.name}</option>
                        ))}
                      </select>
                    </label>
                  )}
                  <label className="tiny font-bold">
                    Transportation
                    <select
                      className="select-input compact"
                      value={editDraft.transporter_id || ''}
                      onChange={(e) => setEditDraft((d) => ({ ...d, transporter_id: e.target.value }))}
                      style={{ width: '100%', marginTop: 3 }}
                    >
                      <option value="">Select Transporter...</option>
                      {transporters.map((t) => (
                        <option key={t.id} value={t.id}>{t.name}</option>
                      ))}
                    </select>
                  </label>
                </>
              )}
              <div style={{ gridColumn: '1 / -1', display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(150px, 1fr))', gap: 10 }}>
                <ColorComboField
                  label="Body Color"
                  value={editDraft.body_color || ''}
                  placeholder="e.g. RAL 7035 STR"
                  colorOptions={colorOptions}
                  onChange={(val) => setEditDraft((d) => ({ ...d, body_color: val }))}
                  onSaveColor={(c) => handleSaveOrderColor(c, true)}
                  onDeleteColor={(c) => handleDeleteOrderColor(c)}
                />
                <ColorComboField
                  label="Trolley Color"
                  value={editDraft.trolley_color || ''}
                  placeholder="e.g. DA Grey STR"
                  colorOptions={colorOptions}
                  onChange={(val) => setEditDraft((d) => ({ ...d, trolley_color: val }))}
                  onSaveColor={(c) => handleSaveOrderColor(c, true)}
                  onDeleteColor={(c) => handleDeleteOrderColor(c)}
                />
                <ColorComboField
                  label="Drive Color"
                  value={editDraft.drive_color || ''}
                  placeholder="e.g. Blue & Grey"
                  colorOptions={colorOptions}
                  onChange={(val) => setEditDraft((d) => ({ ...d, drive_color: val }))}
                  onSaveColor={(c) => handleSaveOrderColor(c, true)}
                  onDeleteColor={(c) => handleDeleteOrderColor(c)}
                />
              </div>
              {!isOffice && (
                <>
                  <label className="tiny font-bold">
                    Height Summary (From QTN)
                    <input
                      type="text"
                      className="input sm"
                      value={editDraft.height_display || '—'}
                      readOnly
                      disabled={!isAdminOrOwner}
                      onChange={(e) => isAdminOrOwner && setEditDraft((d) => ({ ...d, height_display: e.target.value }))}
                      style={{ width: '100%', marginTop: 3, background: !isAdminOrOwner ? '#f8fafc' : undefined }}
                    />
                  </label>
                  <label className="tiny font-bold">
                    Body Total (From QTN)
                    <input
                      type="text"
                      className="input sm font-mono"
                      value={String(editDraft.body_total ?? 0)}
                      readOnly
                      disabled
                      style={{ width: '100%', marginTop: 3, background: '#f8fafc' }}
                    />
                  </label>
                  <label className="tiny font-bold" style={{ gridColumn: '1 / -1' }}>
                    Special Notes
                    <textarea
                      rows={2}
                      className="input sm"
                      value={editDraft.special_notes || ''}
                      onChange={(e) => setEditDraft((d) => ({ ...d, special_notes: e.target.value }))}
                      style={{ width: '100%', marginTop: 3 }}
                    />
                  </label>
                </>
              )}
              <label className="tiny font-bold">
                Reminder Date
                <input
                  type="datetime-local"
                  className="input sm"
                  value={editReminderCleared ? '' : editReminderDate}
                  onChange={(e) => {
                    setEditReminderCleared(false)
                    setEditReminderDate(e.target.value)
                  }}
                  style={{ width: '100%', marginTop: 3 }}
                />
              </label>
              <label className="tiny font-bold">
                Reminder Note
                <input
                  type="text"
                  className="input sm"
                  value={editReminderCleared ? '' : editReminderNote}
                  onChange={(e) => {
                    setEditReminderCleared(false)
                    setEditReminderNote(e.target.value)
                  }}
                  style={{ width: '100%', marginTop: 3 }}
                />
              </label>
            </div>
            <div className="dialog-footer">
              <button type="button" className="btn ghost sm" onClick={() => setEditProjectId(null)}>Cancel</button>
              <button
                type="button"
                className={`btn primary sm ${justSavedEdit ? 'btn-save-confirmed' : ''}`}
                disabled={Boolean(savingId)}
                title={savingId ? 'Saving order changes…' : 'Save updated order details'}
                onClick={handleSaveEditModal}
              >
                {justSavedEdit ? '✓ Saved!' : 'Save'}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL: DISPATCH ORDER */}
      {dispatchTargetEnriched && (
        <div className="overlay" onMouseDown={() => setDispatchProjectId(null)}>
          <div className="dialog" role="dialog" onMouseDown={(e) => e.stopPropagation()} style={{ maxWidth: 460, width: '94vw' }}>
            <div className="dialog-header">
              <div>
                <h3 style={{ margin: 0, fontSize: 15 }}>Dispatch Order {dispatchTargetEnriched.details.order_no || ''}</h3>
                <div className="tiny muted">
                  {dispatchTargetEnriched.clientName} · {inr(dispatchTargetEnriched.financials.totalAmount)}
                </div>
              </div>
              <button type="button" className="btn ghost sm" onClick={() => setDispatchProjectId(null)}>✕</button>
            </div>
            <div className="dialog-body" style={{ padding: '12px 18px', display: 'flex', flexDirection: 'column', gap: 10 }}>
              <label className="tiny font-bold">
                Bill No {dispatchTargetEnriched.isNoGst ? '(Optional)' : '(Required *)'}
                <input
                  type="text"
                  className="input sm"
                  placeholder={dispatchTargetEnriched.isNoGst ? 'Optional Bill / Reference No' : 'Enter Invoice / Bill No'}
                  value={dispatchBillNo}
                  onChange={(e) => setDispatchBillNo(e.target.value)}
                  style={{ width: '100%', marginTop: 3 }}
                />
              </label>
              {!isOffice && (
                <div>
                  <div className="row between" style={{ marginBottom: 3 }}>
                    <span className="tiny font-bold">Installation Fitter</span>
                    <button type="button" className="btn ghost xs" onClick={() => setQuickVendorModal({ kind: 'fitter' })}>
                      + Add Fitter
                    </button>
                  </div>
                  <select
                    className="select-input compact"
                    value={dispatchFitterId}
                    onChange={(e) => setDispatchFitterId(e.target.value)}
                    style={{ width: '100%' }}
                  >
                    <option value="">Select Installation Fitter...</option>
                    {fitters.map((f) => <option key={f.id} value={f.id}>{f.name}</option>)}
                  </select>
                </div>
              )}
              <div>
                <div className="row between" style={{ marginBottom: 3 }}>
                  <span className="tiny font-bold">Transportation</span>
                  <button type="button" className="btn ghost xs" onClick={() => setQuickVendorModal({ kind: 'transporter' })}>
                    + Add Transporter
                  </button>
                </div>
                <select
                  className="select-input compact"
                  value={dispatchTransporterId}
                  onChange={(e) => setDispatchTransporterId(e.target.value)}
                  style={{ width: '100%' }}
                >
                  <option value="">Select Transportation...</option>
                  {transporters.map((t) => <option key={t.id} value={t.id}>{t.name}</option>)}
                </select>
              </div>
              {!isOffice && (
                <label className="tiny font-bold">
                  Special Notes
                  <textarea
                    rows={2}
                    className="input sm"
                    value={dispatchNotes}
                    onChange={(e) => setDispatchNotes(e.target.value)}
                    style={{ width: '100%', marginTop: 3 }}
                  />
                </label>
              )}
            </div>
            <div className="dialog-footer">
              <button type="button" className="btn ghost sm" onClick={() => setDispatchProjectId(null)}>Cancel</button>
              <button type="button" className="btn primary sm" onClick={handleConfirmDispatch}>Confirm Dispatch</button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL: QUICK ADD FITTER / TRANSPORTER */}
      {quickVendorModal && (!isOffice || quickVendorModal.kind !== 'fitter') && (
        <div className="overlay" onMouseDown={() => setQuickVendorModal(null)}>
          <div className="dialog" role="dialog" onMouseDown={(e) => e.stopPropagation()} style={{ maxWidth: 360, width: '92vw' }}>
            <div className="dialog-header">
              <h3 style={{ margin: 0, fontSize: 15 }}>
                Add {quickVendorModal.kind === 'fitter' ? 'Installation Fitter' : 'Transporter'}
              </h3>
              <button type="button" className="btn ghost sm" onClick={() => setQuickVendorModal(null)}>✕</button>
            </div>
            <div className="dialog-body" style={{ padding: '12px 18px', display: 'flex', flexDirection: 'column', gap: 8 }}>
              <input
                type="text"
                className="input sm"
                placeholder="Name *"
                value={vendorNameInput}
                onChange={(e) => setVendorNameInput(e.target.value)}
                autoFocus
              />
              <input
                type="text"
                className="input sm"
                placeholder="Phone (Optional)"
                value={vendorPhoneInput}
                onChange={(e) => setVendorPhoneInput(e.target.value)}
              />
            </div>
            <div className="dialog-footer">
              <button type="button" className="btn ghost sm" onClick={() => setQuickVendorModal(null)}>Cancel</button>
              <button type="button" className="btn primary sm" onClick={handleQuickAddVendor}>Save</button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL: PICK QUOTATION TO MOVE TO PENDING ORDER */}
      {showMoveQuoteModal && (
        <div className="overlay" onMouseDown={() => setShowMoveQuoteModal(false)}>
          <div className="dialog" role="dialog" onMouseDown={(e) => e.stopPropagation()} style={{ maxWidth: 560, width: '94vw' }}>
            <div className="dialog-header">
              <h3 style={{ margin: 0, fontSize: 15 }}>Move Quotation to Pending Order</h3>
              <button type="button" className="btn ghost sm" onClick={() => setShowMoveQuoteModal(false)}>✕</button>
            </div>
            <div className="dialog-body" style={{ padding: '12px 18px' }}>
              <input
                type="search"
                className="input sm"
                placeholder="Search quoted / negotiating deals..."
                value={quoteSearch}
                onChange={(e) => setQuoteSearch(e.target.value)}
                style={{ width: '100%', marginBottom: 10 }}
              />
              <div style={{ maxHeight: 320, overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: 6 }}>
                {openQuotedDeals.length === 0 ? (
                  <p className="tiny muted">No open Quoted or Negotiating projects found.</p>
                ) : (
                  openQuotedDeals.map((q) => (
                    <div
                      key={q.id}
                      className="row between"
                      style={{ padding: '8px 10px', border: '1px solid #e2e8f0', borderRadius: 6, fontSize: 12 }}
                    >
                      <div>
                        <strong>{q.name}</strong>
                        <div className="tiny muted">
                          {resolveClientName(q)} · {inr(resolveQuotationAmounts(q).withGst)}
                        </div>
                      </div>
                      <button
                        type="button"
                        className="btn primary sm"
                        onClick={() => {
                          setShowMoveQuoteModal(false)
                          setPendingPopupProject(q)
                        }}
                      >
                        Select →
                      </button>
                    </div>
                  ))
                )}
              </div>
            </div>
          </div>
        </div>
      )}

      {/* MODAL: RECORD PAYMENT / MINUS AMOUNT */}
      {paymentTargetEnriched && (
        <div className="overlay" onMouseDown={() => setPaymentModalProjectId(null)}>
          <div className="dialog" role="dialog" onMouseDown={(e) => e.stopPropagation()} style={{ maxWidth: 480, width: '94vw' }}>
            <div className="dialog-header">
              <div>
                <h3 style={{ margin: 0, fontSize: 15 }}>
                  Payment &amp; Balance — {paymentTargetEnriched.details.order_no || paymentTargetEnriched.qtnNo}
                </h3>
                <div className="tiny muted">{paymentTargetEnriched.clientName}</div>
              </div>
              <button type="button" className="btn ghost sm" onClick={() => setPaymentModalProjectId(null)}>✕</button>
            </div>
            <div className="dialog-body" style={{ padding: '12px 18px', display: 'flex', flexDirection: 'column', gap: 12 }}>
              <div
                style={{
                  display: 'grid',
                  gridTemplateColumns: 'repeat(3, minmax(0, 1fr))',
                  gap: 8,
                  padding: '9px 12px',
                  borderRadius: 6,
                  background: '#f8fafc',
                  border: '1px solid #e2e8f0',
                  fontSize: 12,
                }}
              >
                <div>
                  <div className="tiny muted">Order Total</div>
                  <strong className="font-mono">{inr(paymentTargetEnriched.financials.totalAmount)}</strong>
                </div>
                <div>
                  <div className="tiny muted">Paid / Net Adjusted</div>
                  <strong
                    className="font-mono"
                    style={{ color: paymentTargetEnriched.financials.paidAmount >= 0 ? '#15803d' : '#b45309' }}
                  >
                    {paymentTargetEnriched.financials.paidAmount >= 0
                      ? `−${inr(paymentTargetEnriched.financials.paidAmount)}`
                      : `+${inr(Math.abs(paymentTargetEnriched.financials.paidAmount))}`}
                  </strong>
                </div>
                <div style={{ textAlign: 'right' }}>
                  <div className="tiny muted">Balance Due</div>
                  <strong className="font-mono" style={{ color: '#0f172a' }}>
                    {inr(paymentTargetEnriched.financials.balanceAmount)}
                  </strong>
                  {renderPowderCost(paymentTargetEnriched.project)}
                </div>
              </div>

              <form onSubmit={handleAddOrderPayment} style={{ display: 'flex', flexDirection: 'column', gap: 8 }}>
                <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 8 }}>
                  <label className="tiny font-bold">
                    Amount (+ Minus / − Add Back / Blank)
                    <input
                      type="number"
                      step="1"
                      className="input sm font-mono"
                      placeholder="e.g. 50000, -200, or blank"
                      value={payAmountInput}
                      onChange={(e) => setPayAmountInput(e.target.value)}
                      autoFocus
                      style={{ width: '100%', marginTop: 3 }}
                    />
                  </label>
                  <label className="tiny font-bold">
                    Date
                    <input
                      type="date"
                      className="input sm"
                      value={payDateInput}
                      onChange={(e) => setPayDateInput(e.target.value)}
                      style={{ width: '100%', marginTop: 3 }}
                    />
                  </label>
                </div>
                <div className="row gap">
                  <input
                    type="text"
                    className="input sm"
                    placeholder="Note (e.g. Advance, Cheque, Adjustment, or Note only)..."
                    value={payNoteInput}
                    onChange={(e) => setPayNoteInput(e.target.value)}
                    style={{ flex: 1 }}
                  />
                  <button
                    type="submit"
                    className="btn primary sm"
                    disabled={savingId === paymentTargetEnriched.project.id}
                  >
                    {Number(payAmountInput) < 0
                      ? '+ Add Adjustment'
                      : !payAmountInput.trim() || Number(payAmountInput) === 0
                        ? 'Save Note'
                        : '− Minus Amount'}
                  </button>
                </div>
              </form>

              <div>
                <div className="tiny font-bold muted" style={{ marginBottom: 4 }}>
                  Payment &amp; Notes History ({(paymentTargetEnriched.details.payments || []).length})
                </div>
                {(paymentTargetEnriched.details.payments || []).length === 0 ? (
                  <div className="tiny muted" style={{ padding: '8px 10px', borderRadius: 6, background: '#f8fafc', border: '1px solid #f1f5f9' }}>
                    No payments or notes recorded yet.
                  </div>
                ) : (
                  <div style={{ maxHeight: 170, overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: 4 }}>
                    {[...(paymentTargetEnriched.details.payments || [])].reverse().map((pm) => (
                      <div
                        key={pm.id}
                        className="row between"
                        style={{
                          padding: '6px 10px',
                          borderRadius: 6,
                          border: '1px solid #f1f5f9',
                          background: '#ffffff',
                          fontSize: 12,
                        }}
                      >
                        <div>
                          {pm.amount > 0 ? (
                            <strong className="font-mono" style={{ color: '#15803d' }}>−{inr(pm.amount)}</strong>
                          ) : pm.amount < 0 ? (
                            <strong className="font-mono" style={{ color: '#b45309' }}>+{inr(Math.abs(pm.amount))}</strong>
                          ) : (
                            <span className="chip sm" style={{ background: '#f1f5f9', color: '#475569', fontSize: 10.5, padding: '1px 6px' }}>Note</span>
                          )}
                          {pm.note && <span style={{ color: '#334155', marginLeft: 6 }}>{pm.note}</span>}
                          <div className="tiny muted">
                            {pm.date}{pm.recorded_by ? ` · ${pm.recorded_by}` : ''}
                          </div>
                        </div>
                        <button
                          type="button"
                          className="btn ghost xs"
                          onClick={() => handleDeleteOrderPayment(paymentTargetEnriched.project, pm.id)}
                          title="Remove payment entry"
                        >
                          ✕
                        </button>
                      </div>
                    ))}
                  </div>
                )}
              </div>
            </div>
            <div className="dialog-footer">
              <button type="button" className="btn primary sm" onClick={() => setPaymentModalProjectId(null)}>
                Done
              </button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL: HOLD OR CANCEL MANUFACTURING ORDER (ADMIN ONLY) */}
      {holdCancelModal && (
        <div className="overlay" onMouseDown={() => setHoldCancelModal(null)}>
          <div className="dialog" role="dialog" onMouseDown={(e) => e.stopPropagation()} style={{ maxWidth: 420, width: '94vw' }}>
            <div className="dialog-header">
              <div>
                <h3 style={{ margin: 0, fontSize: 15 }}>
                  {holdCancelModal.action === 'hold' ? 'Put Order On Hold' : 'Cancel Order'}
                </h3>
                <div className="tiny muted">
                  {holdCancelModal.project.summary?.order_details?.order_no || holdCancelModal.project.name}
                  {!isFloorOperator ? ` · ${resolveClientName(holdCancelModal.project)}` : ''}
                </div>
              </div>
              <button type="button" className="btn ghost sm" onClick={() => setHoldCancelModal(null)}>✕</button>
            </div>
            <form onSubmit={handleConfirmHoldOrCancel}>
              <div className="dialog-body" style={{ padding: '12px 18px', display: 'flex', flexDirection: 'column', gap: 10 }}>
                <p className="tiny muted" style={{ margin: 0 }}>
                  {holdCancelModal.action === 'hold'
                    ? 'Pauses manufacturing on this order. You can resume it anytime from the On Hold filter.'
                    : 'Marks this manufacturing order as Cancelled and excludes it from active production.'}
                </p>
                <label className="tiny font-bold">
                  {holdCancelModal.action === 'hold' ? 'Hold Reason (Optional)' : 'Cancellation Reason (Optional)'}
                  <textarea
                    rows={2}
                    className="input sm"
                    placeholder={holdCancelModal.action === 'hold' ? 'e.g. Awaiting client drawing confirmation / advance payment' : 'e.g. Client cancelled order'}
                    value={holdCancelModal.reason}
                    onChange={(e) => setHoldCancelModal((prev) => (prev ? { ...prev, reason: e.target.value } : null))}
                    style={{ width: '100%', marginTop: 4 }}
                  />
                </label>
              </div>
              <div className="dialog-footer">
                <button type="button" className="btn ghost sm" onClick={() => setHoldCancelModal(null)}>
                  Back
                </button>
                <button
                  type="submit"
                  className={`btn sm ${holdCancelModal.action === 'cancel' ? 'danger' : 'primary'}`}
                  disabled={savingId === holdCancelModal.project.id}
                >
                  {holdCancelModal.action === 'hold' ? 'Confirm Hold' : 'Confirm Cancel'}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* MODAL: ORDER CHANGE HISTORY (SHOWS WHO MADE WHICH CHANGE) */}
      {historyTargetEnriched && (
        <div className="overlay" onMouseDown={() => setHistoryModalProjectId(null)}>
          <div className="dialog" role="dialog" onMouseDown={(e) => e.stopPropagation()} style={{ maxWidth: 480, width: '94vw' }}>
            <div className="dialog-header">
              <div>
                <h3 style={{ margin: 0, fontSize: 15 }}>
                  Order Change History — {historyTargetEnriched.details.order_no || historyTargetEnriched.qtnNo}
                </h3>
                {!isFloorOperator && (
                  <div className="tiny muted">{historyTargetEnriched.clientName}</div>
                )}
              </div>
              <button type="button" className="btn ghost sm" onClick={() => setHistoryModalProjectId(null)}>✕</button>
            </div>
            <div className="dialog-body" style={{ padding: '12px 18px', maxHeight: 340, overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: 6 }}>
              {(!historyTargetEnriched.details.change_history || historyTargetEnriched.details.change_history.length === 0) ? (
                <div style={{ padding: '10px 12px', borderRadius: 6, background: '#f8fafc', border: '1px solid #e2e8f0', fontSize: 12 }}>
                  <div>
                    Last updated by <strong>@{historyTargetEnriched.details.last_updated_by || historyTargetEnriched.project.updated_by || 'team'}</strong>
                  </div>
                  {(historyTargetEnriched.details.last_updated_at || historyTargetEnriched.project.updated_at) && (
                    <div className="tiny muted" style={{ marginTop: 2 }}>
                      {timeAgo(historyTargetEnriched.details.last_updated_at || historyTargetEnriched.project.updated_at)}
                    </div>
                  )}
                </div>
              ) : (
                historyTargetEnriched.details.change_history.map((ch, idx) => (
                  <div
                    key={`${ch.at}_${idx}`}
                    style={{
                      padding: '8px 10px',
                      borderRadius: 6,
                      border: '1px solid #f1f5f9',
                      background: idx === 0 ? '#f8fafc' : '#ffffff',
                      fontSize: 12,
                    }}
                  >
                    <div className="row between" style={{ gap: 8 }}>
                      <strong style={{ color: '#0f172a' }}>@{ch.by}</strong>
                      <span className="tiny muted">{ch.at ? timeAgo(ch.at) : ''}</span>
                    </div>
                    <div style={{ color: '#334155', marginTop: 2 }}>{ch.note || 'Updated order'}</div>
                  </div>
                ))
              )}
            </div>
            <div className="dialog-footer">
              <button type="button" className="btn primary sm" onClick={() => setHistoryModalProjectId(null)}>Close</button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL: MARK DISPATCHED ORDER AS COMPLETED */}
      {completeTargetEnriched && (
        <div className="overlay" onMouseDown={() => setCompleteModalProjectId(null)}>
          <div className="dialog" role="dialog" aria-label="Mark Order Completed" onMouseDown={(e) => e.stopPropagation()} style={{ maxWidth: 460, width: '94vw' }}>
            <div className="dialog-header">
              <div>
                <h3 style={{ margin: 0, fontSize: 15 }}>
                  Mark Order Completed — {completeTargetEnriched.details.order_no || completeTargetEnriched.qtnNo}
                </h3>
                <div className="tiny muted">
                  {completeTargetEnriched.clientName}
                  {completeTargetEnriched.details.bill_no ? ` · Bill ${completeTargetEnriched.details.bill_no}` : ''}
                </div>
              </div>
              <button type="button" className="btn ghost sm" onClick={() => setCompleteModalProjectId(null)}>✕</button>
            </div>
            <form onSubmit={handleConfirmCompleteOrder}>
              <div className="dialog-body" style={{ padding: '12px 18px', display: 'flex', flexDirection: 'column', gap: 10 }}>
                <div
                  style={{
                    padding: '10px 12px',
                    borderRadius: 6,
                    background: completeTargetEnriched.financials.balanceAmount <= 0 ? '#ecfdf5' : '#fffbeb',
                    border: `1px solid ${completeTargetEnriched.financials.balanceAmount <= 0 ? '#a7f3d0' : '#fde68a'}`,
                    fontSize: 12,
                  }}
                >
                  <div className="row between" style={{ marginBottom: 4 }}>
                    <span className="muted">Order Total: <strong className="font-mono">{inr(completeTargetEnriched.financials.totalAmount)}</strong></span>
                    <span className="muted">Paid: <strong className="font-mono">{inr(completeTargetEnriched.financials.paidAmount)}</strong></span>
                  </div>
                  {completeTargetEnriched.financials.balanceAmount <= 0 ? (
                    <div style={{ fontWeight: 700, color: '#065f46' }}>
                      ✓ Full payment settled — ready to move to Completed.
                    </div>
                  ) : (
                    <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 8, flexWrap: 'wrap' }}>
                      <span style={{ fontWeight: 700, color: '#92400e' }}>
                        ⚠ Balance remaining: {inr(completeTargetEnriched.financials.balanceAmount)}
                      </span>
                      <button
                        type="button"
                        className="btn ghost xs"
                        onClick={() => {
                          const pid = completeTargetEnriched.project.id
                          setCompleteModalProjectId(null)
                          openPaymentModal(pid)
                        }}
                      >
                        Record Payment
                      </button>
                    </div>
                  )}
                </div>

                <label className="tiny font-bold">
                  Completion / Settlement Note (Optional)
                  <textarea
                    rows={2}
                    className="input sm"
                    placeholder="e.g. Final payment received, fitting & handover completed"
                    value={completionNoteInput}
                    onChange={(e) => setCompletionNoteInput(e.target.value)}
                    style={{ width: '100%', marginTop: 4 }}
                  />
                </label>
              </div>
              <div className="dialog-footer">
                <button type="button" className="btn ghost sm" onClick={() => setCompleteModalProjectId(null)}>Cancel</button>
                <button
                  type="submit"
                  className="btn primary sm"
                  style={{ background: '#059669', borderColor: '#059669' }}
                  disabled={savingId === completeTargetEnriched.project.id}
                >
                  {savingId === completeTargetEnriched.project.id ? 'Saving…' : 'Mark Completed ✓'}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* POPUP FORM: FILL PENDING ORDER FIELDS RIGHT WHEN MOVING TO PENDING ORDER */}
      <PendingOrderModal
        open={Boolean(pendingPopupProject)}
        project={pendingPopupProject}
        org={org}
        token={session.token}
        actorUsername={session.username}
        wb={wb}
        vendors={vendors}
        nextOrderNoPreview={nextOrderNoPreview}
        saving={savingId === pendingPopupProject?.id}
        onVendorAdded={(created) =>
          setVendors((prev) => [...prev.filter((v) => v.id !== created.id), created])
        }
        onVendorDeleted={(deletedId) =>
          setVendors((prev) => prev.filter((v) => v.id !== deletedId))
        }
        onCancel={() => setPendingPopupProject(null)}
        onConfirm={handleConfirmMoveToPendingOrder}
      />

      {/* POPUP FORM: FILL / VERIFY MANUFACTURING START FIELDS RIGHT WHEN CLICKING START MFG */}
      <ManufacturingStartModal
        open={Boolean(mfgStartPopupProject)}
        project={mfgStartPopupProject}
        org={org}
        token={session.token}
        actorUsername={session.username}
        wb={wb}
        members={members}
        vendors={vendors}
        nextOrderNoPreview={nextOrderNoPreview}
        saving={savingId === mfgStartPopupProject?.id}
        onVendorAdded={(created) =>
          setVendors((prev) => [...prev.filter((v) => v.id !== created.id), created])
        }
        onVendorDeleted={(deletedId) =>
          setVendors((prev) => prev.filter((v) => v.id !== deletedId))
        }
        onCancel={() => setMfgStartPopupProject(null)}
        onConfirm={handleConfirmStartManufacturing}
      />

      {/* IN-APP SHEARING SIZE & HARDWARE LIST VIEWER (FLOOR OPERATOR / ADMIN / STAFF) */}
      <ShearingHardwareViewerModal
        data={shearingViewData}
        onClose={() => setShearingViewData(null)}
      />
    </div>
  )
}
