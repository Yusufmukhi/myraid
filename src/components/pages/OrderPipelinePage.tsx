import React, { useCallback, useEffect, useMemo, useState } from 'react'
import {
  api,
  Member,
  OrderVendor,
  OrderVendorKind,
  Org,
  Project,
  ProjectStatus,
  Session,
} from '../../lib/api'
import { Workbook } from '../../lib/engine'
import { inr, resolveQuotationAmounts, timeAgo } from '../../lib/format'
import {
  addCustomFloorTask,
  applyFloorTaskToggle,
  computeHeightSummary,
  computeOrderBodyTotal,
  getFloorTaskProgress,
  getOrderStageColors,
  getOrderStageLabel,
  isSpecialDiscountProject,
  normalizeOrderDetails,
  OrderDetails,
  validateDispatchOrder,
} from '../../lib/orderWorkflow'
import { Spinner, useUI } from '../ui'

interface Props {
  session: Session
  org: Org
  wb?: Workbook | null
  onOpenProject: (projectId: string) => void
  onProjectsChanged?: () => void
}

type OrderSubTab = 'pending' | 'manufacturing' | 'dispatched' | 'vendors'

const COLOR_PRESETS = [
  'RAL 7032 STR (Pebble Grey)',
  'RAL 7035 STR (Light Grey)',
  'DA Grey STR',
  'Off White STR',
  'Siemens Grey',
  'Blue & Grey',
]

export function OrderPipelinePage({
  session,
  org,
  wb,
  onOpenProject,
  onProjectsChanged,
}: Props) {
  const { toast } = useUI()
  const isAdminOrOwner = org.role === 'owner' || org.role === 'admin'

  const [subTab, setSubTab] = useState<OrderSubTab>('pending')
  const [projects, setProjects] = useState<Project[]>([])
  const [members, setMembers] = useState<Member[]>([])
  const [vendors, setVendors] = useState<OrderVendor[]>([])
  const [loading, setLoading] = useState(true)
  const [savingId, setSavingId] = useState<string | null>(null)
  const [search, setSearch] = useState('')

  // Modals
  const [taskModalProjectId, setTaskModalProjectId] = useState<string | null>(null)
  const [customTaskInput, setCustomTaskInput] = useState('')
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

  // Quick Add Vendor (Fitter / Transporter)
  const [quickVendorModal, setQuickVendorModal] = useState<{ kind: OrderVendorKind } | null>(null)
  const [vendorNameInput, setVendorNameInput] = useState('')
  const [vendorPhoneInput, setVendorPhoneInput] = useState('')
  const [vendorTabName, setVendorTabName] = useState('')
  const [vendorTabPhone, setVendorTabPhone] = useState('')
  const [vendorTabKind, setVendorTabKind] = useState<OrderVendorKind>('fitter')

  const loadAll = useCallback(async () => {
    if (!isAdminOrOwner) {
      setLoading(false)
      return
    }
    setLoading(true)
    try {
      const [projList, memberList, vendorList] = await Promise.all([
        api.projectList(session.token, org.id),
        api.orgMembers(session.token, org.id).catch(() => [] as Member[]),
        api.orderVendorList(session.token, org.id).catch(() => [] as OrderVendor[]),
      ])
      setProjects(Array.isArray(projList) ? projList : [])
      setMembers(Array.isArray(memberList) ? memberList : [])
      setVendors(Array.isArray(vendorList) ? vendorList : [])
    } catch (e: any) {
      toast(e?.message || 'Failed to load orders', 'err')
    } finally {
      setLoading(false)
    }
  }, [isAdminOrOwner, session.token, org.id, toast])

  useEffect(() => {
    loadAll()
  }, [loadAll])

  const fitters = useMemo(
    () => vendors.filter((v) => v.kind === 'fitter'),
    [vendors],
  )
  const transporters = useMemo(
    () => vendors.filter((v) => v.kind === 'transporter'),
    [vendors],
  )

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
    }
    return Array.from(names).sort()
  }, [members, projects])

  const resolveClientName = (p: Project): string => {
    return (
      p.summary?.client_info?.buyer_name ||
      p.summary?.client_name ||
      '—'
    )
  }

  const resolveQtnNo = (p: Project): string => {
    return p.summary?.client_info?.qtn_no || p.name || '—'
  }

  const getEnrichedOrder = useCallback(
    (p: Project) => {
      const details = normalizeOrderDetails(p, wb)
      const amounts = resolveQuotationAmounts(p)
      const isNoGst = isSpecialDiscountProject(p)
      const heightStr = details.height_display || computeHeightSummary(p, wb)
      const bodyTotal = details.body_total || computeOrderBodyTotal(p)
      return {
        project: p,
        details,
        amounts,
        isNoGst,
        heightStr,
        bodyTotal,
        clientName: resolveClientName(p),
        qtnNo: resolveQtnNo(p),
        progress: getFloorTaskProgress(details),
      }
    },
    [wb],
  )

  const pendingOrders = useMemo(() => {
    const q = search.trim().toLowerCase()
    return projects
      .filter((p) => {
        if (p.is_archived) return false
        const st = String(p.status || '').toLowerCase()
        if (st !== 'pending_order' && st !== 'won' && st !== 'approved') return false
        if (!q) return true
        const hay = `${p.name} ${resolveClientName(p)} ${resolveQtnNo(p)} ${p.summary?.order_details?.pi_no || ''} ${p.summary?.order_details?.po_no || ''} ${p.summary?.order_details?.color || ''}`.toLowerCase()
        return hay.includes(q)
      })
      .map(getEnrichedOrder)
  }, [projects, search, getEnrichedOrder])

  const manufacturingOrders = useMemo(() => {
    const q = search.trim().toLowerCase()
    return projects
      .filter((p) => {
        if (p.is_archived) return false
        const st = String(p.status || '').toLowerCase()
        if (st !== 'manufacturing' && st !== 'ready') return false
        if (!q) return true
        const od = p.summary?.order_details || {}
        const hay = `${od.order_no || ''} ${p.name} ${resolveClientName(p)} ${resolveQtnNo(p)} ${od.pi_no || ''} ${od.po_no || ''} ${od.fitter_name || ''} ${od.transporter_name || ''}`.toLowerCase()
        return hay.includes(q)
      })
      .map(getEnrichedOrder)
  }, [projects, search, getEnrichedOrder])

  const dispatchedOrders = useMemo(() => {
    const q = search.trim().toLowerCase()
    return projects
      .filter((p) => {
        if (p.is_archived) return false
        const st = String(p.status || '').toLowerCase()
        if (st !== 'dispatched') return false
        if (!q) return true
        const od = p.summary?.order_details || {}
        const hay = `${od.order_no || ''} ${od.bill_no || ''} ${p.name} ${resolveClientName(p)} ${resolveQtnNo(p)} ${od.fitter_name || ''} ${od.transporter_name || ''}`.toLowerCase()
        return hay.includes(q)
      })
      .map(getEnrichedOrder)
  }, [projects, search, getEnrichedOrder])

  const openQuotedDeals = useMemo(() => {
    const q = quoteSearch.trim().toLowerCase()
    return projects.filter((p) => {
      if (p.is_archived) return false
      const st = String(p.status || '').toLowerCase()
      if (st !== 'quoted' && st !== 'negotiating' && st !== 'draft') return false
      if (!q) return true
      return `${p.name} ${resolveClientName(p)} ${resolveQtnNo(p)}`.toLowerCase().includes(q)
    })
  }, [projects, quoteSearch])

  const kpiStats = useMemo(() => {
    const sumVal = (arr: ReturnType<typeof getEnrichedOrder>[]) =>
      arr.reduce((acc, item) => acc + (item.amounts.withGst || 0), 0)
    const mfgOnly = manufacturingOrders.filter((o) => String(o.project.status) === 'manufacturing')
    const readyOnly = manufacturingOrders.filter((o) => String(o.project.status) === 'ready')
    return {
      pendingCount: pendingOrders.length,
      pendingVal: sumVal(pendingOrders),
      mfgCount: mfgOnly.length,
      mfgVal: sumVal(mfgOnly),
      readyCount: readyOnly.length,
      readyVal: sumVal(readyOnly),
      dispatchedCount: dispatchedOrders.length,
      dispatchedVal: sumVal(dispatchedOrders),
    }
  }, [pendingOrders, manufacturingOrders, dispatchedOrders])

  const persistOrderProject = async (
    proj: Project,
    nextStatus: ProjectStatus,
    nextDetails: OrderDetails,
    note: string,
    extraSummaryPatch?: Record<string, any>,
  ) => {
    setSavingId(proj.id)
    try {
      const nextSummary = {
        ...(proj.summary || {}),
        ...(extraSummaryPatch || {}),
        order_details: {
          ...nextDetails,
          without_bill: isSpecialDiscountProject(proj),
        },
      }
      await api.projectUpdate(
        session.token,
        proj.id,
        proj.name,
        nextStatus,
        proj.inputs || {},
        proj.formula_overrides || {},
        proj.total,
        nextSummary,
        note,
      )
      setProjects((prev) =>
        prev.map((item) =>
          item.id === proj.id
            ? {
                ...item,
                status: nextStatus,
                summary: nextSummary,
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

  const handleMoveToPendingOrder = async (proj: Project) => {
    const details = normalizeOrderDetails(proj, wb)
    if (!details.pending_at) details.pending_at = new Date().toISOString()
    if (!details.order_date) details.order_date = new Date().toISOString().slice(0, 10)
    await persistOrderProject(
      proj,
      'pending_order',
      details,
      `Moved quotation to Pending Order`,
    )
    toast(`${proj.name} moved to Pending Orders`)
    setShowMoveQuoteModal(false)
  }

  const handleStartManufacturing = async (proj: Project) => {
    setSavingId(proj.id)
    try {
      const details = normalizeOrderDetails(proj, wb)
      if (!details.order_no) {
        details.order_no = await api.orderAssignNextNumber(session.token, org.id)
      }
      if (!details.manufacturing_started_at) {
        details.manufacturing_started_at = new Date().toISOString()
      }
      await persistOrderProject(
        proj,
        'manufacturing',
        details,
        `Manufacturing started (${details.order_no})`,
      )
      toast(`Started Manufacturing: ${details.order_no}`)
    } catch (e: any) {
      toast(e?.message || 'Could not start manufacturing', 'err')
    } finally {
      setSavingId(null)
    }
  }

  const handleToggleFloorTask = async (proj: Project, taskId: string) => {
    const currentDetails = normalizeOrderDetails(proj, wb)
    const { order_details, nextStatus, allDone } = applyFloorTaskToggle(
      currentDetails,
      taskId,
      session.username,
    )
    await persistOrderProject(
      proj,
      nextStatus,
      order_details,
      allDone
        ? `All floor tasks completed — ${order_details.order_no || proj.name} marked READY`
        : `Updated floor task checklist (${order_details.order_no || proj.name})`,
    )
    if (allDone) {
      toast(`All floor tasks completed — Order marked READY!`)
    }
  }

  const handleAddCustomTask = async (proj: Project) => {
    const title = customTaskInput.trim()
    if (!title) return
    const currentDetails = normalizeOrderDetails(proj, wb)
    const updated = addCustomFloorTask(currentDetails, title)
    await persistOrderProject(
      proj,
      'manufacturing',
      updated,
      `Added custom manufacturing task: ${title}`,
    )
    setCustomTaskInput('')
    toast(`Task "${title}" added`)
  }

  const openEditModal = (proj: Project) => {
    const od = normalizeOrderDetails(proj, wb)
    setEditProjectId(proj.id)
    setEditDraft({ ...od })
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
    const nextReminder = editReminderCleared
      ? null
      : editReminderDate
        ? { date: editReminderDate, note: editReminderNote.trim(), dismissed: false }
        : proj.summary?.reminder
    await persistOrderProject(
      proj,
      proj.status,
      editDraft,
      `Updated order details (${editDraft.order_no || proj.name})`,
      { reminder: nextReminder },
    )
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
      fitter_id: dispatchFitterId || '',
      fitter_name: matchedFitter?.name || od.fitter_name || '',
      transporter_id: dispatchTransporterId || '',
      transporter_name: matchedTrans?.name || od.transporter_name || '',
      special_notes: dispatchNotes.trim(),
      dispatched_at: new Date().toISOString(),
    }
    await persistOrderProject(
      proj,
      'dispatched',
      updated,
      updated.bill_no
        ? `Order dispatched (Bill No: ${updated.bill_no})`
        : 'Order dispatched (Without Bill / Special Discount)',
    )
    setDispatchProjectId(null)
    toast(
      updated.bill_no
        ? `Dispatched ${updated.order_no || proj.name} · Bill #${updated.bill_no}`
        : `Dispatched ${updated.order_no || proj.name} (Without Bill)`,
    )
  }

  const handleInlineVendorChange = async (
    proj: Project,
    kind: OrderVendorKind,
    vendorId: string,
  ) => {
    const od = normalizeOrderDetails(proj, wb)
    const matched = vendors.find((v) => v.id === vendorId)
    const updated: OrderDetails =
      kind === 'fitter'
        ? { ...od, fitter_id: vendorId, fitter_name: matched?.name || '' }
        : { ...od, transporter_id: vendorId, transporter_name: matched?.name || '' }
    await persistOrderProject(
      proj,
      proj.status,
      updated,
      `Assigned ${kind}: ${matched?.name || 'None'}`,
    )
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
      setVendors((prev) => [
        ...prev.filter((v) => v.id !== created.id),
        created,
      ])
      if (dispatchProjectId) {
        if (quickVendorModal.kind === 'fitter') setDispatchFitterId(created.id)
        else setDispatchTransporterId(created.id)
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
      setVendors((prev) => [
        ...prev.filter((v) => v.id !== created.id),
        created,
      ])
      setVendorTabName('')
      setVendorTabPhone('')
      toast(`Saved ${created.name}`)
    } catch (err: any) {
      toast(err?.message || 'Failed to save', 'err')
    }
  }

  const handleDeleteVendor = async (id: string) => {
    try {
      await api.orderVendorDelete(session.token, org.id, id)
      setVendors((prev) => prev.filter((v) => v.id !== id))
      toast('Removed entry')
    } catch (err: any) {
      toast(err?.message || 'Delete failed', 'err')
    }
  }

  if (!isAdminOrOwner) {
    return (
      <div className="page-container" style={{ padding: '36px 24px', maxWidth: 720, margin: '0 auto' }}>
        <div className="card" style={{ padding: 32, textAlign: 'center', border: '1px solid #e2e8f0' }}>
          <div style={{ fontSize: 34, marginBottom: 10 }}>🔒</div>
          <h2 style={{ margin: '0 0 8px', fontSize: 20 }}>Owner &amp; Admin Only</h2>
          <p className="muted" style={{ margin: 0, fontSize: 13.5 }}>
            Pending Orders, Manufacturing Floor Checklists, Ready status, Dispatches, and Fitter/Transporter records are restricted to Organisation Owners and Administrators.
          </p>
        </div>
      </div>
    )
  }

  if (loading) {
    return (
      <div className="page-loading" style={{ minHeight: 400, display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
        <Spinner size={32} />
      </div>
    )
  }

  const activeTaskProject = taskModalProjectId
    ? projects.find((p) => p.id === taskModalProjectId)
    : null
  const activeTaskEnriched = activeTaskProject ? getEnrichedOrder(activeTaskProject) : null
  const dispatchTargetProject = dispatchProjectId
    ? projects.find((p) => p.id === dispatchProjectId)
    : null
  const dispatchTargetEnriched = dispatchTargetProject
    ? getEnrichedOrder(dispatchTargetProject)
    : null

  return (
    <div className="page-container" style={{ padding: '20px 24px', maxWidth: 1440, margin: '0 auto' }}>
      {/* Page Header */}
      <div className="row between" style={{ flexWrap: 'wrap', gap: 12, marginBottom: 18 }}>
        <div>
          <h1 style={{ margin: 0, fontSize: 22, fontWeight: 800, color: '#0f172a' }}>
            Orders &amp; Manufacturing Pipeline
          </h1>
          <p className="tiny muted" style={{ margin: '3px 0 0', fontSize: 12.5 }}>
            Track won quotations from Pending Order through Manufacturing Floor Tasks, Ready status, and Dispatch.
          </p>
        </div>
        <div className="row gap" style={{ flexWrap: 'wrap' }}>
          <input
            type="search"
            className="input sm"
            placeholder="Search order no, QTN, client, PI/PO..."
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            style={{ width: 250 }}
          />
          <button
            type="button"
            className="btn primary sm"
            onClick={() => setShowMoveQuoteModal(true)}
          >
            + Move Quote to Pending Order
          </button>
        </div>
      </div>

      {/* KPI Strip */}
      <div
        style={{
          display: 'grid',
          gridTemplateColumns: 'repeat(auto-fit, minmax(210px, 1fr))',
          gap: 12,
          marginBottom: 18,
        }}
      >
        <div className="card" style={{ padding: '14px 16px', borderLeft: '4px solid #f59e0b' }}>
          <div className="tiny muted font-bold">PENDING ORDERS</div>
          <div style={{ fontSize: 22, fontWeight: 800, color: '#0f172a', marginTop: 4 }}>
            {kpiStats.pendingCount}
          </div>
          <div className="tiny font-mono" style={{ color: '#b45309', fontWeight: 700 }}>
            {inr(kpiStats.pendingVal)}
          </div>
        </div>
        <div className="card" style={{ padding: '14px 16px', borderLeft: '4px solid #2563eb' }}>
          <div className="tiny muted font-bold">MANUFACTURING</div>
          <div style={{ fontSize: 22, fontWeight: 800, color: '#0f172a', marginTop: 4 }}>
            {kpiStats.mfgCount}
          </div>
          <div className="tiny font-mono" style={{ color: '#1d4ed8', fontWeight: 700 }}>
            {inr(kpiStats.mfgVal)}
          </div>
        </div>
        <div className="card" style={{ padding: '14px 16px', borderLeft: '4px solid #16a34a' }}>
          <div className="tiny muted font-bold">READY TO DISPATCH</div>
          <div style={{ fontSize: 22, fontWeight: 800, color: '#0f172a', marginTop: 4 }}>
            {kpiStats.readyCount}
          </div>
          <div className="tiny font-mono" style={{ color: '#15803d', fontWeight: 700 }}>
            {inr(kpiStats.readyVal)}
          </div>
        </div>
        <div className="card" style={{ padding: '14px 16px', borderLeft: '4px solid #7c3aed' }}>
          <div className="tiny muted font-bold">DISPATCHED</div>
          <div style={{ fontSize: 22, fontWeight: 800, color: '#0f172a', marginTop: 4 }}>
            {kpiStats.dispatchedCount}
          </div>
          <div className="tiny font-mono" style={{ color: '#6b21a8', fontWeight: 700 }}>
            {inr(kpiStats.dispatchedVal)}
          </div>
        </div>
      </div>

      {/* Stage Subtabs */}
      <div className="row gap" style={{ marginBottom: 16, flexWrap: 'wrap' }}>
        {(
          [
            { id: 'pending', label: `Pending Orders (${pendingOrders.length})` },
            { id: 'manufacturing', label: `Manufacturing & Ready (${manufacturingOrders.length})` },
            { id: 'dispatched', label: `Dispatched (${dispatchedOrders.length})` },
            { id: 'vendors', label: `Fitters & Transporters (${vendors.length})` },
          ] as Array<{ id: OrderSubTab; label: string }>
        ).map((t) => (
          <button
            key={t.id}
            type="button"
            className={`btn sm ${subTab === t.id ? 'primary' : 'ghost'}`}
            onClick={() => setSubTab(t.id)}
          >
            {t.label}
          </button>
        ))}
      </div>

      {/* 1. PENDING ORDERS TABLE */}
      {subTab === 'pending' && (
        <div className="card" style={{ padding: 0, overflowX: 'auto' }}>
          <table className="tbl" style={{ minWidth: 1180 }}>
            <thead>
              <tr>
                <th>Date</th>
                <th>PI / PO</th>
                <th>QTN No</th>
                <th className="r">Amount</th>
                <th>Client Name</th>
                <th>Height</th>
                <th className="r">Body Total</th>
                <th>Color</th>
                <th>Reminder</th>
                <th>Assigned Person</th>
                <th className="r">Actions</th>
              </tr>
            </thead>
            <tbody>
              {pendingOrders.length === 0 ? (
                <tr>
                  <td colSpan={11} style={{ textAlign: 'center', padding: 36, color: '#64748b' }}>
                    No pending orders found. Mark a quotation as Pending Order or click &ldquo;+ Move Quote to Pending Order&rdquo;.
                  </td>
                </tr>
              ) : (
                pendingOrders.map((row) => {
                  const { project: p, details, amounts, isNoGst, heightStr, bodyTotal, clientName, qtnNo } = row
                  const rem = p.summary?.reminder
                  const hasRem = Boolean(rem && !rem.dismissed && rem.date)
                  return (
                    <tr key={p.id}>
                      <td className="font-mono" style={{ fontSize: 12, whiteSpace: 'nowrap' }}>
                        {details.order_date || '—'}
                      </td>
                      <td style={{ fontSize: 12 }}>
                        <div><strong>PI:</strong> {details.pi_no || <span className="muted">—</span>}</div>
                        <div><strong>PO:</strong> {details.po_no || <span className="muted">—</span>}</div>
                      </td>
                      <td>
                        <button
                          type="button"
                          className="proj-title-btn"
                          onClick={() => onOpenProject(p.id)}
                          style={{ fontWeight: 700, textAlign: 'left' }}
                        >
                          {qtnNo}
                        </button>
                        <div className="tiny muted">{p.name}</div>
                      </td>
                      <td className="r font-mono" style={{ whiteSpace: 'nowrap' }}>
                        <strong>{inr(amounts.withGst)}</strong>
                        <div>
                          <span
                            className="chip sm"
                            style={{
                              fontSize: 9.5,
                              background: isNoGst ? '#fef3c7' : '#f1f5f9',
                              color: isNoGst ? '#92400e' : '#475569',
                              borderColor: isNoGst ? '#fcd34d' : '#cbd5e1',
                            }}
                          >
                            {isNoGst ? 'Without Bill · No GST' : 'Incl. 18% GST'}
                          </span>
                        </div>
                      </td>
                      <td style={{ fontWeight: 600 }}>{clientName}</td>
                      <td style={{ fontSize: 12, maxWidth: 220 }}>{heightStr}</td>
                      <td className="r font-mono font-bold">{bodyTotal || '—'}</td>
                      <td style={{ fontSize: 12 }}>{details.color || <span className="muted">Not set</span>}</td>
                      <td style={{ fontSize: 11.5 }}>
                        {hasRem ? (
                          <span className="chip warning sm">
                            🔔 {new Date(rem.date).toLocaleDateString('en-IN', { day: 'numeric', month: 'short' })}
                          </span>
                        ) : (
                          <span className="muted">—</span>
                        )}
                      </td>
                      <td style={{ fontSize: 12 }}>{details.assigned_to || '—'}</td>
                      <td className="r" style={{ whiteSpace: 'nowrap' }}>
                        <div className="row gap" style={{ justifyContent: 'flex-end' }}>
                          <button
                            type="button"
                            className="btn ghost sm"
                            onClick={() => openEditModal(p)}
                          >
                            Edit
                          </button>
                          <button
                            type="button"
                            className="btn primary sm"
                            disabled={savingId === p.id}
                            onClick={() => handleStartManufacturing(p)}
                          >
                            Start Mfg →
                          </button>
                        </div>
                      </td>
                    </tr>
                  )
                })
              )}
            </tbody>
          </table>
        </div>
      )}

      {/* 2. MANUFACTURING & READY TABLE */}
      {subTab === 'manufacturing' && (
        <div className="card" style={{ padding: 0, overflowX: 'auto' }}>
          <table className="tbl" style={{ minWidth: 1360 }}>
            <thead>
              <tr>
                <th>Order No</th>
                <th>Status (Tasks)</th>
                <th>PI / PO</th>
                <th>QTN No</th>
                <th className="r">Amount</th>
                <th>Bill No</th>
                <th>Client</th>
                <th>Height / Body / Color</th>
                <th>Special Notes</th>
                <th>Assigned</th>
                <th>Fitter</th>
                <th>Transportation</th>
                <th className="r">Actions</th>
              </tr>
            </thead>
            <tbody>
              {manufacturingOrders.length === 0 ? (
                <tr>
                  <td colSpan={13} style={{ textAlign: 'center', padding: 36, color: '#64748b' }}>
                    No orders currently in Manufacturing or Ready stage.
                  </td>
                </tr>
              ) : (
                manufacturingOrders.map((row) => {
                  const { project: p, details, amounts, isNoGst, heightStr, bodyTotal, clientName, qtnNo, progress } = row
                  const sc = getOrderStageColors(p.status)
                  const stageLabel = getOrderStageLabel(p.status)
                  return (
                    <tr key={p.id}>
                      <td className="font-mono font-bold" style={{ whiteSpace: 'nowrap', color: '#0f172a' }}>
                        {details.order_no || 'ORD-PENDING'}
                      </td>
                      <td>
                        <button
                          type="button"
                          onClick={() => setTaskModalProjectId(p.id)}
                          title="Click to update Manufacturing Floor Tasks"
                          style={{
                            cursor: 'pointer',
                            border: `1px solid ${sc.border}`,
                            background: sc.bg,
                            color: sc.color,
                            borderRadius: 999,
                            padding: '4px 10px',
                            fontSize: 11.5,
                            fontWeight: 700,
                            whiteSpace: 'nowrap',
                          }}
                        >
                          {p.status === 'ready' ? `✅ Ready (${progress.completed}/${progress.total})` : `🏭 ${stageLabel} (${progress.completed}/${progress.total})`}
                        </button>
                      </td>
                      <td style={{ fontSize: 12 }}>
                        <div><strong>PI:</strong> {details.pi_no || '—'}</div>
                        <div><strong>PO:</strong> {details.po_no || '—'}</div>
                      </td>
                      <td>
                        <button
                          type="button"
                          className="proj-title-btn"
                          onClick={() => onOpenProject(p.id)}
                          style={{ fontWeight: 700, textAlign: 'left' }}
                        >
                          {qtnNo}
                        </button>
                      </td>
                      <td className="r font-mono" style={{ whiteSpace: 'nowrap' }}>
                        <strong>{inr(amounts.withGst)}</strong>
                        {isNoGst && (
                          <div className="tiny" style={{ color: '#b45309', fontWeight: 700 }}>
                            Without Bill
                          </div>
                        )}
                      </td>
                      <td className="font-mono" style={{ fontSize: 12 }}>
                        {details.bill_no || (isNoGst ? <span className="muted">Optional</span> : <span className="muted">At Dispatch</span>)}
                      </td>
                      <td style={{ fontWeight: 600 }}>{clientName}</td>
                      <td style={{ fontSize: 11.5, maxWidth: 230 }}>
                        <div><strong>Ht:</strong> {heightStr}</div>
                        <div><strong>Body:</strong> {bodyTotal || '—'} · <strong>Color:</strong> {details.color || '—'}</div>
                      </td>
                      <td style={{ fontSize: 11.5, maxWidth: 180 }}>
                        {details.special_notes || <span className="muted">—</span>}
                      </td>
                      <td style={{ fontSize: 12 }}>{details.assigned_to || '—'}</td>
                      <td>
                        <select
                          className="select-input compact"
                          value={details.fitter_id || ''}
                          onChange={(e) => handleInlineVendorChange(p, 'fitter', e.target.value)}
                          style={{ minWidth: 130, fontSize: 11.5 }}
                        >
                          <option value="">Select Fitter...</option>
                          {fitters.map((f) => (
                            <option key={f.id} value={f.id}>
                              {f.name}
                            </option>
                          ))}
                        </select>
                      </td>
                      <td>
                        <select
                          className="select-input compact"
                          value={details.transporter_id || ''}
                          onChange={(e) => handleInlineVendorChange(p, 'transporter', e.target.value)}
                          style={{ minWidth: 135, fontSize: 11.5 }}
                        >
                          <option value="">Select Transport...</option>
                          {transporters.map((t) => (
                            <option key={t.id} value={t.id}>
                              {t.name}
                            </option>
                          ))}
                        </select>
                      </td>
                      <td className="r" style={{ whiteSpace: 'nowrap' }}>
                        <div className="row gap" style={{ justifyContent: 'flex-end' }}>
                          <button
                            type="button"
                            className="btn ghost sm"
                            onClick={() => openEditModal(p)}
                          >
                            Edit
                          </button>
                          <button
                            type="button"
                            className="btn primary sm"
                            disabled={savingId === p.id}
                            onClick={() => openDispatchModal(p)}
                          >
                            Dispatch →
                          </button>
                        </div>
                      </td>
                    </tr>
                  )
                })
              )}
            </tbody>
          </table>
        </div>
      )}

      {/* 3. DISPATCHED ORDERS TABLE */}
      {subTab === 'dispatched' && (
        <div className="card" style={{ padding: 0, overflowX: 'auto' }}>
          <table className="tbl" style={{ minWidth: 1320 }}>
            <thead>
              <tr>
                <th>Order No</th>
                <th>Bill No</th>
                <th>PI / PO</th>
                <th>QTN No</th>
                <th className="r">Amount</th>
                <th>Client Name</th>
                <th>Height / Body / Color</th>
                <th>Fitter</th>
                <th>Transportation</th>
                <th>Special Notes</th>
                <th>Assigned</th>
                <th>Dispatched</th>
                <th className="r">Actions</th>
              </tr>
            </thead>
            <tbody>
              {dispatchedOrders.length === 0 ? (
                <tr>
                  <td colSpan={13} style={{ textAlign: 'center', padding: 36, color: '#64748b' }}>
                    No dispatched orders yet.
                  </td>
                </tr>
              ) : (
                dispatchedOrders.map((row) => {
                  const { project: p, details, amounts, isNoGst, heightStr, bodyTotal, clientName, qtnNo } = row
                  return (
                    <tr key={p.id}>
                      <td className="font-mono font-bold">{details.order_no || '—'}</td>
                      <td className="font-mono">
                        {details.bill_no ? (
                          <strong>{details.bill_no}</strong>
                        ) : (
                          <span className="chip sm" style={{ background: '#fef3c7', color: '#92400e', borderColor: '#fcd34d' }}>
                            {isNoGst ? 'Without Bill' : '—'}
                          </span>
                        )}
                      </td>
                      <td style={{ fontSize: 12 }}>
                        <div><strong>PI:</strong> {details.pi_no || '—'}</div>
                        <div><strong>PO:</strong> {details.po_no || '—'}</div>
                      </td>
                      <td>
                        <button
                          type="button"
                          className="proj-title-btn"
                          onClick={() => onOpenProject(p.id)}
                          style={{ fontWeight: 700, textAlign: 'left' }}
                        >
                          {qtnNo}
                        </button>
                      </td>
                      <td className="r font-mono">
                        <strong>{inr(amounts.withGst)}</strong>
                      </td>
                      <td style={{ fontWeight: 600 }}>{clientName}</td>
                      <td style={{ fontSize: 11.5, maxWidth: 230 }}>
                        <div><strong>Ht:</strong> {heightStr}</div>
                        <div><strong>Body:</strong> {bodyTotal || '—'} · <strong>Color:</strong> {details.color || '—'}</div>
                      </td>
                      <td style={{ fontSize: 12 }}>{details.fitter_name || '—'}</td>
                      <td style={{ fontSize: 12 }}>{details.transporter_name || '—'}</td>
                      <td style={{ fontSize: 11.5, maxWidth: 180 }}>{details.special_notes || '—'}</td>
                      <td style={{ fontSize: 12 }}>{details.assigned_to || '—'}</td>
                      <td className="tiny muted" style={{ whiteSpace: 'nowrap' }}>
                        {details.dispatched_at ? timeAgo(details.dispatched_at) : '—'}
                      </td>
                      <td className="r">
                        <button
                          type="button"
                          className="btn ghost sm"
                          onClick={() => openEditModal(p)}
                        >
                          Edit
                        </button>
                      </td>
                    </tr>
                  )
                })
              )}
            </tbody>
          </table>
        </div>
      )}

      {/* 4. FITTERS & TRANSPORTERS MASTER */}
      {subTab === 'vendors' && (
        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(340px, 1fr))', gap: 16 }}>
          <div className="card" style={{ padding: 18 }}>
            <h3 style={{ margin: '0 0 12px', fontSize: 15 }}>Add Installation Fitter or Transporter</h3>
            <form onSubmit={handleAddVendorFromTab} style={{ display: 'flex', flexDirection: 'column', gap: 10 }}>
              <label className="tiny font-bold">
                Type
                <select
                  className="select-input"
                  value={vendorTabKind}
                  onChange={(e) => setVendorTabKind(e.target.value as OrderVendorKind)}
                  style={{ width: '100%', marginTop: 4 }}
                >
                  <option value="fitter">Installation Fitter</option>
                  <option value="transporter">Transportation Partner</option>
                </select>
              </label>
              <label className="tiny font-bold">
                Name
                <input
                  type="text"
                  className="input"
                  placeholder="e.g. Ramesh Fitter / VRL Logistics"
                  value={vendorTabName}
                  onChange={(e) => setVendorTabName(e.target.value)}
                  required
                  style={{ width: '100%', marginTop: 4 }}
                />
              </label>
              <label className="tiny font-bold">
                Phone (Optional)
                <input
                  type="text"
                  className="input"
                  placeholder="Contact number"
                  value={vendorTabPhone}
                  onChange={(e) => setVendorTabPhone(e.target.value)}
                  style={{ width: '100%', marginTop: 4 }}
                />
              </label>
              <button type="submit" className="btn primary sm">
                + Save {vendorTabKind === 'fitter' ? 'Fitter' : 'Transporter'}
              </button>
            </form>
          </div>

          <div className="card" style={{ padding: 18 }}>
            <h3 style={{ margin: '0 0 12px', fontSize: 15 }}>Saved Installation Fitters ({fitters.length})</h3>
            {fitters.length === 0 ? (
              <p className="tiny muted">No fitters added yet.</p>
            ) : (
              <div style={{ display: 'flex', flexDirection: 'column', gap: 8 }}>
                {fitters.map((v) => (
                  <div key={v.id} className="row between" style={{ padding: '8px 10px', border: '1px solid #e2e8f0', borderRadius: 6 }}>
                    <div>
                      <strong>{v.name}</strong>
                      {v.phone && <div className="tiny muted">{v.phone}</div>}
                    </div>
                    <button type="button" className="btn ghost sm" onClick={() => handleDeleteVendor(v.id)}>
                      Remove
                    </button>
                  </div>
                ))}
              </div>
            )}
          </div>

          <div className="card" style={{ padding: 18 }}>
            <h3 style={{ margin: '0 0 12px', fontSize: 15 }}>Saved Transporters ({transporters.length})</h3>
            {transporters.length === 0 ? (
              <p className="tiny muted">No transporters added yet.</p>
            ) : (
              <div style={{ display: 'flex', flexDirection: 'column', gap: 8 }}>
                {transporters.map((v) => (
                  <div key={v.id} className="row between" style={{ padding: '8px 10px', border: '1px solid #e2e8f0', borderRadius: 6 }}>
                    <div>
                      <strong>{v.name}</strong>
                      {v.phone && <div className="tiny muted">{v.phone}</div>}
                    </div>
                    <button type="button" className="btn ghost sm" onClick={() => handleDeleteVendor(v.id)}>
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
          <div className="dialog" role="dialog" onMouseDown={(e) => e.stopPropagation()} style={{ maxWidth: 540 }}>
            <div className="dialog-header">
              <div>
                <h3 style={{ margin: 0 }}>
                  {activeTaskEnriched.details.order_no || 'Manufacturing'} — Floor Tasks
                </h3>
                <div className="tiny muted">
                  {activeTaskEnriched.clientName} · Ht: {activeTaskEnriched.heightStr} · Bodies: {activeTaskEnriched.bodyTotal} · Color: {activeTaskEnriched.details.color || '—'}
                </div>
              </div>
              <button type="button" className="btn ghost sm" onClick={() => setTaskModalProjectId(null)}>
                ✕
              </button>
            </div>
            <div className="dialog-body" style={{ padding: '16px 20px', display: 'flex', flexDirection: 'column', gap: 10 }}>
              <div className="tiny muted">
                Tick all manufacturing stages below. When every task is checked, the order status automatically turns <strong>Ready</strong>.
              </div>
              {(activeTaskEnriched.details.tasks || []).map((t) => (
                <label
                  key={t.id}
                  style={{
                    display: 'flex',
                    alignItems: 'center',
                    justifyContent: 'space-between',
                    gap: 10,
                    padding: '10px 12px',
                    borderRadius: 8,
                    border: `1px solid ${t.done ? '#86efac' : '#e2e8f0'}`,
                    background: t.done ? '#f0fdf4' : '#ffffff',
                    cursor: 'pointer',
                  }}
                >
                  <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
                    <input
                      type="checkbox"
                      checked={t.done}
                      disabled={savingId === activeTaskEnriched.project.id}
                      onChange={() => handleToggleFloorTask(activeTaskEnriched.project, t.id)}
                      style={{ width: 16, height: 16 }}
                    />
                    <span style={{ fontWeight: 700, color: t.done ? '#166534' : '#0f172a', textDecoration: t.done ? 'line-through' : 'none' }}>
                      {t.title}
                    </span>
                  </div>
                  {t.done && t.done_by && (
                    <span className="tiny muted">✓ {t.done_by}</span>
                  )}
                </label>
              ))}
              <div className="row gap" style={{ marginTop: 6 }}>
                <input
                  type="text"
                  className="input sm"
                  placeholder="Add custom floor task..."
                  value={customTaskInput}
                  onChange={(e) => setCustomTaskInput(e.target.value)}
                  style={{ flex: 1 }}
                />
                <button
                  type="button"
                  className="btn ghost sm"
                  onClick={() => handleAddCustomTask(activeTaskEnriched.project)}
                >
                  + Add Task
                </button>
              </div>
            </div>
            <div className="dialog-footer">
              <button type="button" className="btn primary sm" onClick={() => setTaskModalProjectId(null)}>
                Done
              </button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL: EDIT ORDER DETAILS */}
      {editProjectId && (
        <div className="overlay" onMouseDown={() => setEditProjectId(null)}>
          <div className="dialog" role="dialog" onMouseDown={(e) => e.stopPropagation()} style={{ maxWidth: 560 }}>
            <div className="dialog-header">
              <h3 style={{ margin: 0 }}>Edit Order Details {editDraft.order_no ? `(${editDraft.order_no})` : ''}</h3>
              <button type="button" className="btn ghost sm" onClick={() => setEditProjectId(null)}>✕</button>
            </div>
            <div className="dialog-body" style={{ padding: '16px 20px', display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12 }}>
              <label className="tiny font-bold">
                Order Date
                <input
                  type="date"
                  className="input sm"
                  value={editDraft.order_date || ''}
                  onChange={(e) => setEditDraft((d) => ({ ...d, order_date: e.target.value }))}
                  style={{ width: '100%', marginTop: 4 }}
                />
              </label>
              <label className="tiny font-bold">
                Assigned Person
                <select
                  className="select-input compact"
                  value={editDraft.assigned_to || ''}
                  onChange={(e) => setEditDraft((d) => ({ ...d, assigned_to: e.target.value }))}
                  style={{ width: '100%', marginTop: 4 }}
                >
                  <option value="">Select Staff...</option>
                  {assignablePeople.map((u) => (
                    <option key={u} value={u}>{u}</option>
                  ))}
                </select>
              </label>
              <label className="tiny font-bold">
                PI No (Optional)
                <input
                  type="text"
                  className="input sm"
                  placeholder="Proforma Invoice No"
                  value={editDraft.pi_no || ''}
                  onChange={(e) => setEditDraft((d) => ({ ...d, pi_no: e.target.value }))}
                  style={{ width: '100%', marginTop: 4 }}
                />
              </label>
              <label className="tiny font-bold">
                PO No (Optional)
                <input
                  type="text"
                  className="input sm"
                  placeholder="Purchase Order No"
                  value={editDraft.po_no || ''}
                  onChange={(e) => setEditDraft((d) => ({ ...d, po_no: e.target.value }))}
                  style={{ width: '100%', marginTop: 4 }}
                />
              </label>
              <label className="tiny font-bold" style={{ gridColumn: '1 / -1' }}>
                Color
                <input
                  type="text"
                  list="order-color-presets"
                  className="input sm"
                  placeholder="e.g. RAL 7032 STR"
                  value={editDraft.color || ''}
                  onChange={(e) => setEditDraft((d) => ({ ...d, color: e.target.value }))}
                  style={{ width: '100%', marginTop: 4 }}
                />
                <datalist id="order-color-presets">
                  {COLOR_PRESETS.map((c) => (
                    <option key={c} value={c} />
                  ))}
                </datalist>
              </label>
              <label className="tiny font-bold" style={{ gridColumn: '1 / -1' }}>
                Height Summary
                <input
                  type="text"
                  className="input sm"
                  value={editDraft.height_display || ''}
                  onChange={(e) => setEditDraft((d) => ({ ...d, height_display: e.target.value }))}
                  style={{ width: '100%', marginTop: 4 }}
                />
              </label>
              <label className="tiny font-bold" style={{ gridColumn: '1 / -1' }}>
                Special Notes
                <textarea
                  rows={2}
                  className="input sm"
                  placeholder="Dispatch instructions, custom locks, packaging notes..."
                  value={editDraft.special_notes || ''}
                  onChange={(e) => setEditDraft((d) => ({ ...d, special_notes: e.target.value }))}
                  style={{ width: '100%', marginTop: 4 }}
                />
              </label>
              <label className="tiny font-bold">
                Follow-up Reminder Date
                <input
                  type="datetime-local"
                  className="input sm"
                  value={editReminderCleared ? '' : editReminderDate}
                  onChange={(e) => {
                    setEditReminderCleared(false)
                    setEditReminderDate(e.target.value)
                  }}
                  style={{ width: '100%', marginTop: 4 }}
                />
              </label>
              <label className="tiny font-bold">
                Reminder Note
                <input
                  type="text"
                  className="input sm"
                  placeholder="Follow up note..."
                  value={editReminderCleared ? '' : editReminderNote}
                  onChange={(e) => {
                    setEditReminderCleared(false)
                    setEditReminderNote(e.target.value)
                  }}
                  style={{ width: '100%', marginTop: 4 }}
                />
              </label>
            </div>
            <div className="dialog-footer">
              <button type="button" className="btn ghost sm" onClick={() => setEditProjectId(null)}>Cancel</button>
              <button type="button" className="btn primary sm" onClick={handleSaveEditModal}>Save Changes</button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL: DISPATCH ORDER */}
      {dispatchTargetEnriched && (
        <div className="overlay" onMouseDown={() => setDispatchProjectId(null)}>
          <div className="dialog" role="dialog" onMouseDown={(e) => e.stopPropagation()} style={{ maxWidth: 500 }}>
            <div className="dialog-header">
              <div>
                <h3 style={{ margin: 0 }}>Dispatch Order {dispatchTargetEnriched.details.order_no || ''}</h3>
                <div className="tiny muted">
                  {dispatchTargetEnriched.clientName} · {inr(dispatchTargetEnriched.amounts.withGst)}
                  {dispatchTargetEnriched.isNoGst ? ' (Without Bill / No GST)' : ' (Incl. 18% GST)'}
                </div>
              </div>
              <button type="button" className="btn ghost sm" onClick={() => setDispatchProjectId(null)}>✕</button>
            </div>
            <div className="dialog-body" style={{ padding: '16px 20px', display: 'flex', flexDirection: 'column', gap: 12 }}>
              <label className="tiny font-bold">
                Bill No {dispatchTargetEnriched.isNoGst ? '(Optional — Without Bill Order)' : '(Required *)'}
                <input
                  type="text"
                  className="input sm"
                  placeholder={dispatchTargetEnriched.isNoGst ? 'Optional (leave blank if without bill)' : 'Enter Invoice / Bill No'}
                  value={dispatchBillNo}
                  onChange={(e) => setDispatchBillNo(e.target.value)}
                  style={{ width: '100%', marginTop: 4 }}
                />
              </label>
              <div>
                <div className="row between" style={{ marginBottom: 4 }}>
                  <span className="tiny font-bold">Installation Fitter</span>
                  <button
                    type="button"
                    className="btn ghost xs"
                    onClick={() => setQuickVendorModal({ kind: 'fitter' })}
                  >
                    + Add New Fitter
                  </button>
                </div>
                <select
                  className="select-input compact"
                  value={dispatchFitterId}
                  onChange={(e) => setDispatchFitterId(e.target.value)}
                  style={{ width: '100%' }}
                >
                  <option value="">Select Installation Fitter...</option>
                  {fitters.map((f) => (
                    <option key={f.id} value={f.id}>{f.name}</option>
                  ))}
                </select>
              </div>
              <div>
                <div className="row between" style={{ marginBottom: 4 }}>
                  <span className="tiny font-bold">Transportation</span>
                  <button
                    type="button"
                    className="btn ghost xs"
                    onClick={() => setQuickVendorModal({ kind: 'transporter' })}
                  >
                    + Add New Transporter
                  </button>
                </div>
                <select
                  className="select-input compact"
                  value={dispatchTransporterId}
                  onChange={(e) => setDispatchTransporterId(e.target.value)}
                  style={{ width: '100%' }}
                >
                  <option value="">Select Transportation...</option>
                  {transporters.map((t) => (
                    <option key={t.id} value={t.id}>{t.name}</option>
                  ))}
                </select>
              </div>
              <label className="tiny font-bold">
                Special Notes
                <textarea
                  rows={2}
                  className="input sm"
                  value={dispatchNotes}
                  onChange={(e) => setDispatchNotes(e.target.value)}
                  style={{ width: '100%', marginTop: 4 }}
                />
              </label>
            </div>
            <div className="dialog-footer">
              <button type="button" className="btn ghost sm" onClick={() => setDispatchProjectId(null)}>Cancel</button>
              <button type="button" className="btn primary sm" onClick={handleConfirmDispatch}>Confirm Dispatch</button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL: QUICK ADD FITTER / TRANSPORTER */}
      {quickVendorModal && (
        <div className="overlay" onMouseDown={() => setQuickVendorModal(null)}>
          <div className="dialog" role="dialog" onMouseDown={(e) => e.stopPropagation()} style={{ maxWidth: 380 }}>
            <div className="dialog-header">
              <h3 style={{ margin: 0 }}>
                Add {quickVendorModal.kind === 'fitter' ? 'Installation Fitter' : 'Transporter'}
              </h3>
              <button type="button" className="btn ghost sm" onClick={() => setQuickVendorModal(null)}>✕</button>
            </div>
            <div className="dialog-body" style={{ padding: '16px 20px', display: 'flex', flexDirection: 'column', gap: 10 }}>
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

      {/* MODAL: MOVE QUOTED DEAL INTO PENDING ORDERS */}
      {showMoveQuoteModal && (
        <div className="overlay" onMouseDown={() => setShowMoveQuoteModal(false)}>
          <div className="dialog" role="dialog" onMouseDown={(e) => e.stopPropagation()} style={{ maxWidth: 620 }}>
            <div className="dialog-header">
              <h3 style={{ margin: 0 }}>Move Quotation to Pending Order</h3>
              <button type="button" className="btn ghost sm" onClick={() => setShowMoveQuoteModal(false)}>✕</button>
            </div>
            <div className="dialog-body" style={{ padding: '14px 20px' }}>
              <input
                type="search"
                className="input sm"
                placeholder="Search quoted / negotiating deals..."
                value={quoteSearch}
                onChange={(e) => setQuoteSearch(e.target.value)}
                style={{ width: '100%', marginBottom: 12 }}
              />
              <div style={{ maxHeight: 340, overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: 8 }}>
                {openQuotedDeals.length === 0 ? (
                  <p className="tiny muted">No open Quoted or Negotiating projects found.</p>
                ) : (
                  openQuotedDeals.map((q) => (
                    <div
                      key={q.id}
                      className="row between"
                      style={{ padding: '10px 12px', border: '1px solid #e2e8f0', borderRadius: 8 }}
                    >
                      <div>
                        <strong style={{ fontSize: 13 }}>{q.name}</strong>
                        <div className="tiny muted">
                          {resolveClientName(q)} · {inr(resolveQuotationAmounts(q).withGst)}
                          {isSpecialDiscountProject(q) ? ' (Without Bill / No GST)' : ''}
                        </div>
                      </div>
                      <button
                        type="button"
                        className="btn primary sm"
                        disabled={savingId === q.id}
                        onClick={() => handleMoveToPendingOrder(q)}
                      >
                        Move to Pending Order
                      </button>
                    </div>
                  ))
                )}
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  )
}
