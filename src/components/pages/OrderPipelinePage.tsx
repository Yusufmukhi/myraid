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
  isSpecialDiscountProject,
  normalizeOrderDetails,
  OrderDetails,
  validateDispatchOrder,
} from '../../lib/orderWorkflow'
import { Spinner, useUI } from '../ui'
import { ManufacturingStartModal } from '../ui/ManufacturingStartModal'
import { PendingOrderModal } from '../ui/PendingOrderModal'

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
  const [pendingPopupProject, setPendingPopupProject] = useState<Project | null>(null)
  const [mfgStartPopupProject, setMfgStartPopupProject] = useState<Project | null>(null)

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

  const fitters = useMemo(() => vendors.filter((v) => v.kind === 'fitter'), [vendors])
  const transporters = useMemo(() => vendors.filter((v) => v.kind === 'transporter'), [vendors])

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

  const resolveClientName = (p: Project): string =>
    p.summary?.client_info?.buyer_name || p.summary?.client_name || '—'

  const resolveQtnNo = (p: Project): string =>
    p.summary?.client_info?.qtn_no || p.name || '—'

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
        const od = p.summary?.order_details || {}
        return `${p.name} ${resolveClientName(p)} ${resolveQtnNo(p)} ${od.pi_no || ''} ${od.po_no || ''} ${od.color || ''}`
          .toLowerCase()
          .includes(q)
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
        return `${od.order_no || ''} ${p.name} ${resolveClientName(p)} ${resolveQtnNo(p)} ${od.pi_no || ''} ${od.po_no || ''} ${od.fitter_name || ''} ${od.transporter_name || ''}`
          .toLowerCase()
          .includes(q)
      })
      .map(getEnrichedOrder)
  }, [projects, search, getEnrichedOrder])

  const dispatchedOrders = useMemo(() => {
    const q = search.trim().toLowerCase()
    return projects
      .filter((p) => {
        if (p.is_archived) return false
        if (String(p.status || '').toLowerCase() !== 'dispatched') return false
        if (!q) return true
        const od = p.summary?.order_details || {}
        return `${od.order_no || ''} ${od.bill_no || ''} ${p.name} ${resolveClientName(p)} ${resolveQtnNo(p)} ${od.fitter_name || ''} ${od.transporter_name || ''}`
          .toLowerCase()
          .includes(q)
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

  const handleConfirmMoveToPendingOrder = async (
    details: OrderDetails,
    nextRem?: { date: string; note: string; dismissed?: boolean } | null,
  ) => {
    if (!pendingPopupProject) return
    await persistOrderProject(
      pendingPopupProject,
      'pending_order',
      details,
      'Moved quotation to Pending Order',
      nextRem !== undefined ? { reminder: nextRem } : undefined,
    )
    toast(`${pendingPopupProject.name} moved to Pending Orders`)
    setPendingPopupProject(null)
  }

  const handleConfirmStartManufacturing = async (draftDetails: OrderDetails) => {
    const proj = mfgStartPopupProject
    if (!proj) return
    setSavingId(proj.id)
    try {
      const details: OrderDetails = { ...draftDetails }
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
      await api.orderVendorDelete(session.token, org.id, id)
      setVendors((prev) => prev.filter((v) => v.id !== id))
      toast('Removed entry')
    } catch (err: any) {
      toast(err?.message || 'Delete failed', 'err')
    }
  }

  if (!isAdminOrOwner) {
    return (
      <div className="page-container" style={{ padding: '28px 20px', maxWidth: 680, margin: '0 auto' }}>
        <div className="card" style={{ padding: 28, textAlign: 'center', border: '1px solid #e2e8f0' }}>
          <h2 style={{ margin: '0 0 6px', fontSize: 18 }}>Owner &amp; Admin Only</h2>
          <p className="muted" style={{ margin: 0, fontSize: 13 }}>
            Order Pipeline, Manufacturing checklists, Dispatches, and Fitter/Transporter records are restricted to Organisation Owners and Administrators.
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

  return (
    <div style={{ padding: '16px 20px', maxWidth: '100%', boxSizing: 'border-box' }}>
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
            Order Pipeline
          </h1>
          <div style={{ fontSize: 12, color: '#64748b', marginTop: 2 }}>
            Pending Order → Manufacturing → Ready → Dispatched
          </div>
        </div>
        <div style={{ display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}>
          <input
            type="search"
            className="input sm"
            placeholder="Search order, QTN, client, PI/PO..."
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            style={{ width: 220, fontSize: 12 }}
          />
          <button
            type="button"
            className="btn primary sm"
            onClick={() => setShowMoveQuoteModal(true)}
            style={{ fontSize: 12 }}
          >
            + Move Quote to Pending Order
          </button>
        </div>
      </div>

      {/* Compact Minimal Summary Row */}
      <div
        style={{
          display: 'grid',
          gridTemplateColumns: 'repeat(auto-fit, minmax(170px, 1fr))',
          gap: 10,
          marginBottom: 14,
        }}
      >
        {[
          { tab: 'pending' as OrderSubTab, label: 'Pending Orders', count: kpiStats.pendingCount, val: kpiStats.pendingVal },
          { tab: 'manufacturing' as OrderSubTab, label: 'Manufacturing', count: kpiStats.mfgCount, val: kpiStats.mfgVal },
          { tab: 'manufacturing' as OrderSubTab, label: 'Ready to Dispatch', count: kpiStats.readyCount, val: kpiStats.readyVal },
          { tab: 'dispatched' as OrderSubTab, label: 'Dispatched', count: kpiStats.dispatchedCount, val: kpiStats.dispatchedVal },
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
              <div style={{ fontSize: 13, fontWeight: 700, color: '#0f172a', fontFamily: 'monospace', marginTop: 2 }}>
                {inr(kpi.val)}
              </div>
            </div>
            <span
              style={{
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
          </button>
        ))}
      </div>

      {/* Minimal Underline Tabs */}
      <div
        style={{
          display: 'flex',
          alignItems: 'center',
          gap: 4,
          borderBottom: '1px solid #e2e8f0',
          marginBottom: 12,
          flexWrap: 'wrap',
        }}
      >
        {(
          [
            { id: 'pending', label: 'Pending Orders', count: pendingOrders.length },
            { id: 'manufacturing', label: 'Manufacturing & Ready', count: manufacturingOrders.length },
            { id: 'dispatched', label: 'Dispatched', count: dispatchedOrders.length },
            { id: 'vendors', label: 'Fitters & Transporters', count: vendors.length },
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

      {/* 1. PENDING ORDERS — FIT-VIEW MINIMAL TABLE */}
      {subTab === 'pending' && (
        <div className="card" style={{ padding: 0, overflowX: 'auto', border: '1px solid #e2e8f0' }}>
          <table className="tbl" style={{ width: '100%', fontSize: 12, borderCollapse: 'collapse' }}>
            <thead>
              <tr style={{ background: '#f8fafc', borderBottom: '1px solid #e2e8f0' }}>
                <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>QTN &amp; Date</th>
                <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>Client &amp; Spec</th>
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
                  <td colSpan={7} style={{ textAlign: 'center', padding: 28, color: '#64748b' }}>
                    No pending orders. Switch a quotation to Pending Order or click &ldquo;+ Move Quote to Pending Order&rdquo;.
                  </td>
                </tr>
              ) : (
                pendingOrders.map((row) => {
                  const { project: p, details, amounts, isNoGst, heightStr, bodyTotal, clientName, qtnNo } = row
                  const rem = p.summary?.reminder
                  const hasRem = Boolean(rem && !rem.dismissed && rem.date)
                  return (
                    <tr key={p.id} style={{ borderBottom: '1px solid #f1f5f9' }}>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top' }}>
                        <button
                          type="button"
                          className="proj-title-btn"
                          onClick={() => onOpenProject(p.id)}
                          style={{ fontWeight: 700, fontSize: 12.5, textAlign: 'left', color: '#0f172a', padding: 0 }}
                        >
                          {qtnNo}
                        </button>
                        <div style={{ fontSize: 11, color: '#64748b', marginTop: 1 }}>{details.order_date || '—'}</div>
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top' }}>
                        <div style={{ fontWeight: 600, color: '#0f172a' }}>{clientName}</div>
                        <div style={{ fontSize: 11, color: '#64748b', marginTop: 1 }}>
                          Ht: {heightStr} · Body: <strong style={{ color: '#334155' }}>{bodyTotal || '—'}</strong>
                        </div>
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', fontSize: 11.5 }}>
                        <div><span style={{ color: '#64748b' }}>PI:</span> {details.pi_no || '—'}</div>
                        <div><span style={{ color: '#64748b' }}>PO:</span> {details.po_no || '—'}</div>
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', fontSize: 11.5, color: '#334155' }}>
                        {details.color || <span style={{ color: '#94a3b8' }}>—</span>}
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', fontSize: 11.5 }}>
                        <div style={{ color: '#334155' }}>{details.assigned_to || '—'}</div>
                        {hasRem && (
                          <div style={{ fontSize: 10.5, color: '#b45309', marginTop: 1 }}>
                            🔔 {new Date(rem.date).toLocaleDateString('en-IN', { day: 'numeric', month: 'short' })}
                          </div>
                        )}
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', textAlign: 'right', whiteSpace: 'nowrap' }}>
                        <div className="font-mono" style={{ fontWeight: 700, color: '#0f172a' }}>{inr(amounts.withGst)}</div>
                        <div style={{ fontSize: 10, color: isNoGst ? '#b45309' : '#64748b', fontWeight: isNoGst ? 700 : 500 }}>
                          {isNoGst ? 'Without Bill · No GST' : 'Incl. GST'}
                        </div>
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', textAlign: 'right', whiteSpace: 'nowrap' }}>
                        <div style={{ display: 'inline-flex', gap: 5 }}>
                          <button type="button" className="btn ghost sm" style={{ padding: '4px 8px', fontSize: 11.5 }} onClick={() => openEditModal(p)}>
                            Edit
                          </button>
                          <button
                            type="button"
                            className="btn primary sm"
                            style={{ padding: '4px 9px', fontSize: 11.5 }}
                            disabled={savingId === p.id}
                            onClick={() => setMfgStartPopupProject(p)}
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

      {/* 2. MANUFACTURING & READY — FIT-VIEW MINIMAL TABLE */}
      {subTab === 'manufacturing' && (
        <div className="card" style={{ padding: 0, overflowX: 'auto', border: '1px solid #e2e8f0' }}>
          <table className="tbl" style={{ width: '100%', fontSize: 12, borderCollapse: 'collapse' }}>
            <thead>
              <tr style={{ background: '#f8fafc', borderBottom: '1px solid #e2e8f0' }}>
                <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>Order &amp; QTN</th>
                <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>Tasks / Status</th>
                <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>Client &amp; Specs</th>
                <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>PI / PO / Bill</th>
                <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>Fitter &amp; Transport</th>
                <th style={{ padding: '8px 10px', textAlign: 'right', fontSize: 11, color: '#64748b' }}>Amount / Staff</th>
                <th style={{ padding: '8px 10px', textAlign: 'right', fontSize: 11, color: '#64748b' }}>Actions</th>
              </tr>
            </thead>
            <tbody>
              {manufacturingOrders.length === 0 ? (
                <tr>
                  <td colSpan={7} style={{ textAlign: 'center', padding: 28, color: '#64748b' }}>
                    No orders currently in Manufacturing or Ready stage.
                  </td>
                </tr>
              ) : (
                manufacturingOrders.map((row) => {
                  const { project: p, details, amounts, isNoGst, heightStr, bodyTotal, clientName, qtnNo, progress } = row
                  const isReady = p.status === 'ready'
                  return (
                    <tr key={p.id} style={{ borderBottom: '1px solid #f1f5f9' }}>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', whiteSpace: 'nowrap' }}>
                        <div className="font-mono" style={{ fontWeight: 700, color: '#0f172a', fontSize: 12.5 }}>
                          {details.order_no || 'ORD-PENDING'}
                        </div>
                        <button
                          type="button"
                          className="proj-title-btn"
                          onClick={() => onOpenProject(p.id)}
                          style={{ fontSize: 11, color: '#475569', padding: 0, textAlign: 'left' }}
                        >
                          {qtnNo}
                        </button>
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', whiteSpace: 'nowrap' }}>
                        <button
                          type="button"
                          onClick={() => setTaskModalProjectId(p.id)}
                          title="Click to update Floor Tasks"
                          style={{
                            cursor: 'pointer',
                            border: `1px solid ${isReady ? '#86efac' : '#cbd5e1'}`,
                            background: isReady ? '#f0fdf4' : '#f8fafc',
                            color: isReady ? '#166534' : '#334155',
                            borderRadius: 999,
                            padding: '3px 9px',
                            fontSize: 11,
                            fontWeight: 700,
                          }}
                        >
                          {isReady ? `✓ Ready (${progress.completed}/${progress.total})` : `${progress.completed}/${progress.total} Tasks`}
                        </button>
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', maxWidth: 230 }}>
                        <div style={{ fontWeight: 600, color: '#0f172a' }}>{clientName}</div>
                        <div style={{ fontSize: 11, color: '#64748b', marginTop: 1 }}>
                          Ht: {heightStr} · Body: {bodyTotal || '—'} {details.color ? `· ${details.color}` : ''}
                        </div>
                        {details.special_notes && (
                          <div style={{ fontSize: 11, color: '#475569', marginTop: 2 }}>
                            Note: {details.special_notes}
                          </div>
                        )}
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', fontSize: 11.5 }}>
                        <div><span style={{ color: '#64748b' }}>PI:</span> {details.pi_no || '—'}</div>
                        <div><span style={{ color: '#64748b' }}>PO:</span> {details.po_no || '—'}</div>
                        <div><span style={{ color: '#64748b' }}>Bill:</span> {details.bill_no || (isNoGst ? 'Optional' : 'At Dispatch')}</div>
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top' }}>
                        <div style={{ display: 'flex', flexDirection: 'column', gap: 4, maxWidth: 165 }}>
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
                            <button
                              type="button"
                              className="btn ghost sm"
                              title="Add Fitter"
                              onClick={() => setQuickVendorModal({ kind: 'fitter', targetProjectId: p.id })}
                              style={{ padding: '0 6px', height: 24, fontSize: 11 }}
                            >
                              +
                            </button>
                          </div>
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
                            <button
                              type="button"
                              className="btn ghost sm"
                              title="Add Transporter"
                              onClick={() => setQuickVendorModal({ kind: 'transporter', targetProjectId: p.id })}
                              style={{ padding: '0 6px', height: 24, fontSize: 11 }}
                            >
                              +
                            </button>
                          </div>
                        </div>
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', textAlign: 'right', whiteSpace: 'nowrap' }}>
                        <div className="font-mono" style={{ fontWeight: 700, color: '#0f172a' }}>{inr(amounts.withGst)}</div>
                        {isNoGst && (
                          <div style={{ fontSize: 10, color: '#b45309', fontWeight: 700 }}>Without Bill</div>
                        )}
                        <div style={{ fontSize: 11, color: '#64748b' }}>{details.assigned_to || '—'}</div>
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', textAlign: 'right', whiteSpace: 'nowrap' }}>
                        <div style={{ display: 'inline-flex', gap: 5 }}>
                          <button type="button" className="btn ghost sm" style={{ padding: '4px 8px', fontSize: 11.5 }} onClick={() => openEditModal(p)}>
                            Edit
                          </button>
                          <button
                            type="button"
                            className="btn primary sm"
                            style={{ padding: '4px 9px', fontSize: 11.5 }}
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

      {/* 3. DISPATCHED ORDERS — FIT-VIEW MINIMAL TABLE */}
      {subTab === 'dispatched' && (
        <div className="card" style={{ padding: 0, overflowX: 'auto', border: '1px solid #e2e8f0' }}>
          <table className="tbl" style={{ width: '100%', fontSize: 12, borderCollapse: 'collapse' }}>
            <thead>
              <tr style={{ background: '#f8fafc', borderBottom: '1px solid #e2e8f0' }}>
                <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>Order &amp; Bill No</th>
                <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>QTN &amp; PI/PO</th>
                <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>Client &amp; Specs</th>
                <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>Fitter &amp; Transport</th>
                <th style={{ padding: '8px 10px', textAlign: 'left', fontSize: 11, color: '#64748b' }}>Assigned &amp; Date</th>
                <th style={{ padding: '8px 10px', textAlign: 'right', fontSize: 11, color: '#64748b' }}>Amount</th>
                <th style={{ padding: '8px 10px', textAlign: 'right', fontSize: 11, color: '#64748b' }}>Action</th>
              </tr>
            </thead>
            <tbody>
              {dispatchedOrders.length === 0 ? (
                <tr>
                  <td colSpan={7} style={{ textAlign: 'center', padding: 28, color: '#64748b' }}>
                    No dispatched orders yet.
                  </td>
                </tr>
              ) : (
                dispatchedOrders.map((row) => {
                  const { project: p, details, amounts, isNoGst, heightStr, bodyTotal, clientName, qtnNo } = row
                  return (
                    <tr key={p.id} style={{ borderBottom: '1px solid #f1f5f9' }}>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top' }}>
                        <div className="font-mono" style={{ fontWeight: 700, color: '#0f172a' }}>{details.order_no || '—'}</div>
                        <div style={{ fontSize: 11, marginTop: 1 }}>
                          {details.bill_no ? (
                            <span className="font-mono" style={{ color: '#334155' }}>Bill: {details.bill_no}</span>
                          ) : (
                            <span style={{ color: '#b45309', fontWeight: 600 }}>{isNoGst ? 'Without Bill' : '—'}</span>
                          )}
                        </div>
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', fontSize: 11.5 }}>
                        <button
                          type="button"
                          className="proj-title-btn"
                          onClick={() => onOpenProject(p.id)}
                          style={{ fontWeight: 700, padding: 0, textAlign: 'left', color: '#0f172a' }}
                        >
                          {qtnNo}
                        </button>
                        <div style={{ color: '#64748b' }}>
                          PI: {details.pi_no || '—'} · PO: {details.po_no || '—'}
                        </div>
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', maxWidth: 230 }}>
                        <div style={{ fontWeight: 600, color: '#0f172a' }}>{clientName}</div>
                        <div style={{ fontSize: 11, color: '#64748b' }}>
                          Ht: {heightStr} · Body: {bodyTotal || '—'} {details.color ? `· ${details.color}` : ''}
                        </div>
                        {details.special_notes && (
                          <div style={{ fontSize: 11, color: '#475569' }}>Note: {details.special_notes}</div>
                        )}
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', fontSize: 11.5 }}>
                        <div><span style={{ color: '#64748b' }}>Fitter:</span> {details.fitter_name || '—'}</div>
                        <div><span style={{ color: '#64748b' }}>Transport:</span> {details.transporter_name || '—'}</div>
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', fontSize: 11.5 }}>
                        <div>{details.assigned_to || '—'}</div>
                        <div style={{ color: '#64748b' }}>{details.dispatched_at ? timeAgo(details.dispatched_at) : '—'}</div>
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', textAlign: 'right', whiteSpace: 'nowrap' }}>
                        <strong className="font-mono" style={{ color: '#0f172a' }}>{inr(amounts.withGst)}</strong>
                      </td>
                      <td style={{ padding: '8px 10px', verticalAlign: 'top', textAlign: 'right' }}>
                        <button type="button" className="btn ghost sm" style={{ padding: '4px 8px', fontSize: 11.5 }} onClick={() => openEditModal(p)}>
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
                </select>
              </label>
              <label className="tiny font-bold">
                Name
                <input
                  type="text"
                  className="input sm"
                  placeholder="e.g. Ramesh Fitter / VRL Logistics"
                  value={vendorTabName}
                  onChange={(e) => setVendorTabName(e.target.value)}
                  required
                  style={{ width: '100%', marginTop: 3 }}
                />
              </label>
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
              <button type="submit" className="btn primary sm">
                + Save {vendorTabKind === 'fitter' ? 'Fitter' : 'Transporter'}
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
              {(activeTaskEnriched.details.tasks || []).map((t) => (
                <label
                  key={t.id}
                  style={{
                    display: 'flex',
                    alignItems: 'center',
                    justifyContent: 'space-between',
                    gap: 8,
                    padding: '8px 10px',
                    borderRadius: 6,
                    border: `1px solid ${t.done ? '#86efac' : '#e2e8f0'}`,
                    background: t.done ? '#f0fdf4' : '#ffffff',
                    cursor: 'pointer',
                    fontSize: 12.5,
                  }}
                >
                  <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
                    <input
                      type="checkbox"
                      checked={t.done}
                      disabled={savingId === activeTaskEnriched.project.id}
                      onChange={() => handleToggleFloorTask(activeTaskEnriched.project, t.id)}
                      style={{ width: 15, height: 15 }}
                    />
                    <span style={{ fontWeight: 600, color: t.done ? '#166534' : '#0f172a', textDecoration: t.done ? 'line-through' : 'none' }}>
                      {t.title}
                    </span>
                  </div>
                  {t.done && t.done_by && <span className="tiny muted">✓ {t.done_by}</span>}
                </label>
              ))}
              <div className="row gap" style={{ marginTop: 4 }}>
                <input
                  type="text"
                  className="input sm"
                  placeholder="Add custom task..."
                  value={customTaskInput}
                  onChange={(e) => setCustomTaskInput(e.target.value)}
                  style={{ flex: 1 }}
                />
                <button type="button" className="btn ghost sm" onClick={() => handleAddCustomTask(activeTaskEnriched.project)}>
                  + Add
                </button>
              </div>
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
          <div className="dialog" role="dialog" onMouseDown={(e) => e.stopPropagation()} style={{ maxWidth: 520, width: '94vw' }}>
            <div className="dialog-header">
              <h3 style={{ margin: 0, fontSize: 15 }}>Edit Order Details {editDraft.order_no ? `(${editDraft.order_no})` : ''}</h3>
              <button type="button" className="btn ghost sm" onClick={() => setEditProjectId(null)}>✕</button>
            </div>
            <div className="dialog-body" style={{ padding: '12px 18px', display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 10 }}>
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
                  onChange={(e) => setEditDraft((d) => ({ ...d, assigned_to: e.target.value }))}
                  style={{ width: '100%', marginTop: 3 }}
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
              <label className="tiny font-bold" style={{ gridColumn: '1 / -1' }}>
                Color
                <input
                  type="text"
                  list="order-color-presets"
                  className="input sm"
                  value={editDraft.color || ''}
                  onChange={(e) => setEditDraft((d) => ({ ...d, color: e.target.value }))}
                  style={{ width: '100%', marginTop: 3 }}
                />
                <datalist id="order-color-presets">
                  {COLOR_PRESETS.map((c) => <option key={c} value={c} />)}
                </datalist>
              </label>
              <label className="tiny font-bold" style={{ gridColumn: '1 / -1' }}>
                Height Summary
                <input
                  type="text"
                  className="input sm"
                  value={editDraft.height_display || ''}
                  onChange={(e) => setEditDraft((d) => ({ ...d, height_display: e.target.value }))}
                  style={{ width: '100%', marginTop: 3 }}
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
              <button type="button" className="btn primary sm" onClick={handleSaveEditModal}>Save</button>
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
                  {dispatchTargetEnriched.clientName} · {inr(dispatchTargetEnriched.amounts.withGst)}
                  {dispatchTargetEnriched.isNoGst ? ' (Without Bill / No GST)' : ' (Incl. 18% GST)'}
                </div>
              </div>
              <button type="button" className="btn ghost sm" onClick={() => setDispatchProjectId(null)}>✕</button>
            </div>
            <div className="dialog-body" style={{ padding: '12px 18px', display: 'flex', flexDirection: 'column', gap: 10 }}>
              <label className="tiny font-bold">
                Bill No {dispatchTargetEnriched.isNoGst ? '(Optional — Without Bill)' : '(Required *)'}
                <input
                  type="text"
                  className="input sm"
                  placeholder={dispatchTargetEnriched.isNoGst ? 'Optional (leave blank if without bill)' : 'Enter Invoice / Bill No'}
                  value={dispatchBillNo}
                  onChange={(e) => setDispatchBillNo(e.target.value)}
                  style={{ width: '100%', marginTop: 3 }}
                />
              </label>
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
                          {isSpecialDiscountProject(q) ? ' (Without Bill / No GST)' : ''}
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

      {/* POPUP FORM: FILL PENDING ORDER FIELDS RIGHT WHEN MOVING TO PENDING ORDER */}
      <PendingOrderModal
        open={Boolean(pendingPopupProject)}
        project={pendingPopupProject}
        org={org}
        token={session.token}
        wb={wb}
        saving={savingId === pendingPopupProject?.id}
        onCancel={() => setPendingPopupProject(null)}
        onConfirm={handleConfirmMoveToPendingOrder}
      />

      {/* POPUP FORM: FILL / VERIFY MANUFACTURING START FIELDS RIGHT WHEN CLICKING START MFG */}
      <ManufacturingStartModal
        open={Boolean(mfgStartPopupProject)}
        project={mfgStartPopupProject}
        org={org}
        token={session.token}
        wb={wb}
        members={members}
        vendors={vendors}
        saving={savingId === mfgStartPopupProject?.id}
        onVendorAdded={(created) =>
          setVendors((prev) => [...prev.filter((v) => v.id !== created.id), created])
        }
        onCancel={() => setMfgStartPopupProject(null)}
        onConfirm={handleConfirmStartManufacturing}
      />
    </div>
  )
}
