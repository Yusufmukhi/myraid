import React, { useEffect, useMemo, useState } from 'react'
import { Member, OrderVendor, Org, Project, api } from '../../lib/api'
import { Workbook } from '../../lib/engine'
import { inr, resolveQuotationAmounts } from '../../lib/format'
import {
  addOrderPayment,
  formatOrderColorSummary,
  isSpecialDiscountProject,
  normalizeOrderDetails,
  OrderDetails,
  predictNextOrderNumber,
  recordOrderChange,
} from '../../lib/orderWorkflow'
import {
  deleteOrgOrderColor,
  mergeOrderColorOptions,
  saveOrgOrderColorIfNew,
} from '../../lib/orderColors'
import { getEffectiveProjectSharedWith, getSavedClients, resolveSharedStaffNames } from '../../lib/clientDirectory'
import { Spinner, useUI } from '../ui'
import { ColorComboField } from './ColorComboField'

interface Props {
  open: boolean
  project: Partial<Project> | null
  org: Org
  token: string
  actorUsername?: string
  wb?: Workbook | null
  vendors?: OrderVendor[]
  nextOrderNoPreview?: string
  saving?: boolean
  onVendorAdded?: (vendor: OrderVendor) => void
  onVendorDeleted?: (vendorId: string) => void
  onCancel: () => void
  onConfirm: (orderDetails: OrderDetails, reminder?: { date: string; note: string; dismissed?: boolean } | null) => Promise<void> | void
}

export function PendingOrderModal({
  open,
  project,
  org,
  token,
  actorUsername,
  wb,
  vendors: externalVendors,
  nextOrderNoPreview,
  saving = false,
  onVendorAdded,
  onVendorDeleted,
  onCancel,
  onConfirm,
}: Props) {
  const { toast } = useUI()
  const [members, setMembers] = useState<Member[]>([])
  const [localVendors, setLocalVendors] = useState<OrderVendor[]>([])
  const [fetchedNextOrd, setFetchedNextOrd] = useState<string>('')
  const [draft, setDraft] = useState<OrderDetails>({})
  const [remDate, setRemDate] = useState('')
  const [remNote, setRemNote] = useState('')
  const [advanceInput, setAdvanceInput] = useState('')
  const [colorRevision, setColorRevision] = useState(0)
  const [submitting, setSubmitting] = useState(false)

  useEffect(() => {
    if (!open || !project) return
    const od = normalizeOrderDetails(project, wb)
    if (!od.order_date) {
      od.order_date = new Date().toISOString().slice(0, 10)
    }
    setDraft(od)
    setAdvanceInput(od.paid_amount && od.paid_amount > 0 ? String(od.paid_amount) : '')
    const rem = project.summary?.reminder
    if (rem && !rem.dismissed && rem.date) {
      const d = new Date(rem.date)
      if (!isNaN(d.getTime())) {
        const pad = (n: number) => String(n).padStart(2, '0')
        setRemDate(`${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}T${pad(d.getHours())}:${pad(d.getMinutes())}`)
      } else {
        setRemDate(String(rem.date).slice(0, 16))
      }
      setRemNote(rem.note || '')
    } else {
      setRemDate('')
      setRemNote('')
    }

    let mounted = true
    if (token && org?.id) {
      api.orgMembers(token, org.id)
        .then((list) => {
          if (mounted && Array.isArray(list)) setMembers(list)
        })
        .catch(() => {})
      if (!externalVendors || externalVendors.length === 0) {
        api.orderVendorList(token, org.id)
          .then((list) => {
            if (mounted && Array.isArray(list)) setLocalVendors(list)
          })
          .catch(() => {})
      }
      if (!nextOrderNoPreview) {
        api.projectList(token, org.id, false)
          .then((list) => {
            if (mounted && Array.isArray(list)) setFetchedNextOrd(predictNextOrderNumber(list))
          })
          .catch(() => {})
      }
    }
    return () => {
      mounted = false
    }
  }, [open, project, org?.id, token, wb, externalVendors, nextOrderNoPreview])

  const effectiveVendors = useMemo(
    () => [...(externalVendors || []), ...localVendors],
    [externalVendors, localVendors],
  )
  const colorOptions = useMemo(
    () => mergeOrderColorOptions(effectiveVendors, org?.id),
    [effectiveVendors, org?.id, colorRevision],
  )

  if (!open || !project) return null

  const handleSaveColor = async (colorName: string, showToast = true) => {
    await saveOrgOrderColorIfNew(token, org.id, colorName, colorOptions, (created) => {
      setLocalVendors((prev) => [...prev.filter((v) => v.id !== created.id), created])
      onVendorAdded?.(created)
    })
    setColorRevision((r) => r + 1)
    if (showToast) toast(`Saved color: ${colorName.trim()}`)
  }

  const handleDeleteColor = async (colorName: string) => {
    await deleteOrgOrderColor(token, org.id, colorName, effectiveVendors, (deletedId) => {
      setLocalVendors((prev) => prev.filter((v) => v.id !== deletedId))
      onVendorDeleted?.(deletedId)
    })
    setColorRevision((r) => r + 1)
    toast(`Deleted color: ${colorName.trim()}`)
  }

  const amounts = resolveQuotationAmounts({
    total: project.total ?? null,
    inputs: project.inputs,
    summary: project.summary,
  })
  const isAdminOrOwner = org?.role === 'owner' || org?.role === 'admin'
  const isNoGst = isSpecialDiscountProject(project)
  const qtnNo = project.summary?.client_info?.qtn_no || project.name || '—'
  const clientName = project.summary?.client_info?.buyer_name || project.summary?.client_name || '—'

  const sharedStaff = resolveSharedStaffNames(
    getEffectiveProjectSharedWith(project as any, getSavedClients(org.id)),
    members,
  )

  const peopleOptions = Array.from(
    new Set([
      ...members.map((m) => m.username).filter(Boolean),
      ...sharedStaff.names,
      ...(project.created_by ? [project.created_by] : []),
      ...(draft.assigned_to ? [draft.assigned_to] : []),
    ]),
  ).sort()

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault()
    setSubmitting(true)
    try {
      const nowIso = new Date().toISOString()
      const typedAdvance = Math.max(0, Math.round(Number(advanceInput) || 0))
      const cleanBodyColor = (draft.body_color || '').trim()
      const cleanTrolleyColor = (draft.trolley_color || '').trim()
      const cleanDriveColor = (draft.drive_color || '').trim()
      const cleanOrderNo = isAdminOrOwner ? (draft.order_no || '').trim() : (draft.order_no || '')
      await Promise.all([
        cleanBodyColor ? handleSaveColor(cleanBodyColor, false) : Promise.resolve(),
        cleanTrolleyColor ? handleSaveColor(cleanTrolleyColor, false) : Promise.resolve(),
        cleanDriveColor ? handleSaveColor(cleanDriveColor, false) : Promise.resolve(),
      ])
      let updatedDraft: OrderDetails = {
        ...draft,
        ...(isAdminOrOwner ? { order_no: cleanOrderNo } : {}),
        body_color: cleanBodyColor,
        trolley_color: cleanTrolleyColor,
        drive_color: cleanDriveColor,
        color: formatOrderColorSummary(draft),
        order_date: draft.order_date || nowIso.slice(0, 10),
        pending_at: draft.pending_at || nowIso,
        without_bill: isNoGst,
      }
      if (typedAdvance > 0 && (!updatedDraft.payments || updatedDraft.payments.length === 0)) {
        updatedDraft = addOrderPayment(updatedDraft, typedAdvance, 'Advance received', actorUsername || undefined, updatedDraft.order_date)
      } else if (advanceInput !== '' && (!updatedDraft.payments || updatedDraft.payments.length === 0)) {
        updatedDraft.paid_amount = typedAdvance
      }
      if (actorUsername) {
        updatedDraft = recordOrderChange(updatedDraft, actorUsername, 'Moved quotation to Pending Order')
      }
      const nextRem = remDate
        ? { date: new Date(remDate).toISOString(), note: remNote.trim() || 'Follow up on Pending Order', dismissed: false }
        : (project.summary?.reminder || null)
      await onConfirm(updatedDraft, nextRem)
    } finally {
      setSubmitting(false)
    }
  }

  const busy = saving || submitting
  const fallbackOrdLabel = nextOrderNoPreview || fetchedNextOrd || 'ORD-0240'
  const effectiveOrdDisplay = draft.order_no?.trim() || `${fallbackOrdLabel} (Auto)`

  return (
    <div className="overlay" onMouseDown={() => !busy && onCancel()}>
      <div
        className="dialog"
        role="dialog"
        aria-label="Move to Pending Order"
        onMouseDown={(e) => e.stopPropagation()}
        style={{ maxWidth: 560, width: '94vw' }}
      >
        <div className="dialog-header" style={{ paddingBottom: 10 }}>
          <div>
            <div style={{ display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}>
              <h3 style={{ margin: 0, fontSize: 16 }}>Move to Pending Order</h3>
              <span
                className="font-mono"
                style={{
                  fontSize: 11.5,
                  fontWeight: 700,
                  padding: '2px 8px',
                  borderRadius: 999,
                  background: '#eff6ff',
                  color: '#1d4ed8',
                  border: '1px solid #bfdbfe',
                }}
              >
                {effectiveOrdDisplay}
              </span>
            </div>
            <span className="tiny muted">Fill / verify order details for production tracking</span>
          </div>
          <button
            type="button"
            className="btn ghost sm"
            disabled={busy}
            onClick={onCancel}
            aria-label="Close modal"
          >
            ✕
          </button>
        </div>

        <form onSubmit={handleSubmit}>
          <div className="dialog-body" style={{ padding: '12px 18px', display: 'flex', flexDirection: 'column', gap: 12 }}>
            {/* Read-Only Quotation Details (Locked from QTN) */}
            <div
              style={{
                display: 'grid',
                gridTemplateColumns: 'repeat(auto-fit, minmax(120px, 1fr))',
                gap: 8,
                padding: '10px 12px',
                borderRadius: 6,
                background: '#f8fafc',
                border: '1px solid #e2e8f0',
                fontSize: 12,
              }}
            >
              <div>
                <div className="tiny muted">Order No</div>
                <strong className="font-mono" style={{ color: draft.order_no?.trim() ? '#0f172a' : '#1d4ed8' }}>
                  {effectiveOrdDisplay}
                </strong>
              </div>
              <div>
                <div className="tiny muted">QTN No</div>
                <strong style={{ color: '#0f172a', wordBreak: 'break-word' }}>{qtnNo}</strong>
              </div>
              <div>
                <div className="tiny muted">Client Name</div>
                <strong style={{ color: '#0f172a', wordBreak: 'break-word' }}>{clientName}</strong>
              </div>
              <div>
                <div className="tiny muted">Height (From QTN)</div>
                <strong style={{ color: '#0f172a', wordBreak: 'break-word' }}>{draft.height_display || '—'}</strong>
              </div>
              <div>
                <div className="tiny muted">Body Total (From QTN)</div>
                <strong className="font-mono" style={{ color: '#0f172a' }}>{draft.body_total ?? 0}</strong>
              </div>
              <div style={{ textAlign: 'right' }}>
                <div className="tiny muted">Amount</div>
                <strong className="font-mono" style={{ color: '#0f766e' }}>{inr(amounts.withGst)}</strong>
                {Number(advanceInput) > 0 && (
                  <div className="tiny font-mono" style={{ color: '#475569' }}>
                    Bal: {inr(Math.round((amounts.withGst || 0) - Math.max(0, Number(advanceInput) || 0)))}
                  </div>
                )}
              </div>
            </div>

            {/* Editable Fields */}
            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 10 }}>
              {isAdminOrOwner && (
                <label className="tiny font-bold" style={{ gridColumn: '1 / -1' }}>
                  <span style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 8, flexWrap: 'wrap' }}>
                    <span>Order No (Optional)</span>
                    {!draft.order_no?.trim() && (
                      <button
                        type="button"
                        className="btn ghost xs font-mono"
                        onClick={() => setDraft((d) => ({ ...d, order_no: fallbackOrdLabel }))}
                        style={{ color: '#1d4ed8', fontWeight: 700, padding: '1px 6px' }}
                      >
                        Use {fallbackOrdLabel}
                      </button>
                    )}
                  </span>
                  <input
                    type="text"
                    className="input sm font-mono"
                    placeholder={`Auto on Start Mfg (${fallbackOrdLabel}) or enter Order No (e.g. ORD-0245)`}
                    value={draft.order_no || ''}
                    onChange={(e) => setDraft((d) => ({ ...d, order_no: e.target.value }))}
                    style={{ width: '100%', marginTop: 3 }}
                  />
                </label>
              )}

              <label className="tiny font-bold">
                Date
                <input
                  type="date"
                  className="input sm"
                  value={draft.order_date || ''}
                  onChange={(e) => setDraft((d) => ({ ...d, order_date: e.target.value }))}
                  required
                  style={{ width: '100%', marginTop: 3 }}
                />
              </label>

              <label className="tiny font-bold">
                Assigned Person
                <select
                  className="select-input compact"
                  value={draft.assigned_to || ''}
                  onChange={(e) => setDraft((d) => ({ ...d, assigned_to: e.target.value }))}
                  style={{ width: '100%', marginTop: 3 }}
                >
                  <option value="">Select Person...</option>
                  {peopleOptions.map((u) => (
                    <option key={u} value={u}>{u}</option>
                  ))}
                </select>
                {sharedStaff.label && (
                  <span className="tiny" style={{ display: 'block', color: '#2563eb', fontWeight: 500, marginTop: 2 }}>
                    Shared with: {sharedStaff.label}
                  </span>
                )}
              </label>

              <label className="tiny font-bold">
                PI (Optional)
                <input
                  type="text"
                  className="input sm"
                  placeholder="Proforma Invoice No"
                  value={draft.pi_no || ''}
                  onChange={(e) => setDraft((d) => ({ ...d, pi_no: e.target.value }))}
                  style={{ width: '100%', marginTop: 3 }}
                />
              </label>

              <label className="tiny font-bold">
                PO (Optional)
                <input
                  type="text"
                  className="input sm"
                  placeholder="Purchase Order No"
                  value={draft.po_no || ''}
                  onChange={(e) => setDraft((d) => ({ ...d, po_no: e.target.value }))}
                  style={{ width: '100%', marginTop: 3 }}
                />
              </label>

              <div style={{ gridColumn: '1 / -1', display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(150px, 1fr))', gap: 10 }}>
                <ColorComboField
                  label="Body Color"
                  value={draft.body_color || ''}
                  placeholder="e.g. RAL 7035 STR"
                  colorOptions={colorOptions}
                  disabled={busy}
                  onChange={(val) => setDraft((d) => ({ ...d, body_color: val, color: formatOrderColorSummary({ ...d, body_color: val }) }))}
                  onSaveColor={(c) => handleSaveColor(c, true)}
                  onDeleteColor={(c) => handleDeleteColor(c)}
                />
                <ColorComboField
                  label="Trolley Color"
                  value={draft.trolley_color || ''}
                  placeholder="e.g. RAL 7032 STR"
                  colorOptions={colorOptions}
                  disabled={busy}
                  onChange={(val) => setDraft((d) => ({ ...d, trolley_color: val, color: formatOrderColorSummary({ ...d, trolley_color: val }) }))}
                  onSaveColor={(c) => handleSaveColor(c, true)}
                  onDeleteColor={(c) => handleDeleteColor(c)}
                />
                <ColorComboField
                  label="Drive Color"
                  value={draft.drive_color || ''}
                  placeholder="e.g. Blue & Grey"
                  colorOptions={colorOptions}
                  disabled={busy}
                  onChange={(val) => setDraft((d) => ({ ...d, drive_color: val, color: formatOrderColorSummary({ ...d, drive_color: val }) }))}
                  onSaveColor={(c) => handleSaveColor(c, true)}
                  onDeleteColor={(c) => handleDeleteColor(c)}
                />
              </div>

              <label className="tiny font-bold">
                Paid / Minus Amount (₹, Optional)
                <input
                  type="number"
                  min={0}
                  className="input sm font-mono"
                  placeholder="e.g. 50000 advance paid"
                  value={advanceInput}
                  onChange={(e) => setAdvanceInput(e.target.value)}
                  style={{ width: '100%', marginTop: 3 }}
                />
              </label>

              <label className="tiny font-bold">
                Reminder Date &amp; Time (Optional)
                <input
                  type="datetime-local"
                  className="input sm"
                  value={remDate}
                  onChange={(e) => setRemDate(e.target.value)}
                  style={{ width: '100%', marginTop: 3 }}
                />
              </label>

              <label className="tiny font-bold">
                Reminder Note
                <input
                  type="text"
                  className="input sm"
                  placeholder="Follow-up reminder note..."
                  value={remNote}
                  onChange={(e) => setRemNote(e.target.value)}
                  style={{ width: '100%', marginTop: 3 }}
                />
              </label>
            </div>
          </div>

          <div className="dialog-footer" style={{ padding: '10px 18px' }}>
            <button type="button" className="btn ghost sm" disabled={busy} onClick={onCancel}>
              Cancel
            </button>
            <button type="submit" className="btn primary sm" disabled={busy}>
              {busy ? <Spinner size={14} /> : null} Save Pending Order
            </button>
          </div>
        </form>
      </div>
    </div>
  )
}
