import React, { useEffect, useMemo, useState } from 'react'
import { Member, OrderVendor, OrderVendorKind, Org, Project, api } from '../../lib/api'
import { Workbook } from '../../lib/engine'
import { inr, resolveQuotationAmounts } from '../../lib/format'
import {
  addCustomFloorTask,
  addOrderPayment,
  computeOrderFinancials,
  formatOrderColorSummary,
  isSpecialDiscountProject,
  normalizeOrderDetails,
  OrderDetails,
} from '../../lib/orderWorkflow'
import { mergeOrderColorOptions, saveOrgOrderColorIfNew } from '../../lib/orderColors'
import { getEffectiveProjectSharedWith, getSavedClients, resolveSharedStaffNames } from '../../lib/clientDirectory'
import { Spinner, useUI } from '../ui'
import { ColorComboField } from './ColorComboField'

interface Props {
  open: boolean
  project: Project | null
  org: Org
  token: string
  actorUsername?: string
  wb?: Workbook | null
  members: Member[]
  vendors: OrderVendor[]
  saving?: boolean
  onVendorAdded: (vendor: OrderVendor) => void
  onCancel: () => void
  onConfirm: (orderDetails: OrderDetails) => Promise<void> | void
}

export function ManufacturingStartModal({
  open,
  project,
  org,
  token,
  actorUsername,
  wb,
  members,
  vendors,
  saving = false,
  onVendorAdded,
  onCancel,
  onConfirm,
}: Props) {
  const { toast } = useUI()
  const [draft, setDraft] = useState<OrderDetails>({})
  const [customTaskText, setCustomTaskText] = useState('')
  const [extraPaymentInput, setExtraPaymentInput] = useState('')
  const [extraPaymentNote, setExtraPaymentNote] = useState('')
  const [inlineAddKind, setInlineAddKind] = useState<OrderVendorKind | null>(null)
  const [inlineVendorName, setInlineVendorName] = useState('')
  const [inlineVendorPhone, setInlineVendorPhone] = useState('')
  const [addingVendor, setAddingVendor] = useState(false)
  const [submitting, setSubmitting] = useState(false)

  useEffect(() => {
    if (!open || !project) return
    const od = normalizeOrderDetails(project, wb)
    setDraft(od)
    setCustomTaskText('')
    setExtraPaymentInput('')
    setExtraPaymentNote('')
    setInlineAddKind(null)
    setInlineVendorName('')
    setInlineVendorPhone('')
  }, [open, project, wb])

  const colorOptions = useMemo(
    () => mergeOrderColorOptions(vendors, org?.id),
    [vendors, org?.id],
  )

  if (!open || !project) return null

  const handleSaveColor = async (colorName: string, showToast = true) => {
    await saveOrgOrderColorIfNew(token, org.id, colorName, colorOptions, onVendorAdded)
    if (showToast) toast(`Saved color: ${colorName.trim()}`)
  }

  const fitters = vendors.filter((v) => v.kind === 'fitter')
  const transporters = vendors.filter((v) => v.kind === 'transporter')
  const amounts = resolveQuotationAmounts(project)
  const isNoGst = isSpecialDiscountProject(project)
  const qtnNo = project.summary?.client_info?.qtn_no || project.name || '—'
  const clientName = project.summary?.client_info?.buyer_name || project.summary?.client_name || '—'

  const sharedStaff = resolveSharedStaffNames(
    getEffectiveProjectSharedWith(project, getSavedClients(org.id)),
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

  const handleSaveInlineVendor = async () => {
    if (!inlineAddKind) return
    const clean = inlineVendorName.trim()
    if (!clean) {
      toast('Enter a name first', 'err')
      return
    }
    setAddingVendor(true)
    try {
      const created = await api.orderVendorUpsert(
        token,
        org.id,
        inlineAddKind,
        clean,
        inlineVendorPhone.trim(),
      )
      onVendorAdded(created)
      if (inlineAddKind === 'fitter') {
        setDraft((d) => ({ ...d, fitter_id: created.id, fitter_name: created.name }))
      } else {
        setDraft((d) => ({ ...d, transporter_id: created.id, transporter_name: created.name }))
      }
      setInlineAddKind(null)
      setInlineVendorName('')
      setInlineVendorPhone('')
      toast(`Added ${created.name}`)
    } catch (e: any) {
      toast(e?.message || 'Failed to add entry', 'err')
    } finally {
      setAddingVendor(false)
    }
  }

  const handleAddTask = () => {
    const clean = customTaskText.trim()
    if (!clean) return
    setDraft((d) => addCustomFloorTask(d, clean))
    setCustomTaskText('')
  }

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault()
    setSubmitting(true)
    try {
      const matchedFitter = fitters.find((f) => f.id === draft.fitter_id)
      const matchedTrans = transporters.find((t) => t.id === draft.transporter_id)
      const cleanBodyColor = (draft.body_color || '').trim()
      const cleanTrolleyColor = (draft.trolley_color || '').trim()
      const cleanDriveColor = (draft.drive_color || '').trim()
      const cleanOrderNo = (draft.order_no || '').trim()
      await Promise.all([
        cleanBodyColor ? handleSaveColor(cleanBodyColor, false) : Promise.resolve(),
        cleanTrolleyColor ? handleSaveColor(cleanTrolleyColor, false) : Promise.resolve(),
        cleanDriveColor ? handleSaveColor(cleanDriveColor, false) : Promise.resolve(),
      ])
      let finalDetails: OrderDetails = {
        ...draft,
        order_no: cleanOrderNo,
        body_color: cleanBodyColor,
        trolley_color: cleanTrolleyColor,
        drive_color: cleanDriveColor,
        color: formatOrderColorSummary(draft),
        fitter_name: matchedFitter?.name || draft.fitter_name || '',
        transporter_name: matchedTrans?.name || draft.transporter_name || '',
        without_bill: isNoGst,
      }
      const addPayAmt = Math.max(0, Math.round(Number(extraPaymentInput) || 0))
      if (addPayAmt > 0) {
        finalDetails = addOrderPayment(finalDetails, addPayAmt, extraPaymentNote || 'Payment received', actorUsername || undefined)
      }
      await onConfirm(finalDetails)
    } finally {
      setSubmitting(false)
    }
  }

  const busy = saving || submitting

  return (
    <div className="overlay" onMouseDown={() => !busy && onCancel()}>
      <div
        className="dialog"
        role="dialog"
        aria-label="Start Manufacturing"
        onMouseDown={(e) => e.stopPropagation()}
        style={{ maxWidth: 620, width: '95vw', maxHeight: '90vh', overflowY: 'auto' }}
      >
        <div className="dialog-header" style={{ paddingBottom: 10 }}>
          <div>
            <h3 style={{ margin: 0, fontSize: 16 }}>Start Manufacturing</h3>
            <span className="tiny muted">
              Enter a custom Order No or leave blank to auto-assign next ORD, then start production
            </span>
          </div>
          <button type="button" className="btn ghost sm" disabled={busy} onClick={onCancel} aria-label="Close modal">
            ✕
          </button>
        </div>

        <form onSubmit={handleSubmit}>
          <div className="dialog-body" style={{ padding: '12px 18px', display: 'flex', flexDirection: 'column', gap: 12 }}>
            {/* Read-Only Quotation & Order Context Bar */}
            <div
              style={{
                display: 'grid',
                gridTemplateColumns: 'repeat(auto-fit, minmax(110px, 1fr))',
                gap: 8,
                padding: '9px 12px',
                borderRadius: 6,
                background: '#f8fafc',
                border: '1px solid #e2e8f0',
                fontSize: 12,
              }}
            >
              <div>
                <div className="tiny muted">Order No</div>
                <strong className="font-mono" style={{ color: '#0f172a' }}>
                  {draft.order_no?.trim() || 'Auto (Next ORD)'}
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
                {(() => {
                  const fin = computeOrderFinancials(project, draft)
                  const typedPay = Math.max(0, Math.round(Number(extraPaymentInput) || 0))
                  const bal = fin.balanceAmount - typedPay
                  if (fin.paidAmount > 0 || typedPay > 0) {
                    return (
                      <div className="tiny font-mono" style={{ color: '#475569' }}>
                        Bal: {inr(bal)}
                      </div>
                    )
                  }
                  return null
                })()}
              </div>
            </div>

            {/* Editable Fields Grid */}
            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 10 }}>
              <label className="tiny font-bold" style={{ gridColumn: '1 / -1' }}>
                Order No (Optional — Leave blank for auto ORD)
                <input
                  type="text"
                  className="input sm font-mono"
                  placeholder="Auto (Next ORD) or enter custom Order No (e.g. ORD-0105)"
                  value={draft.order_no || ''}
                  onChange={(e) => setDraft((d) => ({ ...d, order_no: e.target.value }))}
                  style={{ width: '100%', marginTop: 3 }}
                />
              </label>

              <label className="tiny font-bold">
                PI No (Optional)
                <input
                  type="text"
                  className="input sm"
                  placeholder="From Pending Order"
                  value={draft.pi_no || ''}
                  onChange={(e) => setDraft((d) => ({ ...d, pi_no: e.target.value }))}
                  style={{ width: '100%', marginTop: 3 }}
                />
              </label>

              <label className="tiny font-bold">
                PO No (Optional)
                <input
                  type="text"
                  className="input sm"
                  placeholder="From Pending Order"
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
                />
                <ColorComboField
                  label="Trolley Color"
                  value={draft.trolley_color || ''}
                  placeholder="e.g. RAL 7032 STR"
                  colorOptions={colorOptions}
                  disabled={busy}
                  onChange={(val) => setDraft((d) => ({ ...d, trolley_color: val, color: formatOrderColorSummary({ ...d, trolley_color: val }) }))}
                  onSaveColor={(c) => handleSaveColor(c, true)}
                />
                <ColorComboField
                  label="Drive Color"
                  value={draft.drive_color || ''}
                  placeholder="e.g. Blue & Grey"
                  colorOptions={colorOptions}
                  disabled={busy}
                  onChange={(val) => setDraft((d) => ({ ...d, drive_color: val, color: formatOrderColorSummary({ ...d, drive_color: val }) }))}
                  onSaveColor={(c) => handleSaveColor(c, true)}
                />
              </div>

              <label className="tiny font-bold">
                Assigned Person
                <select
                  className="select-input compact"
                  value={draft.assigned_to || ''}
                  onChange={(e) => setDraft((d) => ({ ...d, assigned_to: e.target.value }))}
                  style={{ width: '100%', marginTop: 3 }}
                >
                  <option value="">Select Person...</option>
                  {peopleOptions.map((u) => <option key={u} value={u}>{u}</option>)}
                </select>
                {sharedStaff.label && (
                  <span className="tiny" style={{ display: 'block', color: '#2563eb', fontWeight: 500, marginTop: 2 }}>
                    Shared with: {sharedStaff.label}
                  </span>
                )}
              </label>

              {/* Installation Fitter Dropdown + Inline Add */}
              <div>
                <div className="row between" style={{ marginBottom: 3 }}>
                  <span className="tiny font-bold">Installation Fitter</span>
                  <button
                    type="button"
                    className="btn ghost xs"
                    onClick={() => setInlineAddKind(inlineAddKind === 'fitter' ? null : 'fitter')}
                  >
                    + Add New
                  </button>
                </div>
                <select
                  className="select-input compact"
                  value={draft.fitter_id || ''}
                  onChange={(e) => {
                    const id = e.target.value
                    const f = fitters.find((x) => x.id === id)
                    setDraft((d) => ({ ...d, fitter_id: id, fitter_name: f?.name || '' }))
                  }}
                  style={{ width: '100%' }}
                >
                  <option value="">Select Fitter...</option>
                  {fitters.map((f) => <option key={f.id} value={f.id}>{f.name}</option>)}
                </select>
              </div>

              {/* Transportation Dropdown + Inline Add */}
              <div>
                <div className="row between" style={{ marginBottom: 3 }}>
                  <span className="tiny font-bold">Transportation</span>
                  <button
                    type="button"
                    className="btn ghost xs"
                    onClick={() => setInlineAddKind(inlineAddKind === 'transporter' ? null : 'transporter')}
                  >
                    + Add New
                  </button>
                </div>
                <select
                  className="select-input compact"
                  value={draft.transporter_id || ''}
                  onChange={(e) => {
                    const id = e.target.value
                    const t = transporters.find((x) => x.id === id)
                    setDraft((d) => ({ ...d, transporter_id: id, transporter_name: t?.name || '' }))
                  }}
                  style={{ width: '100%' }}
                >
                  <option value="">Select Transporter...</option>
                  {transporters.map((t) => <option key={t.id} value={t.id}>{t.name}</option>)}
                </select>
              </div>

              {/* Inline Add Fitter/Transporter Drawer */}
              {inlineAddKind && (
                <div
                  style={{
                    gridColumn: '1 / -1',
                    padding: '8px 10px',
                    borderRadius: 6,
                    background: '#f8fafc',
                    border: '1px solid #e2e8f0',
                    display: 'flex',
                    alignItems: 'center',
                    gap: 6,
                    flexWrap: 'wrap',
                  }}
                >
                  <strong style={{ fontSize: 11.5 }}>
                    New {inlineAddKind === 'fitter' ? 'Fitter' : 'Transporter'}:
                  </strong>
                  <input
                    type="text"
                    className="input sm"
                    placeholder="Name *"
                    value={inlineVendorName}
                    onChange={(e) => setInlineVendorName(e.target.value)}
                    style={{ flex: 1, minWidth: 140 }}
                  />
                  <input
                    type="text"
                    className="input sm"
                    placeholder="Phone (Optional)"
                    value={inlineVendorPhone}
                    onChange={(e) => setInlineVendorPhone(e.target.value)}
                    style={{ width: 130 }}
                  />
                  <button
                    type="button"
                    className="btn primary sm"
                    disabled={addingVendor}
                    onClick={handleSaveInlineVendor}
                  >
                    {addingVendor ? '...' : 'Save'}
                  </button>
                  <button
                    type="button"
                    className="btn ghost sm"
                    onClick={() => setInlineAddKind(null)}
                  >
                    Cancel
                  </button>
                </div>
              )}

              <label className="tiny font-bold">
                Minus / Received Payment (₹, Optional)
                <input
                  type="number"
                  min={0}
                  className="input sm font-mono"
                  placeholder="e.g. 50000"
                  value={extraPaymentInput}
                  onChange={(e) => setExtraPaymentInput(e.target.value)}
                  style={{ width: '100%', marginTop: 3 }}
                />
              </label>

              <label className="tiny font-bold">
                Payment Note
                <input
                  type="text"
                  className="input sm"
                  placeholder="e.g. Advance / Bank transfer"
                  value={extraPaymentNote}
                  onChange={(e) => setExtraPaymentNote(e.target.value)}
                  style={{ width: '100%', marginTop: 3 }}
                />
              </label>

              <label className="tiny font-bold" style={{ gridColumn: '1 / -1' }}>
                Special Notes
                <textarea
                  rows={2}
                  className="input sm"
                  placeholder="Floor fabrication instructions, packaging, lock type, delivery note..."
                  value={draft.special_notes || ''}
                  onChange={(e) => setDraft((d) => ({ ...d, special_notes: e.target.value }))}
                  style={{ width: '100%', marginTop: 3 }}
                />
              </label>

              {/* Floor Tasks Preview & Add Custom */}
              <div style={{ gridColumn: '1 / -1', paddingTop: 4 }}>
                <div className="tiny font-bold" style={{ marginBottom: 4 }}>
                  Production Floor Tasks ({(draft.tasks || []).length} steps — auto-Ready when all ticked)
                </div>
                <div style={{ display: 'flex', flexWrap: 'wrap', gap: 5, marginBottom: 6 }}>
                  {(draft.tasks || []).map((t) => (
                    <span
                      key={t.id}
                      style={{
                        fontSize: 11,
                        padding: '2px 8px',
                        borderRadius: 999,
                        background: '#f1f5f9',
                        border: '1px solid #e2e8f0',
                        color: '#334155',
                      }}
                    >
                      {t.title}
                    </span>
                  ))}
                </div>
                <div className="row gap">
                  <input
                    type="text"
                    className="input sm"
                    placeholder="Add extra floor task before starting (optional)..."
                    value={customTaskText}
                    onChange={(e) => setCustomTaskText(e.target.value)}
                    style={{ flex: 1 }}
                  />
                  <button type="button" className="btn ghost sm" onClick={handleAddTask}>
                    + Add Task
                  </button>
                </div>
              </div>
            </div>
          </div>

          <div className="dialog-footer" style={{ padding: '10px 18px' }}>
            <button type="button" className="btn ghost sm" disabled={busy} onClick={onCancel}>
              Cancel
            </button>
            <button type="submit" className="btn primary sm" disabled={busy}>
              {busy ? <Spinner size={14} /> : null} Confirm &amp; Start Manufacturing
            </button>
          </div>
        </form>
      </div>
    </div>
  )
}
