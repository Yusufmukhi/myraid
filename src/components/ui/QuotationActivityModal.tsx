import React, { useEffect, useState } from 'react'
import { ActivityItem, api, Member, Org, Session } from '../../lib/api'
import { inr, resolveQuotationAmounts, timeAgo } from '../../lib/format'
import { cleanDiffText } from '../../lib/revision'
import { formatAuditDevice, formatAuditNetwork } from '../../lib/clientInfo'
import { Icon, Spinner } from '../ui'

interface QuotationActivityModalProps {
  open: boolean
  onClose: () => void
  session: Session
  org: Org
  projectId: string
  projectName?: string
}

function formatActionLabel(action: string): { label: string; bg: string; color: string; border: string } {
  const a = String(action || '').toLowerCase()
  if (a.includes('create') || a.includes('revise')) {
    return { label: a.includes('revise') ? 'Revised' : 'Created', bg: '#eff6ff', color: '#1d4ed8', border: '#bfdbfe' }
  }
  if (a.includes('share')) {
    return { label: 'Shared', bg: '#f0fdf4', color: '#15803d', border: '#bbf7d0' }
  }
  if (a.includes('discount') || a.includes('approv')) {
    return { label: 'Approval', bg: '#fffbeb', color: '#b45309', border: '#fde68a' }
  }
  if (a === 'pdf_downloaded' || a === 'excel_downloaded' || a.includes('download')) {
    return { label: a.includes('excel') ? 'Excel Download' : 'PDF Download', bg: '#ecfdf5', color: '#047857', border: '#a7f3d0' }
  }
  if (a.includes('pdf') || a.includes('quotation')) {
    return { label: 'PDF Edit', bg: '#fdf4ff', color: '#7e22ce', border: '#e9d5ff' }
  }
  if (a.includes('delete') || a.includes('archive')) {
    return { label: 'Archived', bg: '#fef2f2', color: '#b91c1c', border: '#fecaca' }
  }
  return { label: 'Updated', bg: '#f8fafc', color: '#334155', border: '#cbd5e1' }
}

export function QuotationActivityModal({
  open,
  onClose,
  session,
  org,
  projectId,
  projectName,
}: QuotationActivityModalProps) {
  const [loading, setLoading] = useState(false)
  const [error, setError] = useState<string | null>(null)
  const [items, setItems] = useState<ActivityItem[]>([])
  const [members, setMembers] = useState<Member[]>([])

  const loadLogs = async () => {
    if (!session?.token || !org?.id || !projectId) return
    try {
      setLoading(true)
      setError(null)
      const [allLogs, memberList] = await Promise.all([
        api.activityList(session.token, org.id, 500),
        api.orgMembers(session.token, org.id).catch(() => []),
      ])
      setMembers(Array.isArray(memberList) ? memberList : [])
      const targetId = String(projectId).trim().toLowerCase()
      const filtered = (Array.isArray(allLogs) ? allLogs : []).filter((log) => {
        const pid = String(log.project_id || log.details?.project_id || log.details?.entity_id || '').trim().toLowerCase()
        if (pid && pid === targetId) return true
        if (projectName && log.details?.name && String(log.details.name).trim().toLowerCase() === projectName.trim().toLowerCase()) {
          return true
        }
        return false
      })
      setItems(filtered)
    } catch (err: any) {
      setError(err?.message || 'Could not load activity log for this quotation')
    } finally {
      setLoading(false)
    }
  }

  useEffect(() => {
    if (open) {
      loadLogs()
    }
  }, [open, projectId, org?.id])

  useEffect(() => {
    if (!open) return
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose()
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [open, onClose])

  if (!open) return null

  const memberNameMap = new Map<string, string>()
  for (const m of members) {
    if (m.username) memberNameMap.set(m.username.toLowerCase(), (m as any).name || m.username)
    if (m.id) memberNameMap.set(String(m.id).toLowerCase(), (m as any).name || m.username)
  }

  return (
    <div
      className="overlay"
      onMouseDown={onClose}
      style={{ zIndex: 1200 }}
    >
      <div
        className="dialog"
        role="dialog"
        aria-label="Quotation Activity Log"
        onMouseDown={(e) => e.stopPropagation()}
        style={{
          width: 'min(760px, 94vw)',
          maxHeight: '84vh',
          display: 'flex',
          flexDirection: 'column',
          padding: 0,
          overflow: 'hidden',
        }}
      >
        {/* Modal Header */}
        <div
          style={{
            display: 'flex',
            justifyContent: 'space-between',
            alignItems: 'center',
            padding: '14px 18px',
            borderBottom: '1px solid #e2e8f0',
            background: '#f8fafc',
          }}
        >
          <div>
            <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
              <span style={{ fontSize: 16 }}>📜</span>
              <h3 style={{ margin: 0, fontSize: 15, fontWeight: 700, color: '#0f172a' }}>
                Quotation Activity Log
              </h3>
              <span className="chip sm" style={{ fontSize: 10.5 }}>
                {items.length} event{items.length === 1 ? '' : 's'}
              </span>
            </div>
            <div className="tiny muted" style={{ marginTop: 2 }}>
              {projectName || `Quotation ${projectId.slice(0, 8)}`}
            </div>
          </div>

          <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
            <button
              type="button"
              className="btn ghost xs"
              onClick={loadLogs}
              disabled={loading}
              style={{ height: 28, padding: '0 10px', fontSize: 11.5 }}
              title="Refresh activity log"
            >
              {Icon.refresh} Refresh
            </button>
            <button
              type="button"
              className="btn ghost xs"
              onClick={onClose}
              style={{ height: 28, width: 28, padding: 0, fontSize: 14 }}
              title="Close (Esc)"
            >
              ✕
            </button>
          </div>
        </div>

        {/* Body */}
        <div style={{ padding: '14px 18px', overflowY: 'auto', flex: 1 }}>
          {loading ? (
            <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'center', gap: 10, padding: '36px 0', color: '#64748b' }}>
              <Spinner size={18} />
              <span>Loading quotation history…</span>
            </div>
          ) : error ? (
            <div style={{ padding: '16px', background: '#fef2f2', border: '1px solid #fecaca', borderRadius: 8, color: '#b91c1c', fontSize: 12.5 }}>
              {error}
            </div>
          ) : items.length === 0 ? (
            <div style={{ padding: '36px 16px', textAlign: 'center', color: '#64748b', fontSize: 13 }}>
              No recorded activity events for this quotation yet.
            </div>
          ) : (
            <div style={{ display: 'flex', flexDirection: 'column', gap: 10 }}>
              {items.map((item) => {
                const badge = formatActionLabel(item.action)
                const actorKey = String(item.user_name || item.details?.actor || 'System')
                const actorDisplay = memberNameMap.get(actorKey.toLowerCase()) || actorKey
                const noteText = item.details?.note ? cleanDiffText(String(item.details.note)) : ''
                const downloadDetails: string[] = []
                if (item.action === 'pdf_downloaded' || item.action === 'excel_downloaded') {
                  if (item.details?.what) downloadDetails.push(`Downloaded: ${item.details.what}`)
                  if (item.details?.file_name) downloadDetails.push(`File: ${item.details.file_name}`)
                  if (item.details?.buyer_name) downloadDetails.push(`Buyer: ${item.details.buyer_name}`)
                  if (item.details?.method) downloadDetails.push(`Method: ${String(item.details.method).replace(/_/g, ' ')}`)
                }
                const changesArr: string[] = Array.isArray(item.details?.changes) && item.details.changes.length > 0
                  ? item.details.changes.map((c: any) => cleanDiffText(String(c)))
                  : downloadDetails.length > 0
                    ? downloadDetails
                    : noteText
                      ? noteText.split(';').map((s) => s.trim()).filter(Boolean)
                      : []
                const rawTotal = item.details?.total !== undefined ? Number(item.details.total) : 0
                const resolvedTotal = rawTotal > 0
                  ? resolveQuotationAmounts({ total: rawTotal, summary: item.details?.summary }).withGst
                  : 0
                const deviceInfo = formatAuditDevice(item.details?.user_agent || item.details?.device)
                const netInfo = item.details?.ip ? formatAuditNetwork(item.details.ip) : null

                return (
                  <div
                    key={item.id}
                    style={{
                      border: '1px solid #e2e8f0',
                      borderRadius: 10,
                      padding: '10px 14px',
                      background: '#ffffff',
                    }}
                  >
                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', gap: 10, flexWrap: 'wrap' }}>
                      <div style={{ display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}>
                        <span
                          style={{
                            fontSize: 10.5,
                            fontWeight: 700,
                            padding: '2px 8px',
                            borderRadius: 999,
                            background: badge.bg,
                            color: badge.color,
                            border: `1px solid ${badge.border}`,
                          }}
                        >
                          {badge.label}
                        </span>
                        <strong style={{ fontSize: 12.5, color: '#0f172a' }}>@{actorDisplay}</strong>
                        <span className="tiny muted">({item.action})</span>
                      </div>

                      <div style={{ textAlign: 'right' }}>
                        <div className="tiny" style={{ fontWeight: 600, color: '#334155' }}>
                          {timeAgo(item.created_at)}
                        </div>
                        <div className="tiny muted" style={{ fontSize: 10 }}>
                          {new Date(item.created_at).toLocaleString('en-IN', {
                            day: 'numeric',
                            month: 'short',
                            year: 'numeric',
                            hour: '2-digit',
                            minute: '2-digit',
                          })}
                        </div>
                      </div>
                    </div>

                    {changesArr.length > 0 && (
                      <ul style={{ margin: '8px 0 4px 16px', padding: 0, fontSize: 12, color: '#1e293b', lineHeight: 1.5 }}>
                        {changesArr.slice(0, 8).map((c, cIdx) => (
                          <li key={cIdx}>{c}</li>
                        ))}
                        {changesArr.length > 8 && (
                          <li className="muted tiny">+{changesArr.length - 8} more changes</li>
                        )}
                      </ul>
                    )}

                    <div
                      style={{
                        display: 'flex',
                        justifyContent: 'space-between',
                        alignItems: 'center',
                        marginTop: 6,
                        paddingTop: 6,
                        borderTop: '1px dashed #e2e8f0',
                        fontSize: 11,
                        color: '#64748b',
                        flexWrap: 'wrap',
                        gap: 8,
                      }}
                    >
                      <span>
                        {deviceInfo.icon} {deviceInfo.label}
                        {netInfo ? ` · ${netInfo.label}` : ''}
                      </span>
                      {resolvedTotal > 0 && (
                        <strong style={{ color: '#15803d', fontFamily: 'monospace' }}>
                          Total (Incl. GST): {inr(resolvedTotal)}
                        </strong>
                      )}
                    </div>
                  </div>
                )
              })}
            </div>
          )}
        </div>
      </div>
    </div>
  )
}
