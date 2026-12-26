import React, { useMemo, useState } from 'react'
import { OrgNotificationItem } from '../../lib/api'
import { timeAgo } from '../../lib/format'
import {
  getNotificationChanges,
  getNotificationHeadline,
  isNotificationUnread,
} from '../../lib/notifications'
import { Spinner } from '../ui'

interface Props {
  open: boolean
  loading?: boolean
  items: OrgNotificationItem[]
  seenAt: string | null
  dismissedIds: Set<string>
  isFloorOperator?: boolean
  userRole?: string
  focusProjectId?: string | null
  focusProjectName?: string | null
  onClearFocusProject?: () => void
  onRefresh: () => void
  onMarkAllRead: () => void
  onMarkOneRead: (id: string) => void
  onDeleteOne: (id: string) => void
  onDeleteAll: () => void
  onSelectNotification: (item: OrgNotificationItem) => void
  onClose: () => void
}

function roleBadgeLabel(rawRole?: string | null): string {
  const r = String(rawRole || '').trim().toLowerCase()
  if (r === 'owner') return 'Owner'
  if (r === 'admin') return 'Admin'
  if (r === 'office') return 'Office'
  if (r === 'viewer' || r === 'floor_operator') return 'Production'
  if (r === 'member') return 'Staff'
  return ''
}

export function NotificationsModal({
  open,
  loading = false,
  items,
  seenAt,
  dismissedIds,
  isFloorOperator = false,
  userRole,
  focusProjectId = null,
  focusProjectName = null,
  onClearFocusProject,
  onRefresh,
  onMarkAllRead,
  onMarkOneRead,
  onDeleteOne,
  onDeleteAll,
  onSelectNotification,
  onClose,
}: Props) {
  const [filterTab, setFilterTab] = useState<'unread' | 'all'>('all')
  const [confirmDeleteAll, setConfirmDeleteAll] = useState(false)

  const scopedItems = useMemo(() => {
    if (!focusProjectId) return items
    const target = focusProjectId.trim().toLowerCase()
    return items.filter((it) => String(it.project_id || '').trim().toLowerCase() === target)
  }, [items, focusProjectId])

  const nowMs = Date.now()
  const unreadItems = useMemo(
    () => scopedItems.filter((it) => isNotificationUnread(it, seenAt, dismissedIds, nowMs)),
    [scopedItems, seenAt, dismissedIds, nowMs],
  )

  const displayedItems = filterTab === 'unread' ? unreadItems : scopedItems

  if (!open) return null

  return (
    <div
      className="overlay"
      onMouseDown={() => {
        setConfirmDeleteAll(false)
        onClose()
      }}
    >
      <div
        className="dialog"
        role="dialog"
        aria-label="Change Notifications"
        onMouseDown={(e) => e.stopPropagation()}
        style={{
          maxWidth: 620,
          width: '95vw',
          padding: 0,
          overflow: 'hidden',
        }}
      >
        {/* Clean Single-Row Modal Header */}
        <div
          className="dialog-header"
          style={{
            padding: '14px 18px',
            borderBottom: '1px solid #e2e8f0',
            background: '#f8fafc',
            justifyContent: 'space-between',
          }}
        >
          <div style={{ minWidth: 0 }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}>
              <span style={{ fontSize: 16 }} aria-hidden="true">🔔</span>
              <h3 style={{ margin: 0, fontSize: 15.5, fontWeight: 700, color: '#0f172a' }}>
                {focusProjectId ? `Changes — ${focusProjectName || 'This Quotation'}` : 'Updates & Change Notifications'}
              </h3>
              {unreadItems.length > 0 && (
                <span
                  className="chip sm"
                  style={{
                    background: '#dc2626',
                    color: '#fff',
                    fontSize: 10.5,
                    fontWeight: 800,
                    padding: '2px 7px',
                    borderRadius: 999,
                  }}
                >
                  {unreadItems.length} new
                </span>
              )}
            </div>
            <div className="tiny muted" style={{ marginTop: 2 }}>
              {focusProjectId
                ? 'Updates made by teammates on this specific quotation'
                : isFloorOperator || userRole === 'viewer' || userRole === 'floor_operator'
                  ? 'Production updates on active Manufacturing & Ready orders (tasks, notes, reminders & specs)'
                  : userRole === 'office'
                    ? 'Order Pipeline updates (Manufacturing, Ready, Hold, Cancelled, Dispatched, PI/PO, Bill & Payments)'
                    : userRole === 'member'
                      ? 'Updates on your own, shared, and assigned quotations & orders'
                      : 'Changes made by teammates across quotations, orders, and floor tasks'}
            </div>
          </div>
          <button
            type="button"
            className="btn ghost sm"
            onClick={() => {
              setConfirmDeleteAll(false)
              onClose()
            }}
            aria-label="Close notifications"
            style={{ flexShrink: 0 }}
          >
            ✕
          </button>
        </div>

        {/* Dedicated Toolbar: Filters on Left, Actions + Separated Delete All on Right */}
        <div
          style={{
            padding: '10px 18px',
            borderBottom: '1px solid #f1f5f9',
            background: '#ffffff',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'space-between',
            gap: 8,
            flexWrap: 'wrap',
            flexShrink: 0,
          }}
        >
          <div style={{ display: 'flex', alignItems: 'center', gap: 6, flexWrap: 'wrap' }}>
            <button
              type="button"
              className={`btn xs ${filterTab === 'all' ? 'primary' : 'ghost'}`}
              onClick={() => setFilterTab('all')}
            >
              All ({scopedItems.length})
            </button>
            <button
              type="button"
              className={`btn xs ${filterTab === 'unread' ? 'primary' : 'ghost'}`}
              onClick={() => setFilterTab('unread')}
            >
              Unread ({unreadItems.length})
            </button>
            {focusProjectId && onClearFocusProject && (
              <button
                type="button"
                className="btn ghost xs"
                onClick={onClearFocusProject}
                style={{ color: '#1d4ed8', fontWeight: 600 }}
              >
                Show All Updates ({items.length})
              </button>
            )}
          </div>

          <div style={{ display: 'flex', alignItems: 'center', gap: 6, flexWrap: 'wrap' }}>
            <button
              type="button"
              className="btn ghost xs"
              onClick={onRefresh}
              disabled={loading}
              title="Refresh updates"
            >
              {loading ? <Spinner size={12} /> : '↻ Refresh'}
            </button>
            <button
              type="button"
              className="btn ghost xs"
              onClick={onMarkAllRead}
              disabled={unreadItems.length === 0}
              style={{
                color: unreadItems.length > 0 ? '#1d4ed8' : undefined,
                fontWeight: unreadItems.length > 0 ? 700 : 500,
              }}
              title={unreadItems.length === 0 ? 'All updates already marked as read' : 'Mark all updates as read'}
            >
              ✓ Mark all read
            </button>

            {scopedItems.length > 0 && !focusProjectId && (
              <div style={{ marginLeft: 4, paddingLeft: 8, borderLeft: '1px solid #e2e8f0', display: 'flex', alignItems: 'center', gap: 4 }}>
                {confirmDeleteAll ? (
                  <>
                    <button
                      type="button"
                      className="btn xs"
                      onClick={() => {
                        setConfirmDeleteAll(false)
                        onDeleteAll()
                      }}
                      style={{
                        background: '#dc2626',
                        color: '#ffffff',
                        borderColor: '#dc2626',
                        fontWeight: 700,
                      }}
                    >
                      Confirm Delete All
                    </button>
                    <button
                      type="button"
                      className="btn ghost xs"
                      onClick={() => setConfirmDeleteAll(false)}
                    >
                      Cancel
                    </button>
                  </>
                ) : (
                  <button
                    type="button"
                    className="btn ghost xs"
                    aria-label="Delete all notifications"
                    title="Delete all notifications"
                    onClick={() => setConfirmDeleteAll(true)}
                    style={{
                      color: '#dc2626',
                      borderColor: '#fecaca',
                      background: '#fef2f2',
                      fontWeight: 700,
                    }}
                  >
                    🗑 Delete All
                  </button>
                )}
              </div>
            )}
          </div>
        </div>

        {/* Scrollable Notifications List */}
        <div
          className="dialog-body"
          style={{
            padding: '12px 18px 18px',
            display: 'flex',
            flexDirection: 'column',
            gap: 10,
            background: '#f8fafc',
          }}
        >
          {loading && scopedItems.length === 0 ? (
            <div style={{ padding: '36px 16px', textAlign: 'center', color: '#64748b' }}>
              <Spinner /> Loading updates…
            </div>
          ) : displayedItems.length === 0 ? (
            <div
              style={{
                padding: '30px 18px',
                textAlign: 'center',
                background: '#ffffff',
                borderRadius: 10,
                border: '1px dashed #cbd5e1',
              }}
            >
              <div style={{ fontSize: 24, marginBottom: 6 }}>🔔</div>
              <div style={{ fontSize: 13.5, fontWeight: 700, color: '#1e293b', marginBottom: 4 }}>
                {filterTab === 'unread' ? 'No unread updates' : 'No updates to show'}
              </div>
              <div className="tiny muted" style={{ maxWidth: 380, margin: '0 auto', lineHeight: 1.5 }}>
                {filterTab === 'unread' && scopedItems.length > 0
                  ? 'You have read all recent changes. Switch to "All" above to view past changes.'
                  : 'When another team member edits a quotation, updates an order, or ticks floor tasks while you are away or logged out, every change will appear here.'}
              </div>
            </div>
          ) : (
            displayedItems.map((item) => {
              const unread = isNotificationUnread(item, seenAt, dismissedIds, nowMs)
              const headline = getNotificationHeadline(item)
              const changes = getNotificationChanges(item)
              const roleTag = roleBadgeLabel(item.details?.actor_role)
              const ordNo = String(item.order_no || item.details?.order_no || '').trim()
              const qtnLabel = !isFloorOperator
                ? String(item.qtn_no || item.project_name || '').trim()
                : ''
              const canOpen = !focusProjectId && Boolean(item.project_id) && item.action !== 'project_deleted'

              return (
                <div
                  key={item.id}
                  onClick={() => canOpen && onSelectNotification(item)}
                  style={{
                    padding: '11px 13px',
                    borderRadius: 9,
                    border: `1px solid ${unread ? '#93c5fd' : '#e2e8f0'}`,
                    borderLeft: `3.5px solid ${unread ? '#2563eb' : '#cbd5e1'}`,
                    background: '#ffffff',
                    boxShadow: unread ? '0 2px 8px rgba(37, 99, 235, 0.08)' : '0 1px 2px rgba(15, 23, 42, 0.03)',
                    cursor: canOpen ? 'pointer' : 'default',
                    display: 'flex',
                    flexDirection: 'column',
                    gap: 7,
                  }}
                >
                  {/* Top Meta Row */}
                  <div
                    style={{
                      display: 'flex',
                      alignItems: 'center',
                      justifyContent: 'space-between',
                      gap: 8,
                      flexWrap: 'wrap',
                    }}
                  >
                    <div style={{ display: 'flex', alignItems: 'center', gap: 6, flexWrap: 'wrap', minWidth: 0 }}>
                      {unread && (
                        <span
                          style={{
                            width: 8,
                            height: 8,
                            borderRadius: 999,
                            background: '#2563eb',
                            flexShrink: 0,
                          }}
                          title="Unread"
                        />
                      )}
                      <strong style={{ fontSize: 12.5, color: '#0f172a' }}>
                        {item.user_name || 'Teammate'}
                      </strong>
                      {roleTag && (
                        <span
                          style={{
                            fontSize: 10,
                            fontWeight: 700,
                            padding: '1px 6px',
                            borderRadius: 999,
                            background: '#f1f5f9',
                            color: '#475569',
                            border: '1px solid #e2e8f0',
                          }}
                        >
                          {roleTag}
                        </span>
                      )}
                      {ordNo && (
                        <span
                          className="font-mono"
                          style={{
                            fontSize: 10.5,
                            fontWeight: 700,
                            padding: '1px 6px',
                            borderRadius: 4,
                            background: '#eff6ff',
                            color: '#1d4ed8',
                            border: '1px solid #bfdbfe',
                          }}
                        >
                          {ordNo}
                        </span>
                      )}
                      {qtnLabel && (
                        <span
                          style={{
                            fontSize: 10.5,
                            fontWeight: 600,
                            padding: '1px 6px',
                            borderRadius: 4,
                            background: '#f8fafc',
                            color: '#334155',
                            border: '1px solid #e2e8f0',
                          }}
                        >
                          {qtnLabel}
                        </span>
                      )}
                    </div>

                    <div style={{ display: 'flex', alignItems: 'center', gap: 5, flexShrink: 0 }}>
                      <span className="tiny muted">{timeAgo(item.created_at)}</span>
                      {unread && (
                        <button
                          type="button"
                          className="btn ghost xs"
                          onClick={(e) => {
                            e.stopPropagation()
                            onMarkOneRead(item.id)
                          }}
                          title="Mark as read"
                          style={{ padding: '2px 6px', fontSize: 10.5, color: '#1d4ed8' }}
                        >
                          ✓ Read
                        </button>
                      )}
                      <button
                        type="button"
                        className="btn ghost xs"
                        aria-label="Delete notification"
                        title="Delete this notification"
                        onClick={(e) => {
                          e.stopPropagation()
                          onDeleteOne(item.id)
                        }}
                        style={{
                          padding: '2px 6px',
                          fontSize: 11,
                          color: '#dc2626',
                        }}
                      >
                        🗑
                      </button>
                    </div>
                  </div>

                  {/* Action Headline */}
                  <div style={{ fontSize: 13, fontWeight: 700, color: '#0f172a' }}>
                    {headline}
                  </div>

                  {/* Exact Field Changes Box */}
                  {changes.length > 0 && (
                    <div
                      style={{
                        background: '#f8fafc',
                        border: '1px solid #e2e8f0',
                        borderRadius: 6,
                        padding: '7px 10px',
                      }}
                    >
                      <ul
                        style={{
                          margin: 0,
                          paddingLeft: 16,
                          display: 'flex',
                          flexDirection: 'column',
                          gap: 3,
                          fontSize: 11.5,
                          color: '#334155',
                        }}
                      >
                        {changes.slice(0, 8).map((ch, idx) => (
                          <li key={idx} style={{ wordBreak: 'break-word', lineHeight: 1.4 }}>
                            {ch}
                          </li>
                        ))}
                        {changes.length > 8 && (
                          <li className="muted" style={{ listStyle: 'none', marginLeft: -12 }}>
                            +{changes.length - 8} more changes
                          </li>
                        )}
                      </ul>
                    </div>
                  )}

                  {canOpen && (
                    <div style={{ display: 'flex', justifyContent: 'flex-end' }}>
                      <span className="tiny" style={{ color: '#2563eb', fontWeight: 700 }}>
                        Open & View →
                      </span>
                    </div>
                  )}
                </div>
              )
            })
          )}
        </div>
      </div>
    </div>
  )
}
