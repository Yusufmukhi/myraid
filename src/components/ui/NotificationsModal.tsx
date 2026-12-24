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
  onRefresh: () => void
  onMarkAllRead: () => void
  onMarkOneRead: (id: string) => void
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
  onRefresh,
  onMarkAllRead,
  onMarkOneRead,
  onSelectNotification,
  onClose,
}: Props) {
  const [filterTab, setFilterTab] = useState<'unread' | 'all'>('unread')

  const nowMs = Date.now()
  const unreadItems = useMemo(
    () => items.filter((it) => isNotificationUnread(it, seenAt, dismissedIds, nowMs)),
    [items, seenAt, dismissedIds, nowMs],
  )

  const displayedItems = filterTab === 'unread' && unreadItems.length > 0 ? unreadItems : items
  const showingAllFallback = filterTab === 'unread' && unreadItems.length === 0 && items.length > 0

  if (!open) return null

  return (
    <div className="overlay" onMouseDown={onClose}>
      <div
        className="dialog"
        role="dialog"
        aria-label="Change Notifications"
        onMouseDown={(e) => e.stopPropagation()}
        style={{ maxWidth: 580, width: '95vw' }}
      >
        <div className="dialog-header" style={{ paddingBottom: 10 }}>
          <div>
            <div style={{ display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}>
              <h3 style={{ margin: 0, fontSize: 16 }}>Change Notifications</h3>
              {unreadItems.length > 0 && (
                <span
                  className="chip sm"
                  style={{
                    background: '#dc2626',
                    color: '#fff',
                    fontSize: 11,
                    fontWeight: 800,
                    padding: '2px 8px',
                    borderRadius: 999,
                  }}
                >
                  {unreadItems.length} new
                </span>
              )}
            </div>
            <span className="tiny muted">
              Changes made by teammates while you were offline or active
            </span>
          </div>
          <div style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
            <button
              type="button"
              className="btn ghost xs"
              onClick={onRefresh}
              disabled={loading}
              title="Refresh notifications"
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
              title={unreadItems.length === 0 ? 'All notifications are already read' : 'Mark all notifications as read'}
            >
              ✓ Mark all read
            </button>
            <button
              type="button"
              className="btn ghost sm"
              onClick={onClose}
              aria-label="Close notifications"
            >
              ✕
            </button>
          </div>
        </div>

        <div
          className="dialog-body"
          style={{ padding: '10px 16px', display: 'flex', flexDirection: 'column', gap: 10 }}
        >
          {/* Filter Tabs */}
          <div style={{ display: 'flex', alignItems: 'center', gap: 6, flexWrap: 'wrap' }}>
            <button
              type="button"
              className={`btn xs ${filterTab === 'unread' ? 'primary' : 'ghost'}`}
              onClick={() => setFilterTab('unread')}
            >
              Unread ({unreadItems.length})
            </button>
            <button
              type="button"
              className={`btn xs ${filterTab === 'all' ? 'primary' : 'ghost'}`}
              onClick={() => setFilterTab('all')}
            >
              All Recent ({items.length})
            </button>
            {showingAllFallback && (
              <span className="tiny muted" style={{ marginLeft: 4 }}>
                No unread items — showing recent history
              </span>
            )}
          </div>

          {loading && items.length === 0 ? (
            <div style={{ padding: '32px 16px', textAlign: 'center', color: '#64748b' }}>
              <Spinner /> Loading recent changes…
            </div>
          ) : displayedItems.length === 0 ? (
            <div
              style={{
                padding: '28px 18px',
                textAlign: 'center',
                background: '#f8fafc',
                borderRadius: 8,
                border: '1px dashed #cbd5e1',
              }}
            >
              <div style={{ fontSize: 22, marginBottom: 6 }}>🔔</div>
              <div style={{ fontSize: 13.5, fontWeight: 700, color: '#1e293b', marginBottom: 4 }}>
                No recent team changes yet
              </div>
              <div className="tiny muted" style={{ maxWidth: 380, margin: '0 auto', lineHeight: 1.5 }}>
                When another team member updates a quotation, changes an order, or ticks floor tasks while you are away or logged out, the exact field changes will show up here.
              </div>
            </div>
          ) : (
            <div style={{ display: 'flex', flexDirection: 'column', gap: 8 }}>
              {displayedItems.map((item) => {
                const unread = isNotificationUnread(item, seenAt, dismissedIds, nowMs)
                const headline = getNotificationHeadline(item)
                const changes = getNotificationChanges(item)
                const roleTag = roleBadgeLabel(item.details?.actor_role)
                const ordNo = String(item.order_no || item.details?.order_no || '').trim()
                const qtnLabel = !isFloorOperator
                  ? String(item.qtn_no || item.project_name || '').trim()
                  : ''
                const canOpen = Boolean(item.project_id) && item.action !== 'project_deleted'

                return (
                  <div
                    key={item.id}
                    onClick={() => canOpen && onSelectNotification(item)}
                    style={{
                      padding: '10px 12px',
                      borderRadius: 8,
                      border: `1px solid ${unread ? '#93c5fd' : '#e2e8f0'}`,
                      background: unread ? '#f8fbff' : '#ffffff',
                      cursor: canOpen ? 'pointer' : 'default',
                      display: 'flex',
                      flexDirection: 'column',
                      gap: 6,
                      transition: 'border-color 0.15s ease',
                    }}
                  >
                    <div
                      style={{
                        display: 'flex',
                        alignItems: 'center',
                        justifyContent: 'space-between',
                        gap: 8,
                        flexWrap: 'wrap',
                      }}
                    >
                      <div style={{ display: 'flex', alignItems: 'center', gap: 6, flexWrap: 'wrap' }}>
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
                              fontSize: 11,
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
                              fontSize: 11,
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

                      <div style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
                        <span className="tiny muted">{timeAgo(item.created_at)}</span>
                        {unread && (
                          <button
                            type="button"
                            className="btn ghost xs"
                            onClick={(e) => {
                              e.stopPropagation()
                              onMarkOneRead(item.id)
                            }}
                            title="Mark this notification as read"
                            style={{ padding: '1px 6px', fontSize: 10.5 }}
                          >
                            ✓ Read
                          </button>
                        )}
                      </div>
                    </div>

                    <div style={{ fontSize: 12.5, fontWeight: 700, color: '#1e293b' }}>
                      {headline}
                    </div>

                    {changes.length > 0 && (
                      <ul
                        style={{
                          margin: 0,
                          paddingLeft: 16,
                          display: 'flex',
                          flexDirection: 'column',
                          gap: 2,
                          fontSize: 11.5,
                          color: '#334155',
                        }}
                      >
                        {changes.slice(0, 6).map((ch, idx) => (
                          <li key={idx} style={{ wordBreak: 'break-word' }}>
                            {ch}
                          </li>
                        ))}
                        {changes.length > 6 && (
                          <li className="muted" style={{ listStyle: 'none', marginLeft: -12 }}>
                            +{changes.length - 6} more field changes
                          </li>
                        )}
                      </ul>
                    )}

                    {canOpen && (
                      <div className="tiny" style={{ color: '#2563eb', fontWeight: 600 }}>
                        Tap to open →
                      </div>
                    )}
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
