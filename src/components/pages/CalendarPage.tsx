import { useEffect, useMemo, useState } from 'react'
import { ActivityItem, api, Org, Project, Session } from '../../lib/api'
import { isQuotationSharedWithUser } from '../../lib/clientDirectory'
import { inr } from '../../lib/format'
import { getReminderCreator, toLocalDateKey } from '../../lib/userRecent'
import { Icon, Spinner } from '../ui'

interface Props {
  session: Session
  org: Org
  projects: Project[]
  onOpenProject: (projectId: string) => void
  onRefreshProjects?: () => void
}

const WEEKDAYS = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat']

export function CalendarPage({ session, org, projects, onOpenProject, onRefreshProjects }: Props) {
  const isAdminOrOwner = org.role === 'owner' || org.role === 'admin'
  const todayKey = useMemo(() => toLocalDateKey(new Date()), [])

  const [viewMonth, setViewMonth] = useState<Date>(() => {
    const now = new Date()
    return new Date(now.getFullYear(), now.getMonth(), 1)
  })
  const [selectedDate, setSelectedDate] = useState<string>(todayKey)
  const [typeFilter, setTypeFilter] = useState<'all' | 'reminders' | 'quotations' | 'activity'>('all')
  const [activityLogs, setActivityLogs] = useState<ActivityItem[]>([])
  const [loadingActivity, setLoadingActivity] = useState(false)

  useEffect(() => {
    if (!isAdminOrOwner) {
      setActivityLogs([])
      return
    }
    let active = true
    setLoadingActivity(true)
    api.activityList(session.token, org.id, 600)
      .then((list) => {
        if (active) setActivityLogs(Array.isArray(list) ? list : [])
      })
      .catch(() => {
        if (active) setActivityLogs([])
      })
      .finally(() => {
        if (active) setLoadingActivity(false)
      })
    return () => {
      active = false
    }
  }, [org.id, session.token, isAdminOrOwner])

  const visibleProjects = useMemo(() => {
    return (projects || []).filter((p) => {
      if (isAdminOrOwner) return true
      const shared = (p.summary?.shared_with || (p as any).shared_with) as string[] | undefined
      const isShared = isQuotationSharedWithUser(shared, session.username, session.user_id)
      const isMine = p.created_by === session.user_id || p.created_by === session.username
      if (isMine) return true
      if (isShared) return p.status?.toLowerCase() !== 'approved'
      return false
    })
  }, [projects, isAdminOrOwner, session.username, session.user_id])

  // Build lookup maps keyed by YYYY-MM-DD
  const dayDataMap = useMemo(() => {
    const map = new Map<
      string,
      {
        reminders: Array<{ project: Project; date: string; note: string; creator: string }>
        quotations: Array<{ project: Project; kind: 'created' | 'updated' }>
        activities: ActivityItem[]
      }
    >()

    const ensure = (key: string) => {
      let entry = map.get(key)
      if (!entry) {
        entry = { reminders: [], quotations: [], activities: [] }
        map.set(key, entry)
      }
      return entry
    }

    for (const p of visibleProjects) {
      const rem = p.summary?.reminder
      if (rem && !rem.dismissed && rem.date) {
        const rk = toLocalDateKey(rem.date)
        if (rk) {
          const creator = getReminderCreator(p).username || p.created_by || 'Team'
          ensure(rk).reminders.push({
            project: p,
            date: rem.date,
            note: rem.note || 'Follow-up reminder',
            creator,
          })
        }
      }

      const ck = toLocalDateKey(p.created_at)
      const uk = toLocalDateKey(p.updated_at)
      if (ck) {
        ensure(ck).quotations.push({ project: p, kind: 'created' })
      }
      if (uk && uk !== ck) {
        ensure(uk).quotations.push({ project: p, kind: 'updated' })
      }
    }

    if (isAdminOrOwner) {
      for (const act of activityLogs) {
        const ak = toLocalDateKey(act.created_at)
        if (ak) ensure(ak).activities.push(act)
      }
    }

    return map
  }, [visibleProjects, activityLogs, isAdminOrOwner])

  const monthCells = useMemo(() => {
    const year = viewMonth.getFullYear()
    const month = viewMonth.getMonth()
    const firstDayOfWeek = new Date(year, month, 1).getDay()
    const daysInMonth = new Date(year, month + 1, 0).getDate()
    const cells: Array<{ key: string; day: number; inMonth: boolean }> = []

    const prevLastDate = new Date(year, month, 0).getDate()
    for (let i = firstDayOfWeek - 1; i >= 0; i--) {
      const d = new Date(year, month - 1, prevLastDate - i)
      cells.push({ key: toLocalDateKey(d), day: d.getDate(), inMonth: false })
    }
    for (let day = 1; day <= daysInMonth; day++) {
      const d = new Date(year, month, day)
      cells.push({ key: toLocalDateKey(d), day, inMonth: true })
    }
    while (cells.length % 7 !== 0) {
      const idx = cells.length - (firstDayOfWeek + daysInMonth) + 1
      const d = new Date(year, month + 1, idx)
      cells.push({ key: toLocalDateKey(d), day: d.getDate(), inMonth: false })
    }
    return cells
  }, [viewMonth])

  const selectedDayInfo = dayDataMap.get(selectedDate) || {
    reminders: [],
    quotations: [],
    activities: [],
  }

  const selectedDatePretty = useMemo(() => {
    const parts = selectedDate.split('-').map(Number)
    if (parts.length !== 3) return selectedDate
    const d = new Date(parts[0], parts[1] - 1, parts[2])
    return d.toLocaleDateString('en-IN', { weekday: 'long', day: 'numeric', month: 'short', year: 'numeric' })
  }, [selectedDate])

  const monthTitle = viewMonth.toLocaleDateString('en-IN', { month: 'long', year: 'numeric' })

  const handleShiftMonth = (delta: number) => {
    setViewMonth((prev) => new Date(prev.getFullYear(), prev.getMonth() + delta, 1))
  }

  return (
    <div className="cal-page">
      {/* Header */}
      <div className="card cal-header-card">
        <div className="row between" style={{ flexWrap: 'wrap', gap: 12 }}>
          <div>
            <h2 style={{ fontSize: 16, fontWeight: 700, margin: 0, color: '#0f172a' }}>Calendar</h2>
            <p className="tiny muted" style={{ margin: '2px 0 0' }}>
              Click any date to inspect follow-up reminders, quotations{isAdminOrOwner ? ', and team activity' : ''}.
            </p>
          </div>

          <div className="row gap" style={{ flexWrap: 'wrap', gap: 8 }}>
            <div className="tpl-tabs">
              {[
                { id: 'all', label: 'All' },
                { id: 'reminders', label: 'Reminders' },
                { id: 'quotations', label: 'Quotations' },
                ...(isAdminOrOwner ? [{ id: 'activity', label: 'Activity' }] : []),
              ].map((item) => (
                <button
                  key={item.id}
                  type="button"
                  className={`tpl-tab-btn ${typeFilter === item.id ? 'active' : ''}`}
                  onClick={() => setTypeFilter(item.id as any)}
                >
                  {item.label}
                </button>
              ))}
            </div>

            {onRefreshProjects && (
              <button type="button" className="btn ghost sm" onClick={onRefreshProjects}>
                {Icon.refresh} Refresh
              </button>
            )}
          </div>
        </div>
      </div>

      {/* Main Split: Calendar Month Grid + Selected Date Inspector */}
      <div className="cal-layout">
        <div className="card cal-grid-card">
          <div className="cal-month-nav">
            <h3 style={{ fontSize: 15, fontWeight: 700, margin: 0, color: '#0f172a' }}>{monthTitle}</h3>
            <div className="row gap" style={{ gap: 6 }}>
              <button type="button" className="btn ghost sm" onClick={() => handleShiftMonth(-1)}>
                {Icon.chevronLeft}
              </button>
              <button
                type="button"
                className="btn ghost sm"
                onClick={() => {
                  const now = new Date()
                  setViewMonth(new Date(now.getFullYear(), now.getMonth(), 1))
                  setSelectedDate(todayKey)
                }}
              >
                Today
              </button>
              <button type="button" className="btn ghost sm" onClick={() => handleShiftMonth(1)}>
                {Icon.chevronRight}
              </button>
            </div>
          </div>

          <div className="cal-weekdays">
            {WEEKDAYS.map((wd) => (
              <div key={wd} className="cal-weekday">
                {wd}
              </div>
            ))}
          </div>

          <div className="cal-days-grid">
            {monthCells.map((cell) => {
              const info = dayDataMap.get(cell.key)
              const remCount = info?.reminders.length || 0
              const quoteCount = info?.quotations.length || 0
              const actCount = isAdminOrOwner ? info?.activities.length || 0 : 0
              const isToday = cell.key === todayKey
              const isSelected = cell.key === selectedDate

              const showRem = remCount > 0 && (typeFilter === 'all' || typeFilter === 'reminders')
              const showQuote = quoteCount > 0 && (typeFilter === 'all' || typeFilter === 'quotations')
              const showAct = actCount > 0 && (typeFilter === 'all' || typeFilter === 'activity')

              return (
                <button
                  key={cell.key}
                  type="button"
                  className={`cal-day-cell ${cell.inMonth ? '' : 'outside'} ${isToday ? 'today' : ''} ${isSelected ? 'selected' : ''}`}
                  onClick={() => setSelectedDate(cell.key)}
                >
                  <div className="cal-day-num">{cell.day}</div>
                  <div className="cal-day-markers">
                    {showRem && (
                      <span className="cal-marker rem" title={`${remCount} reminder(s)`}>
                        {remCount} rem
                      </span>
                    )}
                    {showQuote && (
                      <span className="cal-marker quote" title={`${quoteCount} quotation(s)`}>
                        {quoteCount} qtn
                      </span>
                    )}
                    {showAct && (
                      <span className="cal-marker act" title={`${actCount} activity event(s)`}>
                        {actCount} act
                      </span>
                    )}
                  </div>
                </button>
              )
            })}
          </div>
        </div>

        {/* Selected Date Details */}
        <div className="card cal-detail-card">
          <div className="card-head">
            <div>
              <h3 style={{ fontSize: 14.5, fontWeight: 700, margin: 0 }}>{selectedDatePretty}</h3>
              <span className="tiny muted">
                {selectedDayInfo.reminders.length} reminder{selectedDayInfo.reminders.length === 1 ? '' : 's'} ·{' '}
                {selectedDayInfo.quotations.length} quotation{selectedDayInfo.quotations.length === 1 ? '' : 's'}
                {isAdminOrOwner ? ` · ${selectedDayInfo.activities.length} activity` : ''}
              </span>
            </div>
            {loadingActivity && <Spinner size={14} />}
          </div>

          <div className="cal-detail-body">
            {/* Reminders Section */}
            {(typeFilter === 'all' || typeFilter === 'reminders') && (
              <div className="cal-section">
                <div className="cal-section-title">Follow-Up Reminders ({selectedDayInfo.reminders.length})</div>
                {selectedDayInfo.reminders.length === 0 ? (
                  <div className="tiny muted cal-empty-note">No reminders scheduled on this date.</div>
                ) : (
                  <div className="cal-list">
                    {selectedDayInfo.reminders.map((item) => {
                      const buyer = item.project.summary?.client_info?.buyer_name || ''
                      const timeStr = new Date(item.date).toLocaleTimeString('en-IN', {
                        hour: '2-digit',
                        minute: '2-digit',
                      })
                      return (
                        <div key={`rem_${item.project.id}`} className="cal-item-card rem">
                          <div className="row between" style={{ gap: 8 }}>
                            <strong style={{ fontSize: 13, color: '#0f172a' }}>{item.project.name}</strong>
                            <span className="tiny font-mono" style={{ color: '#b45309', fontWeight: 700 }}>
                              {timeStr}
                            </span>
                          </div>
                          {buyer && <div className="tiny muted">{buyer}</div>}
                          <div className="tiny" style={{ color: '#334155', marginTop: 4 }}>{item.note}</div>
                          <div className="row between" style={{ marginTop: 8 }}>
                            <span className="tiny muted">Set by @{item.creator}</span>
                            <button
                              type="button"
                              className="btn ghost sm"
                              style={{ height: 26, fontSize: 11.5, padding: '0 10px' }}
                              onClick={() => onOpenProject(item.project.id)}
                            >
                              Open →
                            </button>
                          </div>
                        </div>
                      )
                    })}
                  </div>
                )}
              </div>
            )}

            {/* Quotations Section */}
            {(typeFilter === 'all' || typeFilter === 'quotations') && (
              <div className="cal-section">
                <div className="cal-section-title">Quotations ({selectedDayInfo.quotations.length})</div>
                {selectedDayInfo.quotations.length === 0 ? (
                  <div className="tiny muted cal-empty-note">No quotations created or updated on this date.</div>
                ) : (
                  <div className="cal-list">
                    {selectedDayInfo.quotations.map(({ project: p, kind }) => {
                      const buyer = p.summary?.client_info?.buyer_name || ''
                      return (
                        <div key={`q_${kind}_${p.id}`} className="cal-item-card">
                          <div className="row between" style={{ gap: 8 }}>
                            <strong style={{ fontSize: 13, color: '#0f172a' }}>{p.name}</strong>
                            <span className="chip sm" style={{ textTransform: 'capitalize' }}>
                              {kind}
                            </span>
                          </div>
                          {buyer && <div className="tiny muted">{buyer}</div>}
                          <div className="row between" style={{ marginTop: 6 }}>
                            <span className="tiny font-mono" style={{ fontWeight: 700, color: '#0f172a' }}>
                              {p.total ? inr(Number(p.total)) : '—'}
                            </span>
                            <div className="row gap" style={{ gap: 8 }}>
                              {p.created_by && <span className="tiny muted">@{p.created_by}</span>}
                              <button
                                type="button"
                                className="btn ghost sm"
                                style={{ height: 26, fontSize: 11.5, padding: '0 10px' }}
                                onClick={() => onOpenProject(p.id)}
                              >
                                Open →
                              </button>
                            </div>
                          </div>
                        </div>
                      )
                    })}
                  </div>
                )}
              </div>
            )}

            {/* Activity Section (Admins / Owners only) */}
            {isAdminOrOwner && (typeFilter === 'all' || typeFilter === 'activity') && (
              <div className="cal-section">
                <div className="cal-section-title">Activity ({selectedDayInfo.activities.length})</div>
                {selectedDayInfo.activities.length === 0 ? (
                  <div className="tiny muted cal-empty-note">No activity recorded on this date.</div>
                ) : (
                  <div className="cal-list">
                    {selectedDayInfo.activities.slice(0, 30).map((act) => {
                      const timeStr = new Date(act.created_at).toLocaleTimeString('en-IN', {
                        hour: '2-digit',
                        minute: '2-digit',
                      })
                      return (
                        <div key={act.id} className="cal-item-card">
                          <div className="row between" style={{ gap: 8 }}>
                            <span style={{ fontSize: 12.5, color: '#0f172a' }}>
                              <strong>@{act.user_name}</strong> {act.action.replace(/[_.]/g, ' ')}
                            </span>
                            <span className="tiny muted font-mono">{timeStr}</span>
                          </div>
                          {act.details?.name && (
                            <div className="tiny muted" style={{ marginTop: 2 }}>
                              {act.details.name}
                            </div>
                          )}
                        </div>
                      )
                    })}
                  </div>
                )}
              </div>
            )}
          </div>
        </div>
      </div>
    </div>
  )
}
