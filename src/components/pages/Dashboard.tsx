import { useEffect, useMemo, useState } from 'react'
import { api, DashboardStats, Member, mergeProjectLocks, Org, Project, Session } from '../../lib/api'
import { useOrgSync } from '../../lib/orgSync'
import { inr, resolveQuotationAmounts, timeAgo, formatOrgDisplayName } from '../../lib/format'
import { getOrderStageLabel, isSpecialDiscountProject, isWonOrderStatus } from '../../lib/orderWorkflow'
import { getEffectiveProjectSharedWith, getSavedClients, isQuotationSharedWithUser, resolveSharedStaffNames } from '../../lib/clientDirectory'
import { parseRevision } from '../../lib/revision'
import { getRecentProjectsForUser, getUserRecentProjectIds } from '../../lib/userRecent'
import { Icon, Spinner, useUI } from '../ui'

interface Props {
  session: Session
  org: Org
  initialProjects?: Project[]
  onOpenProject: (projectId: string) => void
  onNewProject: () => void
  onNavigate: (tab: string) => void
}

export function Dashboard({ session, org, initialProjects, onOpenProject, onNewProject, onNavigate }: Props) {
  const { toast } = useUI()
  const isAdminOrOwner = org.role === 'owner' || org.role === 'admin'
  const savedClients = useMemo(() => {
    try {
      return getSavedClients(org.id)
    } catch {
      return []
    }
  }, [org.id])
  const filterProjectsForRole = (projList: Project[]) => {
    const safeProjList = Array.isArray(projList) ? projList : []
    const uLow = (session.username || '').trim().toLowerCase()
    const idLow = (session.user_id || '').trim().toLowerCase()
    return !isAdminOrOwner
      ? safeProjList.filter((p) => {
          if (isSpecialDiscountProject(p)) return false
          const creatorLow = String(p.created_by || '').trim().toLowerCase()
          const isMine = (Boolean(uLow) && creatorLow === uLow) || (Boolean(idLow) && creatorLow === idLow)
          if (isMine) return true
          const effectiveShared = getEffectiveProjectSharedWith(p, savedClients)
          return (
            isQuotationSharedWithUser(effectiveShared, session.username, session.user_id) &&
            p.status?.toLowerCase() !== 'approved'
          )
        })
      : safeProjList
  }
  const [stats, setStats] = useState<DashboardStats | null>(null)
  const [members, setMembers] = useState<Member[]>([])
  const [myProjects, setMyProjects] = useState<Project[]>(() =>
    initialProjects && initialProjects.length > 0 ? filterProjectsForRole(initialProjects) : [],
  )
  const [loading, setLoading] = useState(true)

  // Date range filtering for Owner & Admin (collapsed behind Filter button for minimal UI)
  type TimeRange = 'overall' | 'year' | 'month'
  const [timeRange, setTimeRange] = useState<TimeRange>('overall')
  const [analyticsFilterOpen, setAnalyticsFilterOpen] = useState(false)
  const [recentScope, setRecentScope] = useState<'mine' | 'team'>('mine')
  const [showCode, setShowCode] = useState(false)
  const [selectedYear, setSelectedYear] = useState<number>(() => new Date().getFullYear())
  const [selectedMonth, setSelectedMonth] = useState<string>(() => new Date().toISOString().slice(0, 7))

  const availableYears = useMemo(() => {
    const cur = new Date().getFullYear()
    return [cur, cur - 1, cur - 2, cur - 3]
  }, [])

  const availableMonths = useMemo(() => {
    const list: Array<{ value: string; label: string }> = []
    const now = new Date()
    for (let i = 0; i < 12; i++) {
      const d = new Date(now.getFullYear(), now.getMonth() - i, 1)
      const val = d.toISOString().slice(0, 7)
      const label = d.toLocaleDateString('en-US', { month: 'short', year: 'numeric' })
      list.push({ value: val, label })
    }
    return list
  }, [])

  const loadStats = async (forceRefresh = false) => {
    try {
      if (!stats) setLoading(true)
      const statsPromise = api.dashboardStats(session.token, org.id, forceRefresh)
        .then((data) => {
          setStats(data)
          setLoading(false)
        })
      const projPromise = api.projectList(session.token, org.id, true, forceRefresh)
        .then((projList) => {
          setMyProjects(filterProjectsForRole(projList))
        })
      api.orgMembers(session.token, org.id)
        .then((mList) => { if (Array.isArray(mList)) setMembers(mList) })
        .catch(() => {})
      await Promise.all([statsPromise, projPromise])
    } catch (e) {
      toast((e as Error).message, 'err')
    } finally {
      setLoading(false)
    }
  }

  useEffect(() => {
    if (initialProjects && initialProjects.length > 0) {
      setMyProjects(filterProjectsForRole(initialProjects))
    }
  }, [initialProjects])

  useEffect(() => {
    loadStats()
  }, [org.id])

  useOrgSync(org.id, ['projects', 'locks', 'clients', 'members', 'activity'], (changed) => {
    if (changed.includes('projects') || changed.includes('clients') || changed.includes('members') || changed.includes('activity')) {
      void loadStats(false)
    } else if (changed.includes('locks')) {
      api.orgActiveLocks(session.token, org.id)
        .then((locks) => setMyProjects((prev) => mergeProjectLocks(prev, locks)))
        .catch(() => {})
    }
  })

  const { createdCount, activeCount, sharedCount } = useMemo(() => {
    let created = 0
    let active = 0
    let shared = 0
    const uLow = (session.username || '').trim().toLowerCase()
    const idLow = (session.user_id || '').trim().toLowerCase()

    for (const p of myProjects) {
      const creatorLow = String(p.created_by || '').trim().toLowerCase()
      const isCreatedByMe =
        (Boolean(uLow) && creatorLow === uLow) ||
        (Boolean(idLow) && creatorLow === idLow)
      const effectiveShared = getEffectiveProjectSharedWith(p, savedClients)
      const isSharedWithMe =
        !isCreatedByMe &&
        isQuotationSharedWithUser(effectiveShared, session.username, session.user_id) &&
        p.status?.toLowerCase() !== 'approved'

      if (isCreatedByMe) {
        created++
      }
      if (isSharedWithMe) {
        shared++
      }
      if (!p.is_archived) {
        active++
      }
    }

    return { createdCount: created, activeCount: active, sharedCount: shared }
  }, [myProjects, savedClients, session.username, session.user_id])

  const staffStats = useMemo(() => {
    const createdByMe = (myProjects || []).filter(
      (p) => p.created_by === session.username || p.created_by === session.user_id
    )
    const myTotalVal = createdByMe.reduce((sum, p) => sum + resolveQuotationAmounts(p).withGst, 0)
    const wonCount = createdByMe.filter(
      (p) => !p.is_archived && isWonOrderStatus(p.status)
    ).length
    const lossCount = createdByMe.filter(
      (p) => p.is_archived || p.status === 'loss' || p.status === 'archived' || p.status === 'lost' || p.status === 'cancelled'
    ).length
    const activeCount = createdByMe.filter(
      (p) => !p.is_archived && !isWonOrderStatus(p.status) && p.status !== 'loss' && p.status !== 'archived' && p.status !== 'lost' && p.status !== 'cancelled'
    ).length
    const totalDecided = wonCount + lossCount
    const winRate = totalDecided > 0 ? Math.round((wonCount / totalDecided) * 100) : 0
    const myReminders = createdByMe.filter((p) => p.summary?.reminder && !p.summary.reminder.dismissed)
    return {
      count: createdByMe.length,
      totalVal: myTotalVal,
      wonCount,
      lossCount,
      activeCount,
      winRate,
      remindersCount: myReminders.length,
    }
  }, [myProjects, session.username, session.user_id])

  const filteredDashboardProjects = useMemo(() => {
    if (!isAdminOrOwner || timeRange === 'overall') return myProjects

    return (myProjects || []).filter((p) => {
      const d = p.created_at ? new Date(p.created_at) : null
      if (!d || isNaN(d.getTime())) return true
      if (timeRange === 'year') {
        return d.getFullYear() === selectedYear
      }
      if (timeRange === 'month') {
        return d.toISOString().slice(0, 7) === selectedMonth
      }
      return true
    })
  }, [myProjects, isAdminOrOwner, timeRange, selectedYear, selectedMonth])

  const conversionStats = useMemo(() => {
    const total = filteredDashboardProjects.length
    let won = 0
    let lost = 0
    let negotiating = 0
    let quoted = 0
    let totalVal = 0
    let wonVal = 0
    let lostVal = 0
    let negotiatingVal = 0
    let quotedVal = 0

    for (const p of filteredDashboardProjects) {
      const val = resolveQuotationAmounts(p).withGst
      totalVal += val
      const isLoss = p.is_archived || p.status === 'loss' || p.status === 'archived' || p.status === 'lost' || p.status === 'cancelled'
      const isWon = !p.is_archived && isWonOrderStatus(p.status)
      const isNegotiating = p.status === 'negotiating'

      if (isWon) {
        won++
        wonVal += val
      } else if (isLoss) {
        lost++
        lostVal += val
      } else if (isNegotiating) {
        negotiating++
        negotiatingVal += val
      } else {
        quoted++
        quotedVal += val
      }
    }

    const decidedCount = won + lost
    const decidedVal = wonVal + lostVal
    const fmtPct = (num: number, den: number) => {
      if (den <= 0) return '0'
      const raw = (num / den) * 100
      return Number.isInteger(Math.round(raw * 10) / 10)
        ? String(Math.round(raw))
        : raw.toFixed(1)
    }
    const winPct = fmtPct(won, decidedCount)
    const lossPct = fmtPct(lost, decidedCount)
    const negotiatingPct = total > 0 ? ((negotiating / total) * 100).toFixed(1) : '0'

    return {
      total,
      won,
      lost,
      decidedCount,
      decidedVal,
      negotiating,
      quoted,
      approved: won,
      totalVal,
      wonVal,
      lostVal,
      negotiatingVal,
      quotedVal,
      approvedVal: wonVal,
      wonPct: winPct,
      approvedPct: winPct,
      winPct,
      lossPct,
      lostPct: lossPct,
      negotiatingPct,
    }
  }, [filteredDashboardProjects])

  const myRecentProjects = useMemo(() => {
    const orderedAll = getRecentProjectsForUser(myProjects, org.id, session.username, session.user_id)
    if (!isAdminOrOwner) return orderedAll.slice(0, 5)
    const openedIds = new Set(getUserRecentProjectIds(org.id, session.user_id || session.username))
    const uLower = (session.username || '').toLowerCase()
    const ownWorked = orderedAll.filter((p) =>
      openedIds.has(p.id) ||
      (p.updated_by || '').toLowerCase() === uLower ||
      (p.created_by || '').toLowerCase() === uLower ||
      p.created_by === session.user_id,
    )
    return (ownWorked.length > 0 ? ownWorked : orderedAll).slice(0, 5)
  }, [myProjects, org.id, session.username, session.user_id, isAdminOrOwner])

  if (loading && !stats) {
    return (
      <div className="page-loading">
        <Spinner size={24} />
      </div>
    )
  }

  const s = stats ?? {
    total_projects: 0,
    active_projects: 0,
    pipeline_value: 0,
    current_template_version: org.current_template_version || 1,
    recent_projects: [],
    recent_activity: [],
  }

  // Display projects: prioritize the current user's own last opened/edited work by default
  const displayedProjects = !isAdminOrOwner
    ? myRecentProjects
    : (recentScope === 'mine' ? myRecentProjects : s.recent_projects)

  const rangeLabel = timeRange === 'overall' ? 'All Time' : timeRange === 'year' ? `Year ${selectedYear}` : selectedMonth

  return (
    <div className="dashboard-page minimal-dashboard">
      {/* Compact Minimal Header Bar */}
      <div className="card minimal-toolbar-card">
        <div className="minimal-toolbar-row" style={{ justifyContent: 'space-between' }}>
          <div className="row gap" style={{ flexWrap: 'wrap', alignItems: 'center', gap: 8 }}>
            <h2 style={{ fontSize: '16px', fontWeight: 700, margin: 0, color: '#0f172a' }}>{formatOrgDisplayName(org.name)}</h2>
            {isAdminOrOwner && (
              <>
                <span
                  className="chip primary sm font-mono cursor-pointer"
                  onClick={() => setShowCode(!showCode)}
                  title="Click to reveal or hide organization join code"
                  style={{ fontSize: '11px' }}
                >
                  Code: {showCode ? org.code : '••••••••'}
                </span>
                <span className="version-pill" style={{ fontSize: '11px' }}>Default: v{s.current_template_version}</span>
              </>
            )}
          </div>

          <div className="row gap" style={{ flexWrap: 'wrap', alignItems: 'center', gap: 6 }}>
            {isAdminOrOwner && (
              <>
                <button
                  type="button"
                  className="btn ghost sm minimal-pill-btn"
                  onClick={() => setAnalyticsFilterOpen((o) => !o)}
                  title="Filter dashboard KPIs by Overall, Year, or Month"
                  style={{
                    borderColor: analyticsFilterOpen || timeRange !== 'overall' ? '#2563eb' : '#e2e8f0',
                    background: analyticsFilterOpen || timeRange !== 'overall' ? '#eff6ff' : '#ffffff',
                    color: analyticsFilterOpen || timeRange !== 'overall' ? '#1d4ed8' : '#334155',
                  }}
                >
                  <span>📅 {rangeLabel}</span>
                  <span style={{ fontSize: '9px', opacity: 0.7 }}>{analyticsFilterOpen ? '▲' : '▼'}</span>
                </button>
                <button
                  type="button"
                  className="btn ghost sm minimal-pill-btn"
                  onClick={() => onNavigate('staff_analytics')}
                >
                  👥 Staff Stats
                </button>
              </>
            )}
            <button className="btn ghost sm minimal-pill-btn" onClick={() => onNavigate('calendar')}>
              {Icon.clock} Calendar
            </button>
            <button className="btn ghost sm minimal-pill-btn" onClick={() => onNavigate('projects')}>
              {Icon.folder} {isAdminOrOwner ? 'Projects' : 'My Projects'}
            </button>
            <button className="btn primary sm" onClick={onNewProject} style={{ height: '32px', padding: '0 12px', fontSize: '12.5px' }}>
              {Icon.plus} New Project
            </button>
          </div>
        </div>

        {/* Collapsible Timeframe Box (Opens on Button Click) */}
        {isAdminOrOwner && analyticsFilterOpen && (
          <div className="minimal-filters-box" style={{ alignItems: 'center', justifyContent: 'space-between' }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: 10, flexWrap: 'wrap' }}>
              <span className="minimal-filter-label">Period</span>
              <div className="status-tabs">
                <button
                  type="button"
                  className={`status-tab ${timeRange === 'overall' ? 'active' : ''}`}
                  onClick={() => setTimeRange('overall')}
                >
                  Overall (All Time)
                </button>
                <button
                  type="button"
                  className={`status-tab ${timeRange === 'year' ? 'active' : ''}`}
                  onClick={() => setTimeRange('year')}
                >
                  By Year
                </button>
                <button
                  type="button"
                  className={`status-tab ${timeRange === 'month' ? 'active' : ''}`}
                  onClick={() => setTimeRange('month')}
                >
                  By Month
                </button>
              </div>

              {timeRange === 'year' && (
                <select
                  className="select-input compact"
                  value={selectedYear}
                  onChange={(e) => setSelectedYear(Number(e.target.value))}
                >
                  {availableYears.map((y) => (
                    <option key={y} value={y}>Year {y}</option>
                  ))}
                </select>
              )}

              {timeRange === 'month' && (
                <select
                  className="select-input compact"
                  value={selectedMonth}
                  onChange={(e) => setSelectedMonth(e.target.value)}
                >
                  {availableMonths.map((m) => (
                    <option key={m.value} value={m.value}>{m.label}</option>
                  ))}
                </select>
              )}
            </div>

            <button
              type="button"
              className="link-inline tiny"
              onClick={() => setAnalyticsFilterOpen(false)}
            >
              Done
            </button>
          </div>
        )}
      </div>

      {/* Compact Primary KPI Row */}
      <div className="kpis minimal-kpis">
        {isAdminOrOwner ? (
          <>
            <div className="kpi primary">
              <span>Total Quotations</span>
              <strong>{conversionStats.total}</strong>
              <small>Pipeline: {inr(conversionStats.totalVal)}</small>
            </div>
            <div className="kpi kpi-won">
              <span style={{ color: '#166534' }}>Won</span>
              <strong style={{ color: '#15803d' }}>
                {conversionStats.won}
                {conversionStats.decidedCount > 0 && (
                  <span className="metric-pill won">{conversionStats.winPct}% Win</span>
                )}
              </strong>
              <small style={{ color: '#166534' }}>{inr(conversionStats.wonVal)}</small>
            </div>
            <div className="kpi kpi-negotiating">
              <span style={{ color: '#1e40af' }}>Negotiating</span>
              <strong style={{ color: '#2563eb' }}>{conversionStats.negotiating}</strong>
              <small style={{ color: '#1e40af' }}>{inr(conversionStats.negotiatingVal)}</small>
            </div>
            <div className="kpi kpi-quoted">
              <span style={{ color: '#b45309' }}>Quoted</span>
              <strong style={{ color: '#d97706' }}>{conversionStats.quoted}</strong>
              <small style={{ color: '#b45309' }}>{inr(conversionStats.quotedVal)}</small>
            </div>
            <div className="kpi kpi-loss">
              <span style={{ color: '#991b1b' }}>Loss</span>
              <strong style={{ color: '#dc2626' }}>
                {conversionStats.lost}
                {conversionStats.decidedCount > 0 && (
                  <span className="metric-pill loss">{conversionStats.lossPct}% Loss</span>
                )}
              </strong>
              <small style={{ color: '#991b1b' }}>{inr(conversionStats.lostVal)}</small>
            </div>
          </>
        ) : (
          <>
            <div className="kpi primary">
              <span>Active Quotations</span>
              <strong>{activeCount}</strong>
              <small>Accessible Quotations</small>
            </div>
            <div className="kpi">
              <span>Quotations Created</span>
              <strong>{createdCount}</strong>
              <small>Created by You</small>
            </div>
            <div className="kpi">
              <span>Shared with Me</span>
              <strong>{sharedCount}</strong>
              <small>Shared Collaborations</small>
            </div>
          </>
        )}
      </div>

      {/* Staff Personal Sales Performance Dashboard */}
      {!isAdminOrOwner && (
        <div
          className="card staff-dashboard-card mb-3"
          style={{
            background: '#ffffff',
            border: '1px solid #e2e8f0',
            borderRadius: '14px',
            padding: '18px 22px',
            boxShadow: '0 1px 2px rgba(15, 23, 42, 0.04)',
          }}
        >
          <div
            style={{
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'space-between',
              marginBottom: '16px',
              flexWrap: 'wrap',
              gap: '8px',
            }}
          >
            <div>
              <h3 style={{ margin: 0, fontSize: '15px', fontWeight: 700, color: '#0f172a' }}>
                My Performance
              </h3>
              <span className="tiny text-muted">Sales summary &amp; conversion for @{session.username}</span>
            </div>
            <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
              <span
                className="chip sm"
                style={{ fontSize: '11px', background: '#f1f5f9', color: '#334155', border: '1px solid #e2e8f0', borderRadius: '999px' }}
              >
                Staff
              </span>
              <button
                type="button"
                className="btn ghost sm"
                onClick={() => onNavigate('projects')}
                style={{ fontSize: '12px', padding: '4px 12px', fontWeight: 600, borderRadius: '9px' }}
              >
                All Quotations →
              </button>
            </div>
          </div>

          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(160px, 1fr))', gap: '12px' }}>
            {/* My Quotations */}
            <div
              className="kpi-mini-card"
              style={{
                background: '#ffffff',
                border: '1px solid #e2e8f0',
                borderRadius: '12px',
                padding: '14px 16px',
                cursor: 'pointer',
              }}
              onClick={() => onNavigate('projects')}
              title="View all quotations"
            >
              <span style={{ fontSize: '10.5px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase', letterSpacing: '0.04em' }}>
                My Quotations
              </span>
              <div style={{ fontSize: '22px', fontWeight: 800, color: '#0f172a', marginTop: '4px' }}>
                {staffStats.count}
              </div>
              <span style={{ fontSize: '11px', color: '#64748b', fontWeight: 500 }}>
                {staffStats.activeCount} active
              </span>
            </div>

            {/* Total Quotation Value */}
            <div
              className="kpi-mini-card"
              style={{
                background: '#ffffff',
                border: '1px solid #e2e8f0',
                borderRadius: '12px',
                padding: '14px 16px',
              }}
              title="Total combined quotation value"
            >
              <span style={{ fontSize: '10.5px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase', letterSpacing: '0.04em' }}>
                Total Quoted Value
              </span>
              <div style={{ fontSize: '20px', fontWeight: 800, color: '#0f172a', marginTop: '4px' }}>
                {inr(Math.round(staffStats.totalVal))}
              </div>
              <span style={{ fontSize: '11px', color: '#64748b' }}>
                across {staffStats.count} quotation{staffStats.count === 1 ? '' : 's'}
              </span>
            </div>

            {/* Won / Loss Ratio */}
            <div
              className="kpi-mini-card"
              style={{
                background: '#ffffff',
                border: '1px solid #e2e8f0',
                borderRadius: '12px',
                padding: '14px 16px',
              }}
              title="Win/Loss ratio of closed quotations"
            >
              <span style={{ fontSize: '10.5px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase', letterSpacing: '0.04em' }}>
                Won / Loss
              </span>
              <div style={{ fontSize: '20px', fontWeight: 800, color: '#0f172a', marginTop: '4px', display: 'flex', alignItems: 'baseline', gap: '6px' }}>
                <span style={{ color: '#15803d' }}>{staffStats.wonCount}W</span>
                <span style={{ color: '#cbd5e1' }}>/</span>
                <span style={{ color: '#b91c1c' }}>{staffStats.lossCount}L</span>
                {staffStats.wonCount + staffStats.lossCount > 0 && (
                  <span style={{ fontSize: '12px', color: '#475569', fontWeight: 600 }}>
                    ({staffStats.winRate}%)
                  </span>
                )}
              </div>
              <span style={{ fontSize: '11px', color: '#64748b' }}>
                {staffStats.wonCount + staffStats.lossCount === 0 ? 'No closed deals yet' : (staffStats.wonCount + staffStats.lossCount) + ' decided'}
              </span>
            </div>

            {/* Pending Follow-Ups */}
            <div
              className="kpi-mini-card"
              style={{
                background: '#ffffff',
                border: '1px solid #e2e8f0',
                borderRadius: '12px',
                padding: '14px 16px',
                cursor: 'pointer',
              }}
              onClick={() => onNavigate('projects')}
              title="View quotations with active follow-up reminders"
            >
              <span style={{ fontSize: '10.5px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase', letterSpacing: '0.04em' }}>
                Follow-Ups
              </span>
              <div style={{ fontSize: '22px', fontWeight: 800, color: staffStats.remindersCount > 0 ? '#b45309' : '#0f172a', marginTop: '4px' }}>
                {staffStats.remindersCount}
              </div>
              <span style={{ fontSize: '11px', color: '#64748b', fontWeight: 500 }}>
                {staffStats.remindersCount > 0 ? 'Pending reminders' : 'No pending alarms'}
              </span>
            </div>
          </div>
        </div>
      )}

      {/* Quotation Conversion Summary — Strictly Won vs Loss */}
      {isAdminOrOwner && (conversionStats.decidedCount > 0 || conversionStats.total > 0) && (
        <div className="card" style={{ background: '#ffffff', border: '1px solid #e2e8f0', borderRadius: 10, padding: '12px 14px' }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 8, flexWrap: 'wrap', gap: 6 }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
              <span style={{ fontSize: 11, fontWeight: 700, textTransform: 'uppercase', color: '#475569', letterSpacing: '0.04em' }}>
                Quotation Conversion (Won vs Loss)
              </span>
              {conversionStats.decidedCount > 0 && (
                <span className="tiny muted">({conversionStats.decidedCount} closed)</span>
              )}
            </div>
            <span style={{ fontSize: 11.5, color: '#64748b', fontWeight: 600 }}>
              {rangeLabel}
            </span>
          </div>

          <div style={{ height: 8, width: '100%', background: '#f1f5f9', borderRadius: 999, overflow: 'hidden', display: 'flex' }}>
            {conversionStats.decidedCount > 0 && (
              <>
                <div
                  style={{ width: `${conversionStats.winPct}%`, background: '#10b981', height: '100%' }}
                  title={`Win: ${conversionStats.won} (${conversionStats.winPct}%)`}
                />
                <div
                  style={{ width: `${conversionStats.lossPct}%`, background: '#ef4444', height: '100%' }}
                  title={`Loss: ${conversionStats.lost} (${conversionStats.lossPct}%)`}
                />
              </>
            )}
          </div>

          <div style={{ display: 'flex', gap: 18, marginTop: 8, fontSize: 12, color: '#334155', fontWeight: 500, flexWrap: 'wrap', alignItems: 'center' }}>
            {conversionStats.decidedCount === 0 ? (
              <span className="tiny muted">No Won or Loss quotations recorded yet in {rangeLabel}.</span>
            ) : (
              <>
                <span style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
                  <span style={{ width: 8, height: 8, borderRadius: '50%', background: '#10b981', display: 'inline-block' }} />
                  Win: <strong style={{ color: '#15803d' }}>{conversionStats.won} ({conversionStats.winPct}%)</strong>
                  <span className="tiny muted">· {inr(conversionStats.wonVal)}</span>
                </span>
                <span style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
                  <span style={{ width: 8, height: 8, borderRadius: '50%', background: '#ef4444', display: 'inline-block' }} />
                  Loss: <strong style={{ color: '#dc2626' }}>{conversionStats.lost} ({conversionStats.lossPct}%)</strong>
                  <span className="tiny muted">· {inr(conversionStats.lostVal)}</span>
                </span>
              </>
            )}
          </div>
        </div>
      )}

      {/* Two Column Grid for Admin; Single Column for Member */}
      <div className={isAdminOrOwner ? 'dash-grid' : 'dash-grid member-grid'}>
        {/* Recent Projects */}
        <div className="card dash-card" style={!isAdminOrOwner ? { gridColumn: '1 / -1' } : undefined}>
          <div className="card-head">
            <div className="row gap" style={{ alignItems: 'center', gap: 10 }}>
              <h3>{isAdminOrOwner ? 'Recent Quotations' : 'My Recent Quotations'}</h3>
              {isAdminOrOwner && (
                <div className="status-tabs" style={{ padding: 2 }}>
                  <button
                    type="button"
                    className={`status-tab ${recentScope === 'mine' ? 'active' : ''}`}
                    onClick={() => setRecentScope('mine')}
                    style={{ fontSize: 11, padding: '3px 8px' }}
                  >
                    My Recent
                  </button>
                  <button
                    type="button"
                    className={`status-tab ${recentScope === 'team' ? 'active' : ''}`}
                    onClick={() => setRecentScope('team')}
                    style={{ fontSize: 11, padding: '3px 8px' }}
                  >
                    Team
                  </button>
                </div>
              )}
            </div>
            <button className="btn ghost sm" onClick={() => onNavigate('projects')}>
              View All
            </button>
          </div>
          <div className="dash-card-body">
            {displayedProjects.length === 0 ? (
              <div className="empty">
                <button className="btn primary sm" onClick={onNewProject}>
                  {Icon.plus} Create First Project
                </button>
              </div>
            ) : (
              <table className="tbl">
                <thead>
                  <tr>
                    <th>Quotation &amp; Client</th>
                    <th>Status</th>
                    <th>Template</th>
                    <th className="r">Amount</th>
                    <th className="r">Action</th>
                  </tr>
                </thead>
                <tbody>
                  {displayedProjects.map((p) => {
                    const anyP = p as any
                    const buyer = anyP.summary?.client_info?.buyer_name || ''
                    const isWon = !anyP.is_archived && isWonOrderStatus(p.status)
                    const isLoss = anyP.is_archived || p.status === 'loss' || p.status === 'archived' || p.status === 'lost'
                    const isNegotiating = p.status === 'negotiating'
                    const statusLabel = isWon ? getOrderStageLabel(p.status) : isLoss ? 'Loss' : isNegotiating ? 'Negotiating' : 'Quoted'
                    const statusClass = isWon ? 'won' : isLoss ? 'loss' : isNegotiating ? 'negotiating' : 'quoted'

                    return (
                      <tr key={p.id}>
                        <td>
                          <div style={{ display: 'flex', flexDirection: 'column', gap: 2 }}>
                            <div className="row gap" style={{ flexWrap: 'wrap' }}>
                              <button className="proj-title-btn" onClick={() => onOpenProject(p.id)}>
                                <strong>{p.name}</strong>
                              </button>
                              {(() => {
                                const rev = parseRevision(p.name)
                                if (!rev.currentRev) return null
                                return (
                                  <span className="chip primary sm font-mono font-bold" title={`Revision ${rev.currentRev}`}>
                                    Rev {rev.currentRev}
                                  </span>
                                )
                              })()}
                              {(() => {
                                const anyP = p as any
                                const effectiveShared = getEffectiveProjectSharedWith(anyP, savedClients)
                                const sharedInfo = resolveSharedStaffNames(effectiveShared, members)
                                const isSharedToMe =
                                  (sharedInfo.isAll ||
                                    effectiveShared.some(
                                      (u) =>
                                        u.toLowerCase() === session.username.toLowerCase() ||
                                        (session.user_id && u.toLowerCase() === session.user_id.toLowerCase()),
                                    )) &&
                                  anyP.created_by !== session.username
                                if (isSharedToMe) {
                                  return (
                                    <span className="chip purple sm" title={`Shared by @${anyP.created_by || 'team'}${sharedInfo.label ? ` (${sharedInfo.label})` : ''}`}>
                                      Shared by @{anyP.created_by || 'team'}{sharedInfo.label ? ` · ${sharedInfo.label}` : ''}
                                    </span>
                                  )
                                }
                                if (sharedInfo.label) {
                                  return (
                                    <span className="chip purple sm" title={`Shared with: ${sharedInfo.label}`}>
                                      Shared: {sharedInfo.label}
                                    </span>
                                  )
                                }
                                return null
                              })()}
                            </div>
                            {buyer && (
                              <div style={{ fontSize: 11.5, color: '#64748b' }}>
                                Client: <strong style={{ color: '#334155' }}>{buyer}</strong>
                              </div>
                            )}
                          </div>
                        </td>
                        <td>
                          <span className={`status-pill status-${statusClass}`}>{statusLabel}</span>
                        </td>
                        <td>
                          <span className="version-pill">v{p.template_version}</span>
                        </td>
                        <td className="r font-bold text-green" title="Total Incl. 18% GST">
                          {resolveQuotationAmounts(p).withGst > 0 ? inr(resolveQuotationAmounts(p).withGst) : '—'}
                        </td>
                        <td className="r">
                          <button className="btn ghost sm" onClick={() => onOpenProject(p.id)} style={{ fontWeight: 600 }}>
                            Open →
                          </button>
                        </td>
                      </tr>
                    )
                  })}
                </tbody>
              </table>
            )}
          </div>
        </div>

        {/* Recent Activity (Admin / Owner ONLY) */}
        {isAdminOrOwner && (
          <div className="card dash-card">
            <div className="card-head">
              <h3>Activity</h3>
              <button className="btn ghost sm" onClick={() => onNavigate('activity')}>
                Full Log
              </button>
            </div>
            <div className="dash-card-body">
              {s.recent_activity.length === 0 ? (
                <div className="empty">
                  <p className="tiny muted">No recent activity recorded</p>
                </div>
              ) : (
                <div className="activity-timeline minimal-activity-feed">
                  {s.recent_activity.slice(0, 7).map((act) => (
                    <div key={act.id} className="activity-item minimal-activity-item">
                      <div className="act-bullet" />
                      <div className="act-content">
                        <div className="act-header" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'baseline', gap: 8 }}>
                          <span style={{ fontSize: '12.5px', color: '#0f172a' }}>
                            <strong>{act.user_name}</strong>{' '}
                            <span style={{ color: '#475569' }}>{formatAction(act.action)}</span>
                            {act.details?.name ? (
                              <> <strong style={{ color: '#1d4ed8' }}>{act.details.name}</strong></>
                            ) : null}
                          </span>
                          <span className="act-time muted tiny" style={{ whiteSpace: 'nowrap' }}>{timeAgo(act.created_at)}</span>
                        </div>
                        {(act.details?.what || act.details?.total || act.details?.buyer_name || act.details?.template_version) && (
                          <div className="tiny muted" style={{ marginTop: 2 }}>
                            {[
                              act.details?.what,
                              act.details?.buyer_name,
                              act.details?.total ? inr(Number(act.details.total)) : null,
                              act.details?.template_version ? `v${act.details.template_version}` : null,
                            ].filter(Boolean).join(' · ')}
                          </div>
                        )}
                      </div>
                    </div>
                  ))}
                </div>
              )}
            </div>
          </div>
        )}
      </div>
    </div>
  )
}

function formatAction(action: string) {
  switch (action) {
    case 'project.created':
    case 'project_created':
      return 'created'
    case 'project.updated':
    case 'project_updated':
      return 'updated'
    case 'project.recalculated':
    case 'project_recalculated':
      return 'recalculated'
    case 'project.duplicated':
    case 'project_duplicated':
      return 'revised / copied'
    case 'project.archived':
    case 'project_archived':
      return 'archived'
    case 'project.restored':
    case 'project_restored':
      return 'restored'
    case 'project_deleted':
      return 'deleted'
    case 'pdf_downloaded':
      return 'downloaded PDF'
    case 'excel_downloaded':
      return 'downloaded Excel'
    case 'pdf_saved':
      return 'saved PDF details'
    case 'template.published':
    case 'template_published':
      return 'published template'
    case 'template.set_default':
      return 'set default template'
    case 'member_joined':
      return 'joined team'
    case 'member_role_changed':
      return 'changed role'
    default:
      return action.replace(/[_.]/g, ' ')
  }
}
