import React, { useEffect, useMemo, useState } from 'react'
import { Member, mergeProjectLocks, Org, Project, Session, api } from '../../lib/api'
import {
  SavedClient,
  fetchClientsFromSupabase,
  getSavedClients,
} from '../../lib/clientDirectory'
import { inr, resolveQuotationAmounts, timeAgo } from '../../lib/format'
import { getOrderStageLabel, isWonOrderStatus } from '../../lib/orderWorkflow'
import { detectSystemBayCount, sanitizeSystemTitleForDisplay } from '../../lib/calculatorCore'
import { useOrgSync } from '../../lib/orgSync'
import { Icon, Spinner, useUI } from '../ui'

interface Props {
  session: Session
  org: Org
  onOpenProject: (projectId: string) => void
  onCreateQuotationWithClient?: (client: SavedClient) => void
  onNavigate?: (tab: string) => void
}

interface StaffQuotationCount {
  staffUsername: string
  displayName: string
  role: string
  count: number
  totalValue: number
}

interface ClientGroup {
  clientId: string
  clientName: string
  address: string
  gst: string
  contactPerson: string
  phone: string
  email: string
  referralSource?: string
  rawClient?: SavedClient
  projects: Project[]
  staffList: StaffQuotationCount[]
  totalQuotes: number
  activeQuotes: number
  wonQuotes: number
  lostQuotes: number
  totalValue: number
  activeValue: number
  wonValue: number
}

function getPageNumbers(current: number, total: number): (number | string)[] {
  if (total <= 7) {
    return Array.from({ length: total }, (_, i) => i + 1)
  }
  if (current <= 4) {
    return [1, 2, 3, 4, 5, '...', total]
  }
  if (current >= total - 3) {
    return [1, '...', total - 4, total - 3, total - 2, total - 1, total]
  }
  return [1, '...', current - 1, current, current + 1, '...', total]
}

export interface SystemBaysAndSetsInfo {
  name: string
  bay: number
  sets: number
  unit: string
}

export interface QuotationBaysAndSetsSummary {
  isMultiSystem: boolean
  systems: SystemBaysAndSetsInfo[]
  totalSets: number
}

export function extractQuotationBaysAndSets(proj: Project): QuotationBaysAndSetsSummary {
  const sum: any = proj?.summary || {}
  const rawSystems: any[] = Array.isArray(sum.systems) ? sum.systems : []
  const rawSets: any[] = Array.isArray(sum.quotation_sets) ? sum.quotation_sets : []

  const extractSingle = (sys: any, qSet: any, idx: number, fallbackOv?: Record<string, any>): SystemBaysAndSetsInfo => {
    const mergedOv = {
      ...(fallbackOv || {}),
      ...(sys?.overrides || {}),
      ...(qSet?.overrides || {}),
    }
    const detectedBay =
      detectSystemBayCount(sys, mergedOv) ??
      detectSystemBayCount(qSet, mergedOv) ??
      Number(sys?.bay ?? sys?.bay_count ?? qSet?.bay ?? qSet?.bay_count ?? 0)
    const bay = Math.max(0, Math.round(Number(detectedBay) || 0))
    const setsRaw = sys?.quantity ?? qSet?.quantity ?? 1
    const sets = Math.max(0, Math.round(Number(setsRaw) || 0))
    const unit = String(sys?.unit || qSet?.unit || 'SET').trim() || 'SET'
    const name = sanitizeSystemTitleForDisplay(sys?.name || qSet?.system_title, `SYSTEM ${String.fromCharCode(65 + idx)}`)
    return { name, bay, sets, unit }
  }

  let systems: SystemBaysAndSetsInfo[] = []
  if (rawSystems.length > 0) {
    systems = rawSystems.map((sys, idx) => {
      const qSet = rawSets.find((qs) => qs?.id !== undefined && sys?.id !== undefined && String(qs.id) === String(sys.id)) ?? rawSets[idx]
      return extractSingle(sys, qSet, idx, idx === 0 ? (proj?.inputs || {}) : undefined)
    })
  } else if (rawSets.length > 0) {
    systems = rawSets.map((qs, idx) => extractSingle(undefined, qs, idx, idx === 0 ? (proj?.inputs || {}) : undefined))
  } else {
    systems = [extractSingle(undefined, undefined, 0, proj?.inputs || {})]
  }

  const totalSets = systems.reduce((acc, s) => acc + s.sets, 0)
  return {
    isMultiSystem: systems.length > 1,
    systems,
    totalSets,
  }
}

export function ClientRelationsPage({
  session,
  org,
  onOpenProject,
  onCreateQuotationWithClient,
  onNavigate,
}: Props) {
  const { toast } = useUI()
  const [loading, setLoading] = useState(true)
  const [projects, setProjects] = useState<Project[]>([])
  const [members, setMembers] = useState<Member[]>([])
  const [savedClients, setSavedClients] = useState<SavedClient[]>(() => getSavedClients(org.id))

  // Filters & Pagination
  const [search, setSearch] = useState('')
  const [staffFilter, setStaffFilter] = useState<string>('all')
  const [statusFilter, setStatusFilter] = useState<'all' | 'active' | 'won' | 'lost'>('all')
  const [sortBy, setSortBy] = useState<'quotes_desc' | 'value_desc' | 'name_asc'>('quotes_desc')
  const [expandedClients, setExpandedClients] = useState<Set<string>>(new Set())
  const [selectedMultiSysModal, setSelectedMultiSysModal] = useState<{
    projectId: string
    projectName: string
    clientName: string
    summary: QuotationBaysAndSetsSummary
  } | null>(null)
  const [currentPage, setCurrentPage] = useState(1)
  const PAGE_SIZE = 12

  const loadData = async (silentArg: boolean | unknown = false) => {
    const silent = silentArg === true
    try {
      if (!silent) setLoading(true)
      const [projList, memberList] = await Promise.all([
        api.projectList(session.token, org.id, true),
        api.orgMembers(session.token, org.id).catch(() => []),
        fetchClientsFromSupabase(session.token, org.id).catch(() => []),
      ])
      setProjects(Array.isArray(projList) ? projList : [])
      setMembers(Array.isArray(memberList) ? memberList : [])
      setSavedClients(getSavedClients(org.id))
    } catch (e) {
      if (!silent) toast((e as Error).message, 'err')
    } finally {
      if (!silent) setLoading(false)
    }
  }

  useEffect(() => {
    loadData()
  }, [org.id])

  useOrgSync(org.id, ['projects', 'locks', 'clients', 'members'], (changed) => {
    if (changed.includes('projects') || changed.includes('clients') || changed.includes('members')) {
      void loadData(true)
    } else if (changed.includes('locks')) {
      api.orgActiveLocks(session.token, org.id)
        .then((locks) => setProjects((prev) => mergeProjectLocks(prev, locks)))
        .catch(() => {})
    }
  })

  // Reset pagination on filter change
  useEffect(() => {
    setCurrentPage(1)
  }, [search, staffFilter, statusFilter, sortBy])

  // Member map for quick staff lookup
  const memberMap = useMemo(() => {
    const map = new Map<string, Member>()
    for (const m of members) {
      if (m.username) map.set(m.username.toLowerCase(), m)
      if (m.id) map.set(String(m.id).toLowerCase(), m)
      const extraName = (m as any).name
      if (extraName) map.set(String(extraName).toLowerCase(), m)
    }
    return map
  }, [members])

  // Group quotations by client
  const clientGroups = useMemo(() => {
    const groups = new Map<string, ClientGroup>()

    // First register all saved clients from directory
    for (const sc of savedClients) {
      const key = sc.name.trim().toLowerCase()
      if (!groups.has(key)) {
        groups.set(key, {
          clientId: sc.id,
          clientName: sc.name.trim(),
          address: sc.address || '',
          gst: sc.gst || '',
          contactPerson: sc.kind_att || sc.contacts?.[0]?.name || '',
          phone: sc.contact || sc.contacts?.[0]?.phone || '',
          email: sc.email || sc.contacts?.[0]?.email || '',
          referralSource: sc.referral_source || '',
          rawClient: sc,
          projects: [],
          staffList: [],
          totalQuotes: 0,
          activeQuotes: 0,
          wonQuotes: 0,
          lostQuotes: 0,
          totalValue: 0,
          activeValue: 0,
          wonValue: 0,
        })
      }
    }

    // Now map every project to its client
    for (const p of projects) {
      const clientInfo = p.summary?.client_info
      const buyerName =
        clientInfo?.buyer_name ||
        p.inputs?.['buyer_name'] ||
        p.inputs?.['client_name'] ||
        'Unassigned / Walk-in Client'

      const key = buyerName.trim().toLowerCase()
      let group = groups.get(key)
      if (!group) {
        group = {
          clientId: p.summary?.client_id || `temp-${key}`,
          clientName: buyerName.trim(),
          address: clientInfo?.buyer_address || '',
          gst: clientInfo?.buyer_gst || '',
          contactPerson: clientInfo?.kind_att || '',
          phone: clientInfo?.buyer_contact || '',
          email: clientInfo?.buyer_email || '',
          projects: [],
          staffList: [],
          totalQuotes: 0,
          activeQuotes: 0,
          wonQuotes: 0,
          lostQuotes: 0,
          totalValue: 0,
          activeValue: 0,
          wonValue: 0,
        }
        groups.set(key, group)
      } else {
        // Fill in metadata if missing
        if (!group.address && clientInfo?.buyer_address) group.address = clientInfo.buyer_address
        if (!group.gst && clientInfo?.buyer_gst) group.gst = clientInfo.buyer_gst
        if (!group.contactPerson && clientInfo?.kind_att) group.contactPerson = clientInfo.kind_att
        if (!group.phone && clientInfo?.buyer_contact) group.phone = clientInfo.buyer_contact
        if (!group.email && clientInfo?.buyer_email) group.email = clientInfo.buyer_email
      }

      group.projects.push(p)
      const { withGst: val } = resolveQuotationAmounts(p)
      group.totalQuotes++
      group.totalValue += val

      const stNorm = String(p.status || '').trim().toLowerCase()
      const isLoss = p.is_archived || stNorm === 'loss' || stNorm === 'archived' || stNorm === 'lost'
      const isWon = !p.is_archived && isWonOrderStatus(stNorm)

      if (isWon) {
        group.wonQuotes++
        group.wonValue += val
      } else if (isLoss) {
        group.lostQuotes++
      } else {
        group.activeQuotes++
        group.activeValue += val
      }
    }

    // For each client group, compute staff breakdown
    groups.forEach((group) => {
      const staffMap = new Map<string, StaffQuotationCount>()
      for (const p of group.projects) {
        const creatorKey = p.created_by || 'Unassigned'
        const matchedMember = memberMap.get(creatorKey.toLowerCase())
        const staffKey = matchedMember?.username || creatorKey
        const displayName = (matchedMember as any)?.name || staffKey
        const role = matchedMember?.role || 'member'

        let entry = staffMap.get(staffKey)
        if (!entry) {
          entry = {
            staffUsername: staffKey,
            displayName,
            role,
            count: 0,
            totalValue: 0,
          }
          staffMap.set(staffKey, entry)
        }
        entry.count++
        entry.totalValue += resolveQuotationAmounts(p).withGst
      }

      group.staffList = Array.from(staffMap.values()).sort((a, b) => b.count - a.count)
    })

    return Array.from(groups.values())
  }, [projects, savedClients, memberMap])

  // Filtered and Sorted Client Groups
  const filteredGroups = useMemo(() => {
    return clientGroups.filter((g) => {
      // Staff filter
      if (staffFilter !== 'all') {
        const hasStaff = g.staffList.some(
          (s) => s.staffUsername.toLowerCase() === staffFilter.toLowerCase()
        )
        if (!hasStaff) return false
      }

      // Status filter
      if (statusFilter === 'active' && g.activeQuotes === 0) return false
      if (statusFilter === 'won' && g.wonQuotes === 0) return false
      if (statusFilter === 'lost' && g.lostQuotes === 0) return false

      // Search filter
      if (search.trim()) {
        const q = search.toLowerCase().trim()
        const matchName = g.clientName.toLowerCase().includes(q)
        const matchGst = g.gst.toLowerCase().includes(q)
        const matchContact = g.contactPerson.toLowerCase().includes(q)
        const matchPhone = g.phone.toLowerCase().includes(q)
        const matchReferral = (g.referralSource || g.rawClient?.referral_source || '').toLowerCase().includes(q)
        const matchStaff = g.staffList.some(
          (s) =>
            s.staffUsername.toLowerCase().includes(q) ||
            s.displayName.toLowerCase().includes(q)
        )
        const matchProject = g.projects.some((p) => p.name.toLowerCase().includes(q))
        return matchName || matchGst || matchContact || matchPhone || matchReferral || matchStaff || matchProject
      }

      return true
    }).sort((a, b) => {
      if (sortBy === 'quotes_desc') return b.totalQuotes - a.totalQuotes
      if (sortBy === 'value_desc') return b.totalValue - a.totalValue
      return a.clientName.localeCompare(b.clientName)
    })
  }, [clientGroups, staffFilter, statusFilter, search, sortBy])

  // Pagination calculations
  const totalPages = Math.max(1, Math.ceil(filteredGroups.length / PAGE_SIZE))
  const activePage = Math.min(currentPage, totalPages)
  const paginatedGroups = useMemo(() => {
    const start = (activePage - 1) * PAGE_SIZE
    return filteredGroups.slice(start, start + PAGE_SIZE)
  }, [filteredGroups, activePage])

  // Summary Metrics
  const summaryMetrics = useMemo(() => {
    let totalClientsWithQuotes = 0
    let totalQuotes = 0
    let totalPipeline = 0
    let totalWon = 0
    const activeStaffSet = new Set<string>()

    for (const g of clientGroups) {
      if (g.totalQuotes > 0) totalClientsWithQuotes++
      totalQuotes += g.totalQuotes
      totalPipeline += g.activeValue
      totalWon += g.wonValue
      for (const s of g.staffList) {
        if (s.staffUsername !== 'Unassigned') {
          activeStaffSet.add(s.staffUsername)
        }
      }
    }

    return {
      totalClients: clientGroups.length,
      totalClientsWithQuotes,
      totalQuotes,
      totalPipeline,
      totalWon,
      activeStaffCount: activeStaffSet.size,
    }
  }, [clientGroups])

  // Distinct active staff/member options for dropdown (avoids removed accounts / 'Unassigned')
  const allStaffOptions = useMemo(() => {
    const map = new Map<string, string>()
    const seenLower = new Set<string>()
    for (const m of members) {
      if (!m.username) continue
      const lower = m.username.toLowerCase()
      if (!seenLower.has(lower)) {
        seenLower.add(lower)
        map.set(m.username, (m as any)?.name || m.username)
      }
    }
    if (members.length === 0) {
      for (const g of clientGroups) {
        for (const s of g.staffList) {
          if (s.staffUsername === 'Unassigned') continue
          const lower = s.staffUsername.toLowerCase()
          if (!seenLower.has(lower)) {
            seenLower.add(lower)
            map.set(s.staffUsername, s.displayName)
          }
        }
      }
    }
    return Array.from(map.entries()).sort((a, b) => a[1].localeCompare(b[1]))
  }, [members, clientGroups])

  const toggleClientExpand = (key: string) => {
    setExpandedClients((prev) => {
      const next = new Set(prev)
      if (next.has(key)) next.delete(key)
      else next.add(key)
      return next
    })
  }

  const handleExpandAll = () => {
    if (expandedClients.size === filteredGroups.length) {
      setExpandedClients(new Set())
    } else {
      setExpandedClients(new Set(filteredGroups.map((g) => g.clientName.toLowerCase())))
    }
  }

  return (
    <div className="client-relations-page">
      {/* Top Header Card */}
      <div className="cr-header-card">
        <div>
          <div className="cr-header-title-row">
            <span className="cr-header-icon">👥</span>
            <div>
              <h2 className="cr-header-title">Client &amp; Staff Relations</h2>
              <p className="cr-header-subtitle">
                Account distribution matrix: manage client relationships, track quotation assignments across team members, and view account pipelines.
              </p>
            </div>
          </div>
        </div>

        <div className="row gap" style={{ alignItems: 'center' }}>
          <button
            type="button"
            className="btn ghost sm"
            onClick={handleExpandAll}
            title={expandedClients.size === filteredGroups.length ? 'Collapse All Accounts' : 'Expand All Accounts'}
          >
            {expandedClients.size === filteredGroups.length ? '▴ Collapse All' : '▾ Expand All'}
          </button>
          {onNavigate && (
            <button
              type="button"
              className="btn ghost sm"
              onClick={() => onNavigate('clients')}
              title="Open Client Directory"
            >
              {Icon.building} Client Directory
            </button>
          )}
          <button type="button" className="btn ghost sm" onClick={loadData} title="Refresh relations matrix">
            {Icon.refresh} Refresh
          </button>
        </div>
      </div>

      {/* KPI Overview Cards */}
      <div className="cr-kpi-grid">
        <div className="cr-kpi-card">
          <div className="cr-kpi-top">
            <span className="cr-kpi-label">Total Accounts</span>
            <div className="cr-kpi-icon-wrap" style={{ background: '#f1f5f9', color: '#0f172a' }}>
              🏢
            </div>
          </div>
          <div className="cr-kpi-value">{summaryMetrics.totalClients}</div>
          <div className="cr-kpi-desc">
            {summaryMetrics.totalClientsWithQuotes} clients with quotation history
          </div>
        </div>

        <div className="cr-kpi-card">
          <div className="cr-kpi-top">
            <span className="cr-kpi-label">Total Quotations</span>
            <div className="cr-kpi-icon-wrap" style={{ background: '#eff6ff', color: '#2563eb' }}>
              📑
            </div>
          </div>
          <div className="cr-kpi-value" style={{ color: '#2563eb' }}>
            {summaryMetrics.totalQuotes}
          </div>
          <div className="cr-kpi-desc">
            Handled across {summaryMetrics.activeStaffCount} active staff members
          </div>
        </div>

        <div className="cr-kpi-card">
          <div className="cr-kpi-top">
            <span className="cr-kpi-label">Active Pipeline</span>
          </div>
          <div className="cr-kpi-value" style={{ color: '#0f172a' }}>
            {inr(summaryMetrics.totalPipeline)}
          </div>
          <div className="cr-kpi-desc">Quoted &amp; negotiating quotation value</div>
        </div>

        <div className="cr-kpi-card">
          <div className="cr-kpi-top">
            <span className="cr-kpi-label">Won Revenue</span>
          </div>
          <div className="cr-kpi-value" style={{ color: '#15803d' }}>
            {inr(summaryMetrics.totalWon)}
          </div>
          <div className="cr-kpi-desc">Successfully converted business</div>
        </div>
      </div>

      {/* Filter and Search Bar */}
      <div className="cr-filter-card">
        <div className="cr-search-box">
          <span className="cr-search-icon">🔍</span>
          <input
            type="text"
            className="cr-search-input"
            placeholder="Search by client name, quotation title, contact, GST, or handling staff…"
            value={search}
            onChange={(e) => setSearch(e.target.value)}
          />
          {search && (
            <button type="button" className="cr-search-clear" onClick={() => setSearch('')}>
              ✕
            </button>
          )}
        </div>

        <div className="cr-filter-group">
          {/* Staff Filter */}
          <select
            className="cr-select"
            value={staffFilter}
            onChange={(e) => setStaffFilter(e.target.value)}
            title="Filter by Handling Staff"
          >
            <option value="all">All Handling Staff ({allStaffOptions.length})</option>
            {allStaffOptions.map(([username, dispName]) => (
              <option key={username} value={username}>
                👤 {dispName} ({username})
              </option>
            ))}
          </select>

          {/* Status Filter */}
          <select
            className="cr-select"
            value={statusFilter}
            onChange={(e) => setStatusFilter(e.target.value as any)}
            title="Filter by Quotation Status"
          >
            <option value="all">All Statuses</option>
            <option value="active">Active (Quoted &amp; Negotiating)</option>
            <option value="won">Won Only</option>
            <option value="lost">Lost / Archived Only</option>
          </select>

          {/* Sort Filter */}
          <select
            className="cr-select"
            value={sortBy}
            onChange={(e) => setSortBy(e.target.value as any)}
            title="Sort Client Accounts"
          >
            <option value="quotes_desc">Sort: Most Quotes First</option>
            <option value="value_desc">Sort: Highest Total Value</option>
            <option value="name_asc">Sort: Client Name (A-Z)</option>
          </select>
        </div>
      </div>

      {/* Main Content: Client List with Handled Quotations */}
      {loading ? (
        <div className="card" style={{ padding: '60px 20px', textAlign: 'center', background: '#ffffff', borderRadius: '12px' }}>
          <Spinner size={34} />
          <p className="muted mt-3" style={{ fontSize: '14px' }}>Loading client relationships &amp; quotations matrix…</p>
        </div>
      ) : filteredGroups.length === 0 ? (
        <div className="card" style={{ padding: '60px 20px', textAlign: 'center', background: '#ffffff', borderRadius: '12px', border: '1px dashed #cbd5e1' }}>
          <span style={{ fontSize: '32px' }}>🔍</span>
          <h3 style={{ margin: '12px 0 6px 0', fontSize: '16px', color: '#0f172a' }}>No Client Accounts Found</h3>
          <p className="muted" style={{ margin: 0, fontSize: '13px' }}>No client accounts match your current search and filter criteria.</p>
          <button
            type="button"
            className="btn ghost sm mt-3"
            onClick={() => {
              setSearch('')
              setStaffFilter('all')
              setStatusFilter('all')
            }}
          >
            Reset Filters
          </button>
        </div>
      ) : (
        <div className="cr-client-list">
          {paginatedGroups.map((group) => {
            const clientKey = group.clientName.toLowerCase()
            const isExpanded = expandedClients.has(clientKey)

            return (
              <div
                key={clientKey}
                className={`cr-client-card ${isExpanded ? 'is-expanded' : ''}`}
              >
                {/* Main Client Summary Row */}
                <div
                  className="cr-client-header"
                  onClick={() => toggleClientExpand(clientKey)}
                  role="button"
                  tabIndex={0}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter' || e.key === ' ') {
                      e.preventDefault()
                      toggleClientExpand(clientKey)
                    }
                  }}
                >
                  {/* Left: Avatar + Details + Staff Chips */}
                  <div style={{ display: 'flex', gap: '14px', alignItems: 'flex-start', flex: 1 }}>
                    <div className="cr-client-avatar">
                      🏢
                    </div>

                    <div className="cr-client-info">
                      <div className="cr-client-name-row">
                        <span className="cr-client-title">{group.clientName}</span>
                        {group.gst && (
                          <span className="cr-gst-tag">
                            GST: {group.gst}
                          </span>
                        )}
                        {(group.referralSource || group.rawClient?.referral_source) && (
                          <span
                            className="chip sm"
                            style={{
                              background: '#faf5ff',
                              color: '#6b21a8',
                              border: '1px solid #e9d5ff',
                              fontSize: '10.5px',
                              fontWeight: 700,
                            }}
                            title="Client Referral / Lead Source"
                          >
                            Source: {group.referralSource || group.rawClient?.referral_source}
                          </span>
                        )}
                      </div>

                      {/* Contact metadata */}
                      <div className="cr-meta-chips">
                        {group.contactPerson && (
                          <span className="cr-meta-item">
                            <span>👤</span> <strong>Attn:</strong> {group.contactPerson}
                          </span>
                        )}
                        {group.phone && (
                          <span className="cr-meta-item">
                            <span>📞</span> {group.phone}
                          </span>
                        )}
                        {group.email && (
                          <span className="cr-meta-item">
                            <span>✉️</span> {group.email}
                          </span>
                        )}
                        {group.address && (
                          <span className="cr-meta-item" title={group.address}>
                            <span>📍</span> {group.address.slice(0, 40)}{group.address.length > 40 ? '…' : ''}
                          </span>
                        )}
                      </div>

                      {/* Staff Handling Chips */}
                      <div className="cr-staff-badges-wrap">
                        <span className="cr-staff-label">Handled By:</span>
                        {group.staffList.length === 0 ? (
                          <span className="tiny muted">No quotations assigned yet</span>
                        ) : (
                          group.staffList.map((st) => (
                            <span
                              key={st.staffUsername}
                              className="cr-staff-badge"
                              title={`${st.displayName} (@${st.staffUsername}) handles ${st.count} quotation(s) totalling ${inr(st.totalValue)}`}
                            >
                              <span className="cr-staff-avatar-mini">
                                {st.displayName.charAt(0).toUpperCase()}
                              </span>
                              <span>{st.displayName}</span>
                              <span className="cr-staff-count">{st.count}</span>
                            </span>
                          ))
                        )}
                      </div>
                    </div>
                  </div>

                  {/* Right: Metrics + Action Buttons */}
                  <div className="cr-client-actions">
                    <div className="cr-quote-stat-pill">
                      <div className="cr-quote-count-bold">
                        {group.totalQuotes} Quotation{group.totalQuotes !== 1 ? 's' : ''}
                      </div>
                      <div className="cr-quote-value-bold">
                        {inr(group.totalValue)} total
                      </div>
                      {group.wonValue > 0 && (
                        <div className="cr-quote-won-tiny">
                          🏆 {inr(group.wonValue)} won ({group.wonQuotes})
                        </div>
                      )}
                    </div>

                    {group.rawClient && onCreateQuotationWithClient && (
                      <button
                        type="button"
                        className="btn ghost sm"
                        onClick={(e) => {
                          e.stopPropagation()
                          onCreateQuotationWithClient(group.rawClient!)
                        }}
                        title="Create new quotation for this client"
                        style={{ padding: '6px 12px', fontSize: '12px', fontWeight: 600 }}
                      >
                        + New Quote
                      </button>
                    )}

                    <button
                      type="button"
                      className="cr-btn-toggle"
                      onClick={(e) => {
                        e.stopPropagation()
                        toggleClientExpand(clientKey)
                      }}
                      title={isExpanded ? 'Collapse quotations' : 'Expand quotations'}
                    >
                      <span>{isExpanded ? 'Hide' : 'View'} ({group.projects.length})</span>
                      <span style={{ fontSize: '11px' }}>{isExpanded ? '▴' : '▾'}</span>
                    </button>
                  </div>
                </div>

                {/* Expanded Drawer: All Quotations for this Client */}
                {isExpanded && (
                  <div className="cr-drawer">
                    <div className="cr-drawer-header">
                      <div>
                        <strong style={{ fontSize: '13.5px', color: '#0f172a' }}>
                          Quotations for {group.clientName} ({group.projects.length})
                        </strong>
                        <div className="tiny muted" style={{ marginTop: '2px' }}>
                          Manage handled estimates, check staff ownership &amp; sharing, and jump directly to the calculator.
                        </div>
                        {Array.isArray(group.rawClient?.shared_with) && group.rawClient.shared_with.length > 0 && (
                          <div style={{ display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap', marginTop: '6px' }}>
                            <span className="tiny" style={{ fontWeight: 700, color: '#475569' }}>Client Shared With:</span>
                            {group.rawClient.shared_with.includes('all') || group.rawClient.shared_with.includes('*') ? (
                              <span className="chip sm" style={{ background: '#eff6ff', color: '#1d4ed8', borderColor: '#bfdbfe', fontSize: '10.5px' }}>
                                👥 All Staff
                              </span>
                            ) : (
                              Array.from(
                                new Set(
                                  group.rawClient.shared_with.map((u) => {
                                    const m = memberMap.get(String(u).toLowerCase())
                                    return m?.username || String(u)
                                  }),
                                ),
                              ).map((uname) => (
                                <span
                                  key={uname}
                                  className="chip sm"
                                  style={{ background: '#f0fdf4', color: '#15803d', borderColor: '#bbf7d0', fontSize: '10.5px' }}
                                >
                                  @{uname}
                                </span>
                              ))
                            )}
                          </div>
                        )}
                      </div>
                    </div>

                    {group.projects.length === 0 ? (
                      <div className="empty" style={{ padding: '20px', background: '#ffffff', borderRadius: '8px', border: '1px solid #e2e8f0', textAlign: 'center' }}>
                        <p className="tiny muted" style={{ margin: 0 }}>
                          No quotations created yet for this client account.
                        </p>
                      </div>
                    ) : (
                      <div className="cr-table-wrap">
                        <table className="cr-table">
                          <thead>
                            <tr>
                              <th style={{ width: '23%' }}>Quotation / Project</th>
                              <th style={{ width: '16%' }}>Handled / Created By</th>
                              <th style={{ width: '14%' }}>Shared With</th>
                              <th style={{ width: '15%' }}>Bays &amp; Sets</th>
                              <th style={{ width: '9%' }}>Status</th>
                              <th style={{ width: '13%', textAlign: 'right' }}>Total Value (Incl. GST)</th>
                              <th style={{ width: '10%', textAlign: 'right' }}>Action</th>
                            </tr>
                          </thead>
                          <tbody>
                            {group.projects.map((proj) => {
                              const creatorKey = proj.created_by || 'Unassigned'
                              const matchedMember = memberMap.get(creatorKey.toLowerCase())
                              const staffName = (matchedMember as any)?.name || creatorKey
                              const staffRole = matchedMember?.role || 'member'
                              const rawShared: string[] = Array.isArray(proj.shared_with) && proj.shared_with.length > 0
                                ? proj.shared_with
                                : (Array.isArray(proj.summary?.shared_with) ? proj.summary.shared_with : [])
                              const hasAllShare = rawShared.some((u) => {
                                const s = String(u || '').trim().toLowerCase()
                                return s === 'all' || s === '*'
                              })
                              const sharedUsernames = hasAllShare
                                ? []
                                : Array.from(
                                    new Set(
                                      rawShared
                                        .map((u) => {
                                          const clean = String(u || '').trim()
                                          if (!clean) return ''
                                          const m = memberMap.get(clean.toLowerCase())
                                          return m?.username || clean
                                        })
                                        .filter(Boolean),
                                    ),
                                  )
                              const { withGst, beforeGst } = resolveQuotationAmounts(proj)
                              const baysSets = extractQuotationBaysAndSets(proj)

                              const stNorm = String(proj.status || '').trim().toLowerCase()
                              const isLoss = proj.is_archived || stNorm === 'loss' || stNorm === 'archived' || stNorm === 'lost'
                              const isWon = !proj.is_archived && isWonOrderStatus(stNorm)
                              const isNegotiating = stNorm === 'negotiating'

                              const statusClass = isWon ? 'cr-badge-won' : isLoss ? 'cr-badge-loss' : isNegotiating ? 'cr-badge-negotiating' : 'cr-badge-quoted'
                              const statusLabel = isWon ? getOrderStageLabel(stNorm).toUpperCase() : isLoss ? 'LOST' : isNegotiating ? 'NEGOTIATING' : 'QUOTED'

                              return (
                                <tr key={proj.id}>
                                  {/* Quotation Name */}
                                  <td>
                                    <div style={{ fontWeight: 700, color: '#0f172a', fontSize: '13px' }}>
                                      {proj.name}
                                    </div>
                                    <div className="tiny muted font-mono" style={{ marginTop: '2px' }}>
                                      ID: {proj.id.slice(0, 8)}… • {timeAgo(proj.updated_at || proj.created_at)}
                                    </div>
                                  </td>

                                  {/* Handled By Staff */}
                                  <td>
                                    <div className="row gap" style={{ alignItems: 'center' }}>
                                      <div
                                        style={{
                                          width: '26px',
                                          height: '26px',
                                          borderRadius: '50%',
                                          background: '#f1f5f9',
                                          color: '#334155',
                                          border: '1px solid #e2e8f0',
                                          display: 'flex',
                                          alignItems: 'center',
                                          justifyContent: 'center',
                                          fontWeight: 700,
                                          fontSize: '11px',
                                          flexShrink: 0,
                                        }}
                                      >
                                        {staffName.charAt(0).toUpperCase()}
                                      </div>
                                      <div>
                                        <div style={{ fontWeight: 600, color: '#1e293b' }}>
                                          {staffName}
                                        </div>
                                        <div className="tiny muted font-mono">
                                          @{creatorKey} • <span style={{ textTransform: 'capitalize' }}>{staffRole}</span>
                                        </div>
                                      </div>
                                    </div>
                                  </td>

                                  {/* Shared With */}
                                  <td>
                                    {hasAllShare ? (
                                      <span className="chip sm" style={{ background: '#f8fafc', color: '#334155', borderColor: '#cbd5e1', fontSize: '10.5px' }}>
                                        All Staff
                                      </span>
                                    ) : sharedUsernames.length > 0 ? (
                                      <div style={{ display: 'flex', flexWrap: 'wrap', gap: '4px' }}>
                                        {sharedUsernames.map((uname) => (
                                          <span
                                            key={uname}
                                            className="chip sm"
                                            style={{ background: '#f8fafc', color: '#334155', borderColor: '#e2e8f0', fontSize: '10.5px' }}
                                          >
                                            @{uname}
                                          </span>
                                        ))}
                                      </div>
                                    ) : (
                                      <span className="tiny muted">Private (Not shared)</span>
                                    )}
                                  </td>

                                  {/* Bays & Sets */}
                                  <td>
                                    {!baysSets.isMultiSystem ? (
                                      <div>
                                        <div style={{ fontWeight: 700, color: '#0f172a', fontSize: '12.5px' }}>
                                          {baysSets.systems[0].bay} {baysSets.systems[0].bay === 1 ? 'Bay' : 'Bays'}
                                        </div>
                                        <div className="tiny muted font-mono" style={{ fontSize: '11px', marginTop: '2px' }}>
                                          {baysSets.systems[0].sets}{' '}
                                          {baysSets.systems[0].unit.toUpperCase() === 'SET'
                                            ? (baysSets.systems[0].sets === 1 ? 'Set' : 'Sets')
                                            : baysSets.systems[0].unit}
                                        </div>
                                      </div>
                                    ) : (
                                      <div>
                                        <button
                                          type="button"
                                          onClick={(e) => {
                                            e.stopPropagation()
                                            setSelectedMultiSysModal({
                                              projectId: proj.id,
                                              projectName: proj.name,
                                              clientName: group.clientName,
                                              summary: baysSets,
                                            })
                                          }}
                                          title="Click to view bays and sets for all systems"
                                          style={{
                                            display: 'inline-flex',
                                            alignItems: 'center',
                                            gap: '4px',
                                            background: '#f8fafc',
                                            color: '#0f172a',
                                            border: '1px solid #cbd5e1',
                                            borderRadius: '6px',
                                            padding: '3px 8px',
                                            fontSize: '11px',
                                            fontWeight: 600,
                                            cursor: 'pointer',
                                          }}
                                        >
                                          <span>Multiple Systems ({baysSets.systems.length})</span>
                                        </button>
                                        <div className="tiny muted font-mono" style={{ fontSize: '10.5px', marginTop: '3px' }}>
                                          {baysSets.totalSets} Total {baysSets.totalSets === 1 ? 'Set' : 'Sets'}
                                        </div>
                                      </div>
                                    )}
                                  </td>

                                  {/* Status */}
                                  <td>
                                    <span className={`cr-quote-badge ${statusClass}`}>
                                      {isWon ? '✓ ' : isNegotiating ? '⏳ ' : isLoss ? '✕ ' : '• '}
                                      {statusLabel}
                                    </span>
                                  </td>

                                  {/* Total Value (With GST + Before GST sub-line) */}
                                  <td style={{ textAlign: 'right' }}>
                                    <strong style={{ color: '#0f172a', fontFamily: 'monospace', fontSize: '13px', display: 'block' }}>
                                      {inr(withGst)}
                                    </strong>
                                    <div style={{ fontSize: '10px', color: '#15803d', fontWeight: 600 }}>
                                      Incl. 18% GST
                                    </div>
                                    {beforeGst > 0 && (
                                      <div className="tiny muted font-mono" style={{ fontSize: '10px' }}>
                                        Excl. GST: {inr(beforeGst)}
                                      </div>
                                    )}
                                  </td>

                                  {/* Action */}
                                  <td style={{ textAlign: 'right' }}>
                                    <button
                                      type="button"
                                      className="cr-btn-open"
                                      onClick={() => onOpenProject(proj.id)}
                                      title="Open this quotation in the calculator"
                                    >
                                      <span>Open Quote</span>
                                      <span>→</span>
                                    </button>
                                  </td>
                                </tr>
                              )
                            })}
                          </tbody>
                        </table>
                      </div>
                    )}
                  </div>
                )}
              </div>
            )
          })}

          {/* Google-Style Pagination Footer */}
          {filteredGroups.length > 0 && (
            <div className="google-pagination-container mt-2">
              <div className="pagination-info">
                Showing <strong>{(activePage - 1) * PAGE_SIZE + 1}</strong> – <strong>{Math.min(activePage * PAGE_SIZE, filteredGroups.length)}</strong> of <strong>{filteredGroups.length}</strong> client accounts
              </div>

              {totalPages > 1 && (
                <div className="google-pagination-controls">
                  <button
                    type="button"
                    className="pagination-nav-btn"
                    disabled={activePage <= 1}
                    onClick={() => {
                      setCurrentPage((p) => Math.max(1, p - 1))
                      window.scrollTo({ top: 0, behavior: 'smooth' })
                    }}
                    title="Previous Page"
                  >
                    ‹ Previous
                  </button>

                  <div className="pagination-numbers">
                    {getPageNumbers(activePage, totalPages).map((p, idx) => {
                      if (p === '...') {
                        return (
                          <span key={`dots-${idx}`} className="pagination-ellipsis">
                            …
                          </span>
                        )
                      }
                      const pageNum = Number(p)
                      const isActive = pageNum === activePage
                      return (
                        <button
                          key={pageNum}
                          type="button"
                          className={`pagination-number-btn ${isActive ? 'active' : ''}`}
                          onClick={() => {
                            setCurrentPage(pageNum)
                            window.scrollTo({ top: 0, behavior: 'smooth' })
                          }}
                        >
                          {pageNum}
                        </button>
                      )
                    })}
                  </div>

                  <button
                    type="button"
                    className="pagination-nav-btn"
                    disabled={activePage >= totalPages}
                    onClick={() => {
                      setCurrentPage((p) => Math.min(totalPages, p + 1))
                      window.scrollTo({ top: 0, behavior: 'smooth' })
                    }}
                    title="Next Page"
                  >
                    Next ›
                  </button>
                </div>
              )}
            </div>
          )}
        </div>
      )}
      {selectedMultiSysModal && (
        <div className="overlay" style={{ zIndex: 1050 }} onMouseDown={() => setSelectedMultiSysModal(null)}>
          <div
            className="dialog"
            role="dialog"
            aria-modal="true"
            onMouseDown={(e) => e.stopPropagation()}
            style={{ maxWidth: 480, width: '92vw', overflow: 'hidden' }}
          >
            <div className="dialog-header" style={{ padding: '14px 18px', borderBottom: '1px solid #e2e8f0', background: '#f8fafc' }}>
              <div>
                <h3 style={{ margin: 0, fontSize: '15px', fontWeight: 700, color: '#0f172a' }}>
                  {selectedMultiSysModal.projectName}
                </h3>
                <p className="tiny muted" style={{ margin: '2px 0 0 0' }}>
                  {selectedMultiSysModal.clientName} · {selectedMultiSysModal.summary.systems.length} Systems · {selectedMultiSysModal.summary.totalSets} Total {selectedMultiSysModal.summary.totalSets === 1 ? 'Set' : 'Sets'}
                </p>
              </div>
            </div>
            <div className="dialog-body" style={{ padding: '14px 18px' }}>
              <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '12.5px' }}>
                <thead>
                  <tr style={{ borderBottom: '1px solid #e2e8f0' }}>
                    <th style={{ textAlign: 'left', padding: '7px 8px', color: '#475569', fontWeight: 700 }}>System</th>
                    <th style={{ textAlign: 'right', padding: '7px 8px', color: '#475569', fontWeight: 700 }}>Bays</th>
                    <th style={{ textAlign: 'right', padding: '7px 8px', color: '#475569', fontWeight: 700 }}>Sets</th>
                  </tr>
                </thead>
                <tbody>
                  {selectedMultiSysModal.summary.systems.map((sysInfo, sIdx) => (
                    <tr key={`${sysInfo.name}-${sIdx}`} style={{ borderBottom: '1px solid #f1f5f9' }}>
                      <td style={{ padding: '8px', fontWeight: 600, color: '#0f172a' }}>{sysInfo.name}</td>
                      <td style={{ padding: '8px', textAlign: 'right', fontFamily: 'monospace', color: '#0f172a' }}>
                        {sysInfo.bay} {sysInfo.bay === 1 ? 'Bay' : 'Bays'}
                      </td>
                      <td style={{ padding: '8px', textAlign: 'right', fontFamily: 'monospace', color: '#334155' }}>
                        {sysInfo.sets}{' '}
                        {sysInfo.unit.toUpperCase() === 'SET'
                          ? (sysInfo.sets === 1 ? 'Set' : 'Sets')
                          : sysInfo.unit}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            <div className="dialog-footer" style={{ display: 'flex', justifyContent: 'flex-end', gap: '8px', padding: '12px 18px', background: '#f8fafc', borderTop: '1px solid #e2e8f0' }}>
              <button type="button" className="btn ghost sm" onClick={() => setSelectedMultiSysModal(null)}>
                Close
              </button>
              <button
                type="button"
                className="btn primary sm"
                onClick={() => {
                  const id = selectedMultiSysModal.projectId
                  setSelectedMultiSysModal(null)
                  onOpenProject(id)
                }}
              >
                Open Quote →
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  )
}
