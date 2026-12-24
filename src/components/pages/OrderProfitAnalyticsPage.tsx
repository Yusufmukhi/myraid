import { Fragment, useEffect, useMemo, useState } from 'react'
// xlsx-js-style is loaded dynamically on export click to keep initial bundles small
import { api, Member, Org, Project, Session } from '../../lib/api'
import { Workbook } from '../../lib/engine'
import { fetchClientsFromSupabase, getSavedClients, SavedClient } from '../../lib/clientDirectory'
import { count, inr, kg, timeAgo } from '../../lib/format'
import { getProjectFiscalYear } from '../../lib/revision'
import {
  AggregatedOrderAnalytics,
  aggregateOrderAnalytics,
  analyzeOrderMetrics,
  buildProfitSteelAnalyticsWorkbook,
  ORDER_ANALYTICS_STAGE_OPTIONS,
  OrderAnalyticsStage,
  OrderMetricRow,
} from '../../lib/orderAnalytics'
import { getOrderStageColors } from '../../lib/orderWorkflow'
import { useOrgSync } from '../../lib/orgSync'
import { MultiSelectFilter, MultiSelectOption } from '../MultiSelectFilter'
import { Spinner, useUI } from '../ui'

interface Props {
  session: Session
  org: Org
  wb?: Workbook
  c2cWb?: Workbook
  worksheetsLoaded?: boolean
  onOpenProject: (projectId: string) => void
}

type StatusSlice = 'won' | 'loss' | 'won_loss' | 'active' | 'all' | 'custom'
type TimeSlice = 'overall' | 'fy' | 'year' | 'month'
type SortMode = 'newest' | 'c2c_profit_desc' | 'value_desc' | 'steel_desc' | 'ratio_desc'

export function OrderProfitAnalyticsPage({
  session,
  org,
  wb,
  c2cWb,
  worksheetsLoaded,
  onOpenProject,
}: Props) {
  const { toast } = useUI()
  const role = org?.role || 'member'
  const isAdminOrOwner = role === 'owner' || role === 'admin'

  const [loading, setLoading] = useState(true)
  const [projects, setProjects] = useState<Project[]>([])
  const [members, setMembers] = useState<Member[]>([])
  const [savedClients, setSavedClients] = useState<SavedClient[]>([])
  const [clientNameById, setClientNameById] = useState<Map<string, string>>(new Map())

  const [statusSlice, setStatusSlice] = useState<StatusSlice>('won')
  const [selectedStages, setSelectedStages] = useState<OrderAnalyticsStage[]>([])
  const [timeSlice, setTimeSlice] = useState<TimeSlice>('overall')
  const [selectedFy, setSelectedFy] = useState<string>('')
  const [selectedYear, setSelectedYear] = useState<number>(() => new Date().getFullYear())
  const [selectedMonth, setSelectedMonth] = useState<string>(() => new Date().toISOString().slice(0, 7))
  const [selectedStaff, setSelectedStaff] = useState<string[]>([])
  const [selectedClients, setSelectedClients] = useState<string[]>([])
  const [selectedReferences, setSelectedReferences] = useState<string[]>([])
  const [search, setSearch] = useState<string>('')
  const [sortBy, setSortBy] = useState<SortMode>('newest')
  const [expandedOrderIds, setExpandedOrderIds] = useState<Set<string>>(new Set())

  const loadData = async (silentArg: boolean | unknown = false) => {
    const silent = silentArg === true
    try {
      if (!silent) setLoading(true)
      const [projList, memberList, fetchedClients] = await Promise.all([
        api.projectList(session.token, org.id, true),
        api.orgMembers(session.token, org.id).catch(() => []),
        fetchClientsFromSupabase(session.token, org.id).catch(() => []),
      ])
      setProjects(Array.isArray(projList) ? projList : [])
      setMembers(Array.isArray(memberList) ? memberList : [])
      const clientList = Array.isArray(fetchedClients) && fetchedClients.length > 0
        ? fetchedClients
        : getSavedClients(org.id)
      setSavedClients(clientList)
      const map = new Map<string, string>()
      for (const c of clientList) {
        if (c.id && c.name) map.set(c.id, c.name)
      }
      setClientNameById(map)
    } catch (e) {
      if (!silent) toast((e as Error).message, 'err')
    } finally {
      if (!silent) setLoading(false)
    }
  }

  useEffect(() => {
    if (isAdminOrOwner) {
      loadData()
    } else {
      setLoading(false)
    }
  }, [org.id, isAdminOrOwner])

  useOrgSync(org.id, ['projects', 'clients', 'members'], () => {
    if (isAdminOrOwner) void loadData(true)
  })

  const availableFys = useMemo(() => {
    const set = new Set<string>()
    for (const p of projects) {
      set.add(getProjectFiscalYear(p))
    }
    return Array.from(set).sort().reverse()
  }, [projects])

  useEffect(() => {
    if (!selectedFy && availableFys.length > 0) {
      setSelectedFy(availableFys[0])
    }
  }, [availableFys, selectedFy])

  const availableYears = useMemo(() => {
    const cur = new Date().getFullYear()
    const set = new Set<number>([cur, cur - 1, cur - 2])
    for (const p of projects) {
      const y = p.created_at ? new Date(p.created_at).getFullYear() : NaN
      if (!isNaN(y)) set.add(y)
    }
    return Array.from(set).sort((a, b) => b - a)
  }, [projects])

  const availableMonths = useMemo(() => {
    const list: Array<{ value: string; label: string }> = []
    const now = new Date()
    for (let i = 0; i < 18; i++) {
      const d = new Date(now.getFullYear(), now.getMonth() - i, 1)
      list.push({
        value: d.toISOString().slice(0, 7),
        label: d.toLocaleDateString('en-US', { month: 'short', year: 'numeric' }),
      })
    }
    return list
  }, [])

  const memberDisplayMap = useMemo(() => {
    const m = new Map<string, string>()
    for (const mem of members) {
      if (mem.username) m.set(mem.username.toLowerCase(), (mem as any).name || mem.username)
    }
    return m
  }, [members])

  // Analyze every order once projects or full worksheets load
  const analyzedOrders = useMemo<OrderMetricRow[]>(() => {
    const useActualWb = wb && wb.sheets.size > 1 ? wb : null
    const useC2cWb = c2cWb && c2cWb.sheets.size > 1 ? c2cWb : null
    return (projects || []).map((p) => analyzeOrderMetrics(p, useActualWb, useC2cWb, clientNameById, savedClients))
  }, [projects, wb, c2cWb, worksheetsLoaded, clientNameById, savedClients])

  // Scope filter (Time + Staff + Client + Reference + Search — BEFORE stage/status filter so Won vs Lost & stage counts match this scope)
  const scopedOrders = useMemo(() => {
    const q = search.trim().toLowerCase()
    const staffSet = new Set(selectedStaff.map((s) => s.toLowerCase()))
    const clientSet = new Set(selectedClients.map((c) => c.toLowerCase()))
    const refSet = new Set(selectedReferences.map((r) => r.toLowerCase()))

    return analyzedOrders.filter((row) => {
      if (timeSlice !== 'overall') {
        if (timeSlice === 'fy' && selectedFy) {
          if (getProjectFiscalYear(row.project) !== selectedFy) return false
        } else {
          const d = row.createdAt ? new Date(row.createdAt) : null
          if (!d || isNaN(d.getTime())) return false
          if (timeSlice === 'year' && d.getFullYear() !== selectedYear) return false
          if (timeSlice === 'month' && d.toISOString().slice(0, 7) !== selectedMonth) return false
        }
      }
      if (staffSet.size > 0 && !staffSet.has(row.createdBy.toLowerCase())) {
        return false
      }
      if (clientSet.size > 0 && !clientSet.has(row.clientName.trim().toLowerCase())) {
        return false
      }
      if (refSet.size > 0) {
        const refNorm = row.referralSource.trim().toLowerCase()
        const wantsNone = refSet.has('__none__') && !refNorm
        if (!wantsNone && (!refNorm || !refSet.has(refNorm))) {
          return false
        }
      }
      if (q) {
        const hay = `${row.name} ${row.qtnNo} ${row.orderNo} ${row.clientName} ${row.referralSource} ${row.createdBy} ${row.statusLabel}`.toLowerCase()
        if (!hay.includes(q)) return false
      }
      return true
    })
  }, [analyzedOrders, timeSlice, selectedFy, selectedYear, selectedMonth, selectedStaff, selectedClients, selectedReferences, search])

  const filteredOrders = useMemo(() => {
    const stageSet = new Set(selectedStages)
    const list = scopedOrders.filter((r) => {
      if (statusSlice === 'custom' && stageSet.size > 0) return stageSet.has(r.orderStage)
      if (statusSlice === 'won') return r.statusBucket === 'won'
      if (statusSlice === 'loss') return r.statusBucket === 'loss'
      if (statusSlice === 'won_loss') return r.statusBucket === 'won' || r.statusBucket === 'loss'
      if (statusSlice === 'active') return r.statusBucket === 'quoted' || r.statusBucket === 'negotiating'
      return true
    })

    return [...list].sort((a, b) => {
      if (sortBy === 'c2c_profit_desc') return b.c2cProfit - a.c2cProfit
      if (sortBy === 'value_desc') return b.withGst - a.withGst
      if (sortBy === 'steel_desc') return b.totalWeightKg - a.totalWeightKg
      if (sortBy === 'ratio_desc') return b.c2cRatio - a.c2cRatio
      return new Date(b.updatedAt || b.createdAt || 0).getTime() - new Date(a.updatedAt || a.createdAt || 0).getTime()
    })
  }, [scopedOrders, statusSlice, selectedStages, sortBy])

  const analytics: AggregatedOrderAnalytics = useMemo(
    () => aggregateOrderAnalytics(filteredOrders, scopedOrders),
    [filteredOrders, scopedOrders],
  )

  const stageFilterOptions = useMemo<MultiSelectOption[]>(() => {
    return ORDER_ANALYTICS_STAGE_OPTIONS.map((opt) => ({
      value: opt.key,
      label: opt.label,
      count: analytics.stageCounts[opt.key] || 0,
    }))
  }, [analytics.stageCounts])

  const staffOptions = useMemo<MultiSelectOption[]>(() => {
    const map = new Map<string, { label: string; count: number }>()
    for (const r of analyzedOrders) {
      const key = (r.createdBy || 'Unknown').trim()
      const low = key.toLowerCase()
      const prev = map.get(low)
      if (prev) prev.count += 1
      else map.set(low, { label: memberDisplayMap.get(low) || key, count: 1 })
    }
    return Array.from(map.entries())
      .map(([low, info]) => ({
        value: low,
        label: info.label,
        sub: `@${low}`,
        count: info.count,
      }))
      .sort((a, b) => a.label.localeCompare(b.label))
  }, [analyzedOrders, memberDisplayMap])

  const clientOptions = useMemo<MultiSelectOption[]>(() => {
    const map = new Map<string, { label: string; count: number }>()
    const addClient = (name: string, incCount: number) => {
      const clean = name.trim()
      if (!clean) return
      const low = clean.toLowerCase()
      const prev = map.get(low)
      if (prev) prev.count += incCount
      else map.set(low, { label: clean, count: incCount })
    }
    for (const r of analyzedOrders) addClient(r.clientName, 1)
    for (const c of savedClients) {
      if (c?.name) addClient(c.name, 0)
    }
    return Array.from(map.entries())
      .map(([low, info]) => ({ value: low, label: info.label, count: info.count }))
      .sort((a, b) => b.count - a.count || a.label.localeCompare(b.label))
  }, [analyzedOrders, savedClients])

  const referenceOptions = useMemo<MultiSelectOption[]>(() => {
    const map = new Map<string, { label: string; count: number }>()
    let noRefCount = 0
    const addRef = (val: string, incCount: number) => {
      const clean = val.trim()
      if (!clean) {
        noRefCount += incCount
        return
      }
      const low = clean.toLowerCase()
      const prev = map.get(low)
      if (prev) prev.count += incCount
      else map.set(low, { label: clean, count: incCount })
    }
    for (const r of analyzedOrders) addRef(r.referralSource, 1)
    for (const c of savedClients) {
      if (c?.referral_source) addRef(c.referral_source, 0)
    }
    const sorted = Array.from(map.entries())
      .map(([low, info]) => ({ value: low, label: info.label, count: info.count }))
      .sort((a, b) => b.count - a.count || a.label.localeCompare(b.label))
    return [{ value: '__none__', label: 'No Reference', count: noRefCount }, ...sorted]
  }, [analyzedOrders, savedClients])

  const toggleStageOption = (stage: OrderAnalyticsStage) => {
    if (statusSlice !== 'custom') {
      setStatusSlice('custom')
      setSelectedStages([stage])
      return
    }
    const next = selectedStages.includes(stage)
      ? selectedStages.filter((s) => s !== stage)
      : [...selectedStages, stage]
    if (next.length === 0) {
      setStatusSlice('all')
      setSelectedStages([])
    } else {
      setSelectedStages(next)
    }
  }

  const handleStageMultiChange = (next: string[]) => {
    if (next.length === 0) {
      setStatusSlice('all')
      setSelectedStages([])
    } else {
      setStatusSlice('custom')
      setSelectedStages(next as OrderAnalyticsStage[])
    }
  }

  const hasExtraFilters =
    statusSlice === 'custom' ||
    timeSlice !== 'overall' ||
    selectedStaff.length > 0 ||
    selectedClients.length > 0 ||
    selectedReferences.length > 0 ||
    search.trim().length > 0

  const resetAllFilters = () => {
    setStatusSlice('won')
    setSelectedStages([])
    setTimeSlice('overall')
    setSelectedStaff([])
    setSelectedClients([])
    setSelectedReferences([])
    setSearch('')
  }

  const handleExportExcel = async () => {
    if (filteredOrders.length === 0) {
      toast('No orders match the current filter to export.', 'err')
      return
    }
    try {
      const xlsxMod = await import('xlsx-js-style')
      const XLSX = xlsxMod.default || (xlsxMod as any)
      const sliceLabel = statusSlice === 'custom' && selectedStages.length > 0
        ? selectedStages.map((s) => ORDER_ANALYTICS_STAGE_OPTIONS.find((o) => o.key === s)?.shortLabel || s).join('+')
        : statusSlice.toUpperCase()
      const timeLabel = timeSlice === 'fy' ? `FY ${selectedFy}` : timeSlice === 'year' ? String(selectedYear) : timeSlice === 'month' ? selectedMonth : 'Overall'
      const staffLabel = selectedStaff.length === 0 ? 'All Staff' : selectedStaff.map((s) => `@${s}`).join(', ')
      const clientLabel = selectedClients.length === 0 ? 'All Clients' : `${selectedClients.length} Client(s)`
      const refLabel = selectedReferences.length === 0 ? 'All References' : `${selectedReferences.length} Ref(s)`
      const safeOrgName = (!org?.name || /^apollo(\s+storage\s+systems?)?$/i.test(org.name.trim()))
        ? 'Myriad Storage Systems'
        : org.name
      const wbOut = buildProfitSteelAnalyticsWorkbook({
        rows: filteredOrders,
        analytics,
        filterLabel: `${sliceLabel} · ${timeLabel} · ${staffLabel} · ${clientLabel} · ${refLabel}`,
        orgName: safeOrgName,
      })
      const safeSliceSlug = sliceLabel.replace(/[^A-Za-z0-9_+-]/g, '_').slice(0, 40)
      const fileName = `Myriad_${safeSliceSlug}_Profit_Steel_Analysis.xlsx`
      XLSX.writeFile(wbOut, fileName)
      toast(`Exported "${fileName}" with Executive Summary, Orders & System Details formulas!`, 'ok')
    } catch (e: any) {
      toast(`Export failed: ${e?.message || 'Error'}`, 'err')
    }
  }

  if (!isAdminOrOwner) {
    return (
      <div className="card p-6 text-center" style={{ margin: '32px auto', maxWidth: 600 }}>
        <div style={{ fontSize: '42px', marginBottom: '10px' }}>🔒</div>
        <h3 style={{ margin: 0, fontSize: '18px' }}>Owner / Admin Access Only</h3>
        <p className="muted mt-2">
          In-depth profit, Cut-to-Cut cost, steel requirement, and margin analytics are restricted to Organisation Owners and Admins.
        </p>
      </div>
    )
  }

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: '18px' }}>
      {/* Header Banner */}
      <div className="cr-hero">
        <div className="cr-hero-left">
          <div style={{ display: 'flex', alignItems: 'center', gap: '10px', flexWrap: 'wrap' }}>
            <h2 style={{ margin: 0, fontSize: '21px', fontWeight: 800, color: '#0f172a' }}>
              📊 Order Profit, Steel &amp; Cost Analytics
            </h2>
            <span className="chip primary font-mono" style={{ fontSize: '11px' }}>
              Won &amp; Lost Deep Intelligence
            </span>
          </div>
          <p className="muted" style={{ margin: '4px 0 0 0', fontSize: '13px' }}>
            Analyze Actual &amp; Cut-to-Cut (C2C) Profit, Steel tonnage (SP + Trolley), Transport, Accommodation, Installation, Powder Coating &amp; Labour across Won, Lost, and Active orders.
          </p>
        </div>

        <div className="cr-hero-actions" style={{ display: 'flex', gap: '8px', flexWrap: 'wrap' }}>
          <button
            type="button"
            className="btn ghost sm"
            onClick={loadData}
            disabled={loading}
            title="Refresh projects and recalculate"
          >
            ↻ Refresh
          </button>
          <button
            type="button"
            className="btn primary sm"
            onClick={handleExportExcel}
            disabled={loading || filteredOrders.length === 0}
            style={{ background: '#15803d', borderColor: '#166534' }}
          >
            📥 Export Analysis (.xlsx)
          </button>
        </div>
      </div>

      {/* Filter Toolbar + Presets + Multi-Select Order Stages */}
      <div className="card" style={{ padding: '14px 16px', display: 'flex', flexDirection: 'column', gap: '11px' }}>
        <div style={{ display: 'flex', gap: '8px', flexWrap: 'wrap', alignItems: 'center' }}>
          {(
            [
              { key: 'won', label: `✓ Won Orders (${analytics.wonCount})`, activeBg: '#15803d', activeBorder: '#166534' },
              { key: 'loss', label: `✕ Lost Orders (${analytics.lossCount})`, activeBg: '#b91c1c', activeBorder: '#991b1b' },
              { key: 'won_loss', label: `⚖️ Won + Lost (${analytics.wonCount + analytics.lossCount})`, activeBg: '#0f172a', activeBorder: '#0f172a' },
              { key: 'active', label: `⏳ Active Pipeline (${analytics.negotiatingCount + analytics.quotedCount})`, activeBg: '#1d4ed8', activeBorder: '#1e40af' },
              { key: 'all', label: `All Quotations (${scopedOrders.length})`, activeBg: '#475569', activeBorder: '#334155' },
            ] as const
          ).map((tabItem) => {
            const active = statusSlice === tabItem.key
            return (
              <button
                key={tabItem.key}
                type="button"
                className="btn sm"
                onClick={() => {
                  setStatusSlice(tabItem.key)
                  setSelectedStages([])
                }}
                style={{
                  background: active ? tabItem.activeBg : '#f8fafc',
                  color: active ? '#ffffff' : '#334155',
                  borderColor: active ? tabItem.activeBorder : '#cbd5e1',
                  fontWeight: 700,
                }}
              >
                {tabItem.label}
              </button>
            )
          })}
        </div>

        {/* Granular Order & Pipeline Stage Multi-Select Chips */}
        <div style={{ display: 'flex', gap: '6px', flexWrap: 'wrap', alignItems: 'center', padding: '8px 10px', background: '#f8fafc', borderRadius: '8px', border: '1px solid #e2e8f0' }}>
          <span style={{ fontSize: '11px', fontWeight: 700, color: '#475569', textTransform: 'uppercase', marginRight: '4px' }}>
            Order Stages (Multi-Select):
          </span>
          {ORDER_ANALYTICS_STAGE_OPTIONS.map((opt) => {
            const cnt = analytics.stageCounts[opt.key] || 0
            const isChecked = statusSlice === 'custom' && selectedStages.includes(opt.key)
            return (
              <button
                key={opt.key}
                type="button"
                onClick={() => toggleStageOption(opt.key)}
                title={`Toggle ${opt.label} (click multiple stages to combine)`}
                style={{
                  display: 'inline-flex',
                  alignItems: 'center',
                  gap: '5px',
                  padding: '4px 9px',
                  borderRadius: '999px',
                  border: `1px solid ${isChecked ? opt.color : opt.border}`,
                  background: isChecked ? opt.color : '#ffffff',
                  color: isChecked ? '#ffffff' : opt.color,
                  fontSize: '11.5px',
                  fontWeight: 700,
                  cursor: 'pointer',
                  boxShadow: isChecked ? '0 1px 4px rgba(15,23,42,0.16)' : 'none',
                }}
              >
                <span>{isChecked ? '☑' : '☐'}</span>
                <span>{opt.icon} {opt.label}</span>
                <span
                  className="font-mono"
                  style={{
                    fontSize: '10.5px',
                    padding: '0 5px',
                    borderRadius: '999px',
                    background: isChecked ? 'rgba(255,255,255,0.22)' : opt.bg,
                    color: isChecked ? '#ffffff' : opt.color,
                  }}
                >
                  {cnt}
                </span>
              </button>
            )
          })}
          {statusSlice === 'custom' && selectedStages.length > 0 && (
            <button
              type="button"
              className="btn ghost sm"
              onClick={() => {
                setStatusSlice('all')
                setSelectedStages([])
              }}
              style={{ fontSize: '11px', padding: '3px 8px', color: '#b91c1c', marginLeft: 'auto' }}
            >
              Clear Stages ×
            </button>
          )}
        </div>

        <div style={{ display: 'flex', gap: '8px', flexWrap: 'wrap', alignItems: 'center' }}>
          <input
            type="text"
            className="input sm"
            placeholder="Search order no, QTN no, client, ref, or staff…"
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            style={{ minWidth: '210px', flex: '1 1 210px' }}
          />

          <select
            className="select sm"
            value={timeSlice}
            onChange={(e) => setTimeSlice(e.target.value as TimeSlice)}
            title="Filter by Time Period"
          >
            <option value="overall">All Time (Overall)</option>
            <option value="fy">Financial Year (FY)</option>
            <option value="year">Calendar Year</option>
            <option value="month">Specific Month</option>
          </select>

          {timeSlice === 'fy' && (
            <select
              className="select sm"
              value={selectedFy}
              onChange={(e) => setSelectedFy(e.target.value)}
            >
              {availableFys.map((fy) => (
                <option key={fy} value={fy}>FY {fy}</option>
              ))}
            </select>
          )}

          {timeSlice === 'year' && (
            <select
              className="select sm"
              value={selectedYear}
              onChange={(e) => setSelectedYear(Number(e.target.value))}
            >
              {availableYears.map((y) => (
                <option key={y} value={y}>{y}</option>
              ))}
            </select>
          )}

          {timeSlice === 'month' && (
            <select
              className="select sm"
              value={selectedMonth}
              onChange={(e) => setSelectedMonth(e.target.value)}
            >
              {availableMonths.map((m) => (
                <option key={m.value} value={m.value}>{m.label}</option>
              ))}
            </select>
          )}

          <MultiSelectFilter
            label="Stages"
            allLabel="Preset / All"
            options={stageFilterOptions}
            selected={statusSlice === 'custom' ? selectedStages : []}
            onChange={handleStageMultiChange}
            searchPlaceholder="Search stages…"
            minWidth={165}
            title="Select one or multiple order stages"
          />

          <MultiSelectFilter
            label="Client"
            allLabel="All Clients"
            options={clientOptions}
            selected={selectedClients}
            onChange={setSelectedClients}
            searchPlaceholder="Search clients…"
            minWidth={175}
            title="Select one or multiple clients"
          />

          <MultiSelectFilter
            label="Reference"
            allLabel="All References"
            options={referenceOptions}
            selected={selectedReferences}
            onChange={setSelectedReferences}
            searchPlaceholder="Search references…"
            minWidth={175}
            title="Select one or multiple references"
          />

          <MultiSelectFilter
            label="Staff"
            allLabel="All Staff"
            options={staffOptions}
            selected={selectedStaff}
            onChange={setSelectedStaff}
            searchPlaceholder="Search staff…"
            minWidth={165}
            title="Select one or multiple staff members"
          />

          <select
            className="select sm"
            value={sortBy}
            onChange={(e) => setSortBy(e.target.value as SortMode)}
            title="Sort Orders"
          >
            <option value="newest">Sort: Latest Updated</option>
            <option value="c2c_profit_desc">Sort: Highest C2C Profit</option>
            <option value="value_desc">Sort: Highest Order Value</option>
            <option value="steel_desc">Sort: Highest Steel (kg)</option>
            <option value="ratio_desc">Sort: Highest C2C Ratio (₹/kg)</option>
          </select>

          {hasExtraFilters && (
            <button
              type="button"
              className="btn ghost sm"
              onClick={resetAllFilters}
              style={{ color: '#b91c1c', fontWeight: 700, borderColor: '#fecaca', background: '#fef2f2' }}
            >
              Reset Filters
            </button>
          )}
        </div>
      </div>

      {loading ? (
        <div className="card p-6 text-center">
          <Spinner />
          <p className="muted mt-2" style={{ fontSize: '13px' }}>
            Analyzing quotation profits, steel weights, transport &amp; accommodation…
          </p>
        </div>
      ) : (
        <>
          {/* Won vs Lost Head-to-Head Summary Strip */}
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(260px, 1fr))', gap: '12px' }}>
            <div className="card" style={{ padding: '14px 16px', borderLeft: '4px solid #16a34a', background: '#f0fdf4' }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                <span style={{ fontSize: '11.5px', fontWeight: 700, color: '#166534', textTransform: 'uppercase' }}>
                  ✓ Won Orders Snapshot ({analytics.wonCount})
                </span>
                <span className="chip ok sm font-mono" style={{ fontSize: '10.5px' }}>
                  Win Rate: {analytics.winRatePct}%
                </span>
              </div>
              <div style={{ fontSize: '20px', fontWeight: 800, color: '#0f172a', fontFamily: 'monospace', marginTop: '6px' }}>
                {inr(analytics.wonValueWithGst)}
                <span style={{ fontSize: '11px', fontWeight: 600, color: '#15803d', marginLeft: '6px' }}>Incl. GST</span>
              </div>
              <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '11.5px', color: '#334155', marginTop: '6px', flexWrap: 'wrap', gap: '6px' }}>
                <span>
                  C2C Profit: <strong style={{ color: '#15803d', fontFamily: 'monospace' }}>{inr(analytics.wonC2CProfit)} ({analytics.wonC2CMarginPct}%)</strong>
                </span>
                <span>Steel: <strong style={{ fontFamily: 'monospace' }}>{kg(analytics.wonSteelKg)}</strong> ({(analytics.wonSteelKg / 1000).toFixed(2)} MT)</span>
              </div>
            </div>

            <div className="card" style={{ padding: '14px 16px', borderLeft: '4px solid #dc2626', background: '#fef2f2' }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                <span style={{ fontSize: '11.5px', fontWeight: 700, color: '#991b1b', textTransform: 'uppercase' }}>
                  ✕ Lost Orders Snapshot ({analytics.lossCount})
                </span>
                <span className="chip sm font-mono" style={{ fontSize: '10.5px', background: '#fee2e2', color: '#991b1b', borderColor: '#fecaca' }}>
                  Excl. GST: {inr(analytics.lossValueBeforeGst)}
                </span>
              </div>
              <div style={{ fontSize: '20px', fontWeight: 800, color: '#0f172a', fontFamily: 'monospace', marginTop: '6px' }}>
                {inr(analytics.lossValueWithGst)}
                <span style={{ fontSize: '11px', fontWeight: 600, color: '#b91c1c', marginLeft: '6px' }}>Missed Incl. GST</span>
              </div>
              <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: '11.5px', color: '#334155', marginTop: '6px', flexWrap: 'wrap', gap: '6px' }}>
                <span>
                  C2C Profit Missed: <strong style={{ color: '#b91c1c', fontFamily: 'monospace' }}>{inr(analytics.lossC2CProfit)} ({analytics.lossC2CMarginPct}%)</strong>
                </span>
                <span>Steel: <strong style={{ fontFamily: 'monospace' }}>{kg(analytics.lossSteelKg)}</strong> ({(analytics.lossSteelKg / 1000).toFixed(2)} MT)</span>
              </div>
            </div>
          </div>

          {/* Section 1: Selected Slice Financial & C2C Profit Overview */}
          <div className="card" style={{ padding: '16px 18px' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '12px', flexWrap: 'wrap', gap: '8px' }}>
              <h3 style={{ margin: 0, fontSize: '15px', fontWeight: 800, color: '#0f172a' }}>
                💰 Profit, Revenue &amp; Logistics Summary ({analytics.orderCount} {analytics.orderCount === 1 ? 'Order' : 'Orders'})
              </h3>
              <span className="tiny muted font-mono">
                {analytics.totalSets} Sets · {analytics.totalBays} Bays · {count(analytics.totalBodies)} Bodies
              </span>
            </div>

            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(195px, 1fr))', gap: '10px' }}>
              <MetricBox
                label="Total Order Value (Incl. GST)"
                value={inr(analytics.totalWithGst)}
                sub={`Before GST: ${inr(analytics.totalBeforeGst)} · GST: ${inr(analytics.totalGst)}`}
                accent="#1d4ed8"
                bg="#eff6ff"
              />
              <MetricBox
                label="Total Cut-to-Cut (C2C) Profit"
                value={inr(analytics.totalC2CProfit)}
                badge={`${analytics.avgC2CMarginPct}%`}
                sub={`Margin on Sales: ${analytics.avgC2CMarginPct}% · Markup: ${analytics.avgC2CMarkupPct}% · Base: ${inr(analytics.totalC2CCostBase)}`}
                accent={analytics.totalC2CProfit >= 0 ? '#15803d' : '#b91c1c'}
                bg="#f0fdf4"
              />
              <MetricBox
                label="C2C Total (Profit + Labour)"
                value={inr(analytics.totalC2CTotal)}
                badge={`₹${analytics.weightedC2CRatio.toFixed(0)}/kg`}
                sub={`Weighted Ratio: ₹${analytics.weightedC2CRatio.toFixed(2)}/kg · C2C Labour: ${inr(analytics.totalC2CLabour)}`}
                accent="#047857"
                bg="#ecfdf5"
              />
              <MetricBox
                label="Actual Quotation Profit"
                value={inr(analytics.totalActualProfit)}
                badge={`${analytics.avgActualMarginPct}%`}
                sub={`On Cost: ${analytics.avgActualMarginPct}% · On Sales: ${analytics.avgActualProfitOnSalesPct}% · Base: ${inr(analytics.totalActualCostBase)}`}
                accent="#7c3aed"
                bg="#f5f3ff"
              />
              <MetricBox
                label="Total Ex-Works Value"
                value={inr(analytics.totalExWorks)}
                sub={`Discounts Given: ${inr(analytics.totalDiscountAmount)}`}
                accent="#0f172a"
                bg="#f8fafc"
              />
              <MetricBox
                label="Total Transportation (Trans)"
                value={inr(analytics.totalTransport)}
                sub="Combined freight across orders"
                accent="#0369a1"
                bg="#f0f9ff"
              />
              <MetricBox
                label="Total Accommodation (Acco)"
                value={inr(analytics.totalAccommodation)}
                sub="Combined site boarding/lodging"
                accent="#0369a1"
                bg="#f0f9ff"
              />
              <MetricBox
                label="Total Installation & Extra"
                value={inr(analytics.totalInstallation + analytics.totalExtraCharges)}
                sub={`Inst: ${inr(analytics.totalInstallation)} · Extra: ${inr(analytics.totalExtraCharges)}`}
                accent="#b45309"
                bg="#fffbeb"
              />
            </div>
          </div>

          {/* Section 2: In-Depth Steel, Raw Material, Powder Coating & Factory Labour */}
          <div className="card" style={{ padding: '16px 18px' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '12px', flexWrap: 'wrap', gap: '8px' }}>
              <h3 style={{ margin: 0, fontSize: '15px', fontWeight: 800, color: '#0f172a' }}>
                🏗️ In-Depth Steel Requirement, Powder Coating &amp; Factory Labour
              </h3>
              <span className="chip primary font-mono" style={{ fontSize: '11.5px', fontWeight: 700 }}>
                Total Steel Required: {kg(analytics.totalSteelKg)} ({analytics.totalSteelTons.toFixed(3)} MT)
              </span>
            </div>

            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(210px, 1fr))', gap: '10px', marginBottom: '12px' }}>
              <MetricBox
                label="Combined Steel Weight (J44)"
                value={`${analytics.totalSteelKg.toLocaleString('en-IN')} kg`}
                sub={`${analytics.totalSteelTons.toFixed(3)} Metric Tons · w/ Machine: ${kg(analytics.totalWeightWithMachineKg)}`}
                accent="#0f172a"
                bg="#f1f5f9"
              />
              <MetricBox
                label="Sheet & Section SP Steel (J36)"
                value={`${analytics.totalSpKg.toLocaleString('en-IN')} kg`}
                sub={`Net: ${kg(analytics.totalSpNetKg)} + Waste (7%): ${kg(analytics.totalSpWasteKg)} · Cost: ${inr(analytics.totalSpCost)}`}
                accent="#1e40af"
                bg="#eff6ff"
              />
              <MetricBox
                label="Trolley Steel Weight (J42)"
                value={`${analytics.totalTrolleyKg.toLocaleString('en-IN')} kg`}
                sub={`Net: ${kg(analytics.totalTrolleyNetKg)} + Waste: ${kg(analytics.totalTrolleyWasteKg)} · Cost: ${inr(analytics.totalTrolleyCost)}`}
                accent="#1e40af"
                bg="#eff6ff"
              />
              <MetricBox
                label="Powder Coating Total (E39)"
                value={inr(analytics.totalPowderCost)}
                sub="Total finish & powder coat cost"
                accent="#9333ea"
                bg="#faf5ff"
              />
              <MetricBox
                label="Factory Labour Total (N50 / N54)"
                value={inr(analytics.totalLabourSubtotal)}
                sub={`Steel Lab: ${inr(analytics.totalSteelLabour)} · Fitting: ${inr(analytics.totalFittingLabour)} · Clips: ${inr(analytics.totalClipsCost)}`}
                accent="#b45309"
                bg="#fffbeb"
              />
            </div>

            {/* Model Units Breakdown Strip */}
            <div
              style={{
                display: 'flex',
                alignItems: 'center',
                gap: '10px',
                flexWrap: 'wrap',
                padding: '10px 12px',
                background: '#f8fafc',
                borderRadius: '8px',
                border: '1px solid #e2e8f0',
              }}
            >
              <span style={{ fontSize: '11.5px', fontWeight: 700, color: '#475569', textTransform: 'uppercase' }}>
                Compactor Units Required:
              </span>
              {(['DFMU', 'SFMU', 'SFFU', 'DFFU', 'DFMU-D'] as const).map((code) => (
                <span
                  key={code}
                  className="chip sm font-mono"
                  style={{
                    background: (analytics.modelQuantities[code] || 0) > 0 ? '#e0e7ff' : '#f1f5f9',
                    color: (analytics.modelQuantities[code] || 0) > 0 ? '#3730a3' : '#64748b',
                    borderColor: (analytics.modelQuantities[code] || 0) > 0 ? '#c7d2fe' : '#e2e8f0',
                    fontWeight: 700,
                  }}
                >
                  {code}: {analytics.modelQuantities[code] || 0}
                </span>
              ))}
              <span className="tiny muted font-mono" style={{ marginLeft: 'auto' }}>
                Total Bodies: <strong>{count(analytics.totalBodies)}</strong> · Bays: <strong>{count(analytics.totalBays)}</strong> · Sets: <strong>{count(analytics.totalSets)}</strong>
              </span>
            </div>
          </div>

          {/* Section 3: Order-by-Order Deep Breakdown Table */}
          <div className="card" style={{ padding: '16px 18px' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '12px', flexWrap: 'wrap', gap: '8px' }}>
              <h3 style={{ margin: 0, fontSize: '15px', fontWeight: 800, color: '#0f172a' }}>
                📋 Detailed Order-Wise Profit &amp; Steel Breakdown ({filteredOrders.length})
              </h3>
              <span className="tiny muted">Click "Systems" on any row to expand system-level steel, labour, and C2C breakdown</span>
            </div>

            {filteredOrders.length === 0 ? (
              <div style={{ padding: '32px 16px', textAlign: 'center', color: '#64748b', fontSize: '13px' }}>
                No orders match the current filters. Try switching between Won, Lost, Active, or All Quotations.
              </div>
            ) : (
              <div className="cr-table-wrap" style={{ overflowX: 'auto' }}>
                <table className="cr-table" style={{ minWidth: '1080px' }}>
                  <thead>
                    <tr>
                      <th style={{ width: '18%' }}>Quotation / Client</th>
                      <th style={{ width: '9%' }}>Status</th>
                      <th style={{ width: '9%' }}>Bays &amp; Sets</th>
                      <th style={{ width: '11%', textAlign: 'right' }}>Order Value</th>
                      <th style={{ width: '11%', textAlign: 'right' }}>Steel (kg / MT)</th>
                      <th style={{ width: '12%', textAlign: 'right' }}>Trans + Acco + Inst</th>
                      <th style={{ width: '10%', textAlign: 'right' }}>C2C Profit</th>
                      <th style={{ width: '9%', textAlign: 'right' }}>C2C Ratio</th>
                      <th style={{ width: '11%', textAlign: 'right' }}>Action</th>
                    </tr>
                  </thead>
                  <tbody>
                    {filteredOrders.map((r) => {
                      const isOpen = expandedOrderIds.has(r.id)
                      const stageColors = getOrderStageColors(r.project.status)
                      const statusBg = stageColors.bg
                      const statusColor = stageColors.color

                      return (
                        <Fragment key={r.id}>
                          <tr>
                            <td>
                              <div style={{ fontWeight: 700, color: '#0f172a', fontSize: '12.5px' }}>{r.name}</div>
                              <div className="tiny muted" style={{ fontSize: '11px', display: 'flex', flexWrap: 'wrap', gap: '4px', alignItems: 'center' }}>
                                <span>{r.clientName}</span>
                                {r.referralSource && (
                                  <span className="chip sm" style={{ fontSize: '10px', padding: '0 5px', background: '#f1f5f9', borderColor: '#cbd5e1', color: '#475569' }}>
                                    Ref: {r.referralSource}
                                  </span>
                                )}
                                <span>· @{r.createdBy}</span>
                              </div>
                              <div className="tiny muted font-mono" style={{ fontSize: '10px' }}>
                                {r.orderNo ? `${r.orderNo} · ` : ''}{r.qtnNo || r.id.slice(0, 8)} · {timeAgo(r.updatedAt || r.createdAt)}
                              </div>
                            </td>

                            <td>
                              <span
                                className="chip sm font-mono"
                                style={{ background: statusBg, color: statusColor, borderColor: 'transparent', fontWeight: 700, fontSize: '10.5px' }}
                              >
                                {r.statusLabel}
                              </span>
                            </td>

                            <td>
                              <div style={{ fontWeight: 700, fontSize: '12px', color: '#0f172a' }}>
                                {r.totalBays} Bays
                              </div>
                              <div className="tiny muted font-mono" style={{ fontSize: '10.5px' }}>
                                {r.totalSets} Sets · {r.systemCount} Sys
                              </div>
                            </td>

                            <td style={{ textAlign: 'right', fontFamily: 'monospace' }}>
                              <strong style={{ color: '#0f172a', fontSize: '12.5px', display: 'block' }}>{inr(r.withGst)}</strong>
                              <span className="tiny muted" style={{ fontSize: '10px' }}>
                                Excl: {inr(r.beforeGst)}
                              </span>
                            </td>

                            <td style={{ textAlign: 'right', fontFamily: 'monospace' }}>
                              <strong style={{ color: '#1e3a8a', fontSize: '12.5px', display: 'block' }}>
                                {r.totalWeightKg.toLocaleString('en-IN')} kg
                              </strong>
                              <span className="tiny muted" style={{ fontSize: '10px' }}>
                                {(r.totalWeightKg / 1000).toFixed(3)} MT · SP: {Math.round(r.spTotalKg)}
                              </span>
                            </td>

                            <td style={{ textAlign: 'right', fontFamily: 'monospace', fontSize: '11px', color: '#334155' }}>
                              <div>T: {inr(r.transport)} · A: {inr(r.accommodation)}</div>
                              <div className="tiny muted">Inst: {inr(r.installation)}</div>
                            </td>

                            <td style={{ textAlign: 'right', fontFamily: 'monospace' }}>
                              <strong style={{ color: r.c2cProfit >= 0 ? '#15803d' : '#b91c1c', fontSize: '12.5px', display: 'block' }}>
                                {inr(r.c2cProfit)} ({r.c2cProfitPct}%)
                              </strong>
                              <span className="tiny muted" style={{ fontSize: '10px' }}>
                                Act: {inr(r.actualProfit)} ({r.actualMarginPct}%)
                              </span>
                            </td>

                            <td style={{ textAlign: 'right', fontFamily: 'monospace' }}>
                              <strong style={{ color: '#0f172a', fontSize: '12px', display: 'block' }}>
                                ₹{r.c2cRatio.toFixed(2)}/kg
                              </strong>
                              <span className="tiny muted" style={{ fontSize: '10px' }}>
                                C2C Tot: {inr(r.c2cTotal)}
                              </span>
                            </td>

                            <td style={{ textAlign: 'right' }}>
                              <div style={{ display: 'inline-flex', gap: '4px', justifyContent: 'flex-end' }}>
                                {r.systems.length > 0 && (
                                  <button
                                    type="button"
                                    className="btn ghost sm"
                                    onClick={() => {
                                      setExpandedOrderIds((prev) => {
                                        const next = new Set(prev)
                                        if (next.has(r.id)) next.delete(r.id)
                                        else next.add(r.id)
                                        return next
                                      })
                                    }}
                                    style={{ padding: '4px 7px', fontSize: '11px' }}
                                  >
                                    {isOpen ? 'Hide ▴' : 'Details ▾'}
                                  </button>
                                )}
                                <button
                                  type="button"
                                  className="cr-btn-open"
                                  onClick={() => onOpenProject(r.id)}
                                  style={{ padding: '4px 8px', fontSize: '11px' }}
                                >
                                  Open →
                                </button>
                              </div>
                            </td>
                          </tr>

                          {isOpen && (
                            <tr>
                              <td colSpan={9} style={{ background: '#f8fafc', padding: '10px 14px' }}>
                                <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                                  <div style={{ display: 'flex', gap: '16px', flexWrap: 'wrap', fontSize: '11.5px', color: '#334155' }}>
                                    <span><strong>Ex-Works:</strong> {inr(r.exWorks)}</span>
                                    <span><strong>C2C Cost Base:</strong> {inr(r.c2cCostBase)}</span>
                                    <span><strong>Actual Cost Base:</strong> {inr(r.actualCostBase)} ({r.profitPct}% profit / {r.discountPct}% disc)</span>
                                    <span><strong>Powder Coating:</strong> {inr(r.powderTotal)}</span>
                                    <span><strong>Total Labour:</strong> {inr(r.labourSubtotal)} (Steel: {inr(r.steelLabour)} + Fit: {inr(r.fittingLabour)})</span>
                                    <span><strong>Bodies:</strong> {r.totalBodies}</span>
                                  </div>

                                  <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(260px, 1fr))', gap: '8px' }}>
                                    {r.systems.map((sys, sIdx) => (
                                      <div
                                        key={`${r.id}-sys-${sIdx}`}
                                        style={{
                                          background: '#ffffff',
                                          border: '1px solid #e2e8f0',
                                          borderRadius: '6px',
                                          padding: '8px 10px',
                                          fontSize: '11.5px',
                                        }}
                                      >
                                        <div style={{ display: 'flex', justifyContent: 'space-between', fontWeight: 700, color: '#0f172a', marginBottom: '4px' }}>
                                          <span>{sys.name} ({sys.bay} Bay · {sys.sets} {sys.sets === 1 ? 'Set' : 'Sets'})</span>
                                          <span className="font-mono" style={{ color: '#15803d' }}>C2C Profit: {inr(sys.c2cProfit)}</span>
                                        </div>
                                        <div className="tiny muted font-mono" style={{ marginBottom: '4px' }}>
                                          Models: {sys.models.map((m) => `${m.code}×${m.qty}`).join(', ') || '—'} · Bodies: {sys.bodies}
                                        </div>
                                        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '3px', fontSize: '11px', color: '#475569' }}>
                                          <span>SP Steel: <strong>{kg(sys.spTotalKg)}</strong></span>
                                          <span>Trolley: <strong>{kg(sys.trolleyTotalKg)}</strong></span>
                                          <span>Total Steel: <strong>{kg(sys.totalWeightKg)}</strong></span>
                                          <span>Powder: <strong>{inr(sys.powderTotal)}</strong></span>
                                          <span>Ex-Works: <strong>{inr(sys.exWorks)}</strong></span>
                                          <span>Labour: <strong>{inr(sys.labourSubtotal)}</strong></span>
                                        </div>
                                      </div>
                                    ))}
                                  </div>
                                </div>
                              </td>
                            </tr>
                          )}
                        </Fragment>
                      )
                    })}
                  </tbody>
                  <tfoot>
                    <tr style={{ background: '#f1f5f9', fontWeight: 800, borderTop: '2px solid #cbd5e1' }}>
                      <td>TOTAL ({analytics.orderCount} Orders)</td>
                      <td>—</td>
                      <td className="font-mono">{analytics.totalBays}B · {analytics.totalSets}S</td>
                      <td style={{ textAlign: 'right' }} className="font-mono">{inr(analytics.totalWithGst)}</td>
                      <td style={{ textAlign: 'right' }} className="font-mono">
                        {analytics.totalSteelKg.toLocaleString('en-IN')} kg ({analytics.totalSteelTons.toFixed(2)} MT)
                      </td>
                      <td style={{ textAlign: 'right' }} className="font-mono">
                        T:{inr(analytics.totalTransport)} · A:{inr(analytics.totalAccommodation)}
                      </td>
                      <td style={{ textAlign: 'right', color: analytics.totalC2CProfit >= 0 ? '#15803d' : '#b91c1c' }} className="font-mono">
                        {inr(analytics.totalC2CProfit)} ({analytics.avgC2CMarginPct}%)
                      </td>
                      <td style={{ textAlign: 'right' }} className="font-mono">₹{analytics.weightedC2CRatio.toFixed(2)}/kg</td>
                      <td />
                    </tr>
                  </tfoot>
                </table>
              </div>
            )}
          </div>
        </>
      )}
    </div>
  )
}

function MetricBox({
  label,
  value,
  sub,
  badge,
  accent,
  bg,
}: {
  label: string
  value: string
  sub?: string
  badge?: string
  accent: string
  bg: string
}) {
  return (
    <div
      style={{
        background: bg,
        border: '1px solid #e2e8f0',
        borderLeft: `3.5px solid ${accent}`,
        borderRadius: '8px',
        padding: '10px 12px',
      }}
    >
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '6px' }}>
        <div style={{ fontSize: '11px', fontWeight: 700, color: '#475569', textTransform: 'uppercase', letterSpacing: '0.02em' }}>
          {label}
        </div>
        {badge && (
          <span
            className="font-mono"
            style={{
              fontSize: '11px',
              fontWeight: 800,
              color: accent,
              background: '#ffffff',
              border: `1px solid ${accent}33`,
              borderRadius: '999px',
              padding: '1px 7px',
              whiteSpace: 'nowrap',
            }}
          >
            {badge}
          </span>
        )}
      </div>
      <div style={{ fontSize: '17px', fontWeight: 800, color: accent, fontFamily: 'monospace', marginTop: '4px' }}>
        {value}
      </div>
      {sub && (
        <div style={{ fontSize: '10.5px', color: '#64748b', marginTop: '3px', lineHeight: 1.35 }}>
          {sub}
        </div>
      )}
    </div>
  )
}
