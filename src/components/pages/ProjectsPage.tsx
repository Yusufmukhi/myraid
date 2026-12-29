import { Fragment, useEffect, useMemo, useRef, useState } from 'react'
import { api, Member, mergeProjectLocks, Org, Project, ProjectStatus, Session, tokenStore } from '../../lib/api'
import { deleteProject, filterShareableStaffMembers, isShareableStaffRole } from '../../lib/permissions'
import { inr, resolveQuotationAmounts, timeAgo } from '../../lib/format'
import {
  getAllowedQuoteSelectStatuses,
  getOrderStageColors,
  getOrderStageLabel,
  isSpecialDiscountProject,
  isWonOrderStatus,
  OrderDetails,
} from '../../lib/orderWorkflow'
import {
  getEffectiveProjectSharedWith,
  getSavedClients,
  isQuotationSharedWithUser,
  resolveSharedStaffNames,
} from '../../lib/clientDirectory'
import { PendingOrderModal } from '../ui/PendingOrderModal'
import { useOrgSync } from '../../lib/orgSync'
import { getReminderCreator, matchesDateRange } from '../../lib/userRecent'
import {
  buildOfficialQtnNo,
  buildRevisionSummary,
  formatPdfDate,
  getAvailableFiscalYears,
  getFiscalYear,
  getProjectFiscalYear,
  groupProjectsIntoFolders,
  matchesFiscalYearFilter,
  parseRevision,
  ProjectFolder,
} from '../../lib/revision'
import { EmptyGuide, Icon, Spinner, useUI } from '../ui'
import { getViewState, setViewState } from '../../lib/viewState'

interface Props {
  session: Session
  org: Org
  currentProjectId: string | null
  initialProjects?: Project[]
  onOpenProject: (projectId: string) => void
  onOpenCadStudio?: (projectId: string) => void
  onNewProject: () => void
  onProjectsChanged?: () => void
  initialScope?: 'all' | 'mine' | 'shared'
  onSessionChange?: (s: Session) => void
}

type SortField = 'updated_at' | 'name' | 'total' | 'created_at'

const DEFAULT_VISIBLE_LIMIT = 50

export function ProjectsPage({ session, org, currentProjectId, initialProjects, onOpenProject, onOpenCadStudio, onNewProject, onProjectsChanged, initialScope, onSessionChange }: Props) {
  const { toast, confirm } = useUI()
  const isAdminOrOwner = org.role === 'owner' || org.role === 'admin'
  const [projects, setProjects] = useState<Project[]>(() => initialProjects || [])
  const [loading, setLoading] = useState<boolean>(() => !(initialProjects && initialProjects.length > 0))
  const [refreshing, setRefreshing] = useState(false)
  const [search, setSearch] = useState(() => getViewState<string>('projects:search', ''))
  const [debouncedSearch, setDebouncedSearch] = useState(() => getViewState<string>('projects:search', ''))
  const [visibleLimit, setVisibleLimit] = useState(DEFAULT_VISIBLE_LIMIT)
  const searchJsonCacheRef = useRef<Map<string, string>>(new Map())

  useEffect(() => {
    setViewState('projects:search', search)
    if (!search) {
      setDebouncedSearch('')
      return
    }
    const timer = setTimeout(() => setDebouncedSearch(search), 120)
    return () => clearTimeout(timer)
  }, [search])
  type SearchField = 'qtn' | 'client' | 'referral' | 'address' | 'contact' | 'amount' | 'description' | 'specs' | 'all'
  const [searchType, setSearchType] = useState<SearchField>('qtn')
  const savedClients = useMemo(() => {
    try {
      return getSavedClients(org.id)
    } catch {
      return []
    }
  }, [org.id])
  const [statusFilter, setStatusFilter] = useState<string>(() => getViewState<string>('projects:statusFilter', 'all'))
  const [staffFilter, setStaffFilter] = useState<string>(() => getViewState<string>('projects:staffFilter', 'all'))
  const [orgMembersList, setOrgMembersList] = useState<Member[]>([])
  const [scopeFilter, setScopeFilter] = useState<'all' | 'mine' | 'shared' | 'reminders'>(initialScope || 'all')
  const [showArchived, setShowArchived] = useState<boolean>(() => getViewState<boolean>('projects:showArchived', false))
  const [filtersOpen, setFiltersOpen] = useState(false)
  useEffect(() => { setViewState('projects:statusFilter', statusFilter) }, [statusFilter])
  useEffect(() => { setViewState('projects:staffFilter', staffFilter) }, [staffFilter])
  useEffect(() => { setViewState('projects:showArchived', showArchived) }, [showArchived])
  useEffect(() => {
    if (!session?.token || !org?.id) return
    if (org.role === 'owner' || org.role === 'admin') {
      api.orgMembers(session.token, org.id)
        .then((list) => {
          if (Array.isArray(list)) setOrgMembersList(list)
        })
        .catch(() => {})
    }
  }, [session?.token, org?.id, org?.role])
  const [dateFrom, setDateFrom] = useState('')
  const [dateTo, setDateTo] = useState('')
  const [selectionMode, setSelectionMode] = useState(false)
  const currentFy = useMemo(() => getFiscalYear(), [])
  const [selectedFys, setSelectedFys] = useState<string[]>(() => [getFiscalYear()])
  const [fyUserEdited, setFyUserEdited] = useState(false)
  const [fyDropdownOpen, setFyDropdownOpen] = useState(false)
  const fyDropdownRef = useRef<HTMLDivElement>(null)

  useEffect(() => {
    if (!fyDropdownOpen) return
    const handleOutsideClick = (e: MouseEvent) => {
      if (fyDropdownRef.current && !fyDropdownRef.current.contains(e.target as Node)) {
        setFyDropdownOpen(false)
      }
    }
    document.addEventListener('mousedown', handleOutsideClick)
    return () => document.removeEventListener('mousedown', handleOutsideClick)
  }, [fyDropdownOpen])

  const { availableFys, fyCounts } = useMemo(() => {
    const counts: Record<string, number> = {}
    for (const p of projects || []) {
      const fy = getProjectFiscalYear(p)
      counts[fy] = (counts[fy] || 0) + 1
    }
    const list = getAvailableFiscalYears(projects || [], currentFy)
    return { availableFys: list, fyCounts: counts }
  }, [projects, currentFy])

  const toggleAllFys = () => {
    setFyUserEdited(true)
    setSelectedFys((prev) => (prev.includes('ALL') ? [currentFy] : ['ALL']))
  }

  const toggleSingleFy = (fy: string) => {
    setFyUserEdited(true)
    setSelectedFys((prev) => {
      if (prev.includes('ALL')) {
        return [fy]
      }
      if (prev.includes(fy)) {
        const next = prev.filter((item) => item !== fy)
        return next.length > 0 ? next : ['ALL']
      }
      return [...prev, fy]
    })
  }

  const fyButtonLabel = useMemo(() => {
    if (selectedFys.includes('ALL')) return 'All FY'
    if (selectedFys.length === 1) {
      const only = selectedFys[0]
      return only === currentFy ? `FY ${only} (Current)` : `FY ${only}`
    }
    return `FY (${selectedFys.length} selected)`
  }, [selectedFys, currentFy])
  const [sortBy, setSortBy] = useState<SortField>(() => getViewState<SortField>('projects:sortBy', 'updated_at'))
  const [sortAsc, setSortAsc] = useState(false)
  const [viewMode, setViewMode] = useState<'folders' | 'flat' | 'pipeline'>(() => getViewState<'folders' | 'flat' | 'pipeline'>('projects:viewMode', 'folders'))
  useEffect(() => { setViewState('projects:sortBy', sortBy) }, [sortBy])
  useEffect(() => { setViewState('projects:viewMode', viewMode) }, [viewMode])
  // By default, all folders are closed (collapsed) until clicked
  const [openFolders, setOpenFolders] = useState<Record<string, boolean>>({})

  useEffect(() => {
    if (initialScope) {
      setScopeFilter(initialScope)
    }
  }, [initialScope])

  const toggleFolder = (folderId: string) => {
    setOpenFolders((prev) => ({
      ...prev,
      [folderId]: !prev[folderId],
    }))
  }

  const expandAllFolders = () => {
    const map: Record<string, boolean> = {}
    for (const f of projectFolders) {
      map[f.id] = true
    }
    setOpenFolders(map)
  }

  const collapseAllFolders = () => {
    setOpenFolders({})
  }

  // Modals state
  const [reviseProj, setReviseProj] = useState<Project | null>(null)
  const [revName, setRevName] = useState('')
  const [renameProj, setRenameProj] = useState<Project | null>(null)
  const [newName, setNewName] = useState('')
  const [duplicateProj, setDuplicateProj] = useState<Project | null>(null)
  const [dupName, setDupName] = useState('')
  const [dupUseLatest, setDupUseLatest] = useState(false)
  const [shareProj, setShareProj] = useState<Project | null>(null)
  const [shareMembers, setShareMembers] = useState<Member[]>([])
  const [loadingMembers, setLoadingMembers] = useState(false)

  // Batch selection and deletion state
  const [selectedIds, setSelectedIds] = useState<Set<string>>(new Set())
  const [singleDeleteProj, setSingleDeleteProj] = useState<Project | null>(null)
  const [confirmNameInput, setConfirmNameInput] = useState('')
  const [deletingSingle, setDeletingSingle] = useState(false)

  const [showBatchDeleteModal, setShowBatchDeleteModal] = useState(false)
  const [batchDeletePassword, setBatchDeletePassword] = useState('')
  const [batchDeleteError, setBatchDeleteError] = useState('')
  const [deletingBatch, setDeletingBatch] = useState(false)

  const ensureNotLockedByOther = (p: Project): boolean => {
    if (p.active_lock && !p.active_lock.is_mine) {
      toast(`"${p.name}" is currently open by @${p.active_lock.username} — cannot change until they close it.`, 'err')
      return false
    }
    return true
  }

  const openShareModal = async (p: Project) => {
    if (!ensureNotLockedByOther(p)) return
    setShareProj(p)
    setLoadingMembers(true)
    try {
      const list = await api.orgMembers(session.token, org.id)
      setShareMembers(Array.isArray(list) ? list : [])
    } catch {
      setShareMembers([])
    } finally {
      setLoadingMembers(false)
    }
  }

  const handleToggleShare = async (targetUsername: string) => {
    if (!shareProj) return
    const currentShared = Array.isArray(shareProj.summary?.shared_with)
      ? [...shareProj.summary.shared_with]
      : []
    let updated: string[]
    if (currentShared.includes(targetUsername)) {
      updated = currentShared.filter((u) => u !== targetUsername)
    } else {
      const targetMember = (shareMembers || []).find((m) => m.username === targetUsername)
      if (targetMember && !isShareableStaffRole(targetMember.role)) {
        toast('Quotations can only be shared with Staff members.', 'err')
        return
      }
      updated = [...currentShared, targetUsername]
    }
    try {
      await api.projectShare(session.token, shareProj.id, updated)
      const nextSummary = { ...(shareProj.summary || {}), shared_with: updated }
      setShareProj({ ...shareProj, summary: nextSummary })
      toast(
        updated.includes(targetUsername)
          ? `Quotation shared with @${targetUsername}`
          : `Access revoked for @${targetUsername}`,
      )
      loadProjects()
      onProjectsChanged?.()
    } catch (e) {
      toast((e as Error).message, 'err')
    }
  }

  const loadProjects = async (forceRefresh = false, silent = false) => {
    try {
      if (projects.length === 0 && !silent) setLoading(true)
      if (forceRefresh && !silent) setRefreshing(true)
      const data = await api.projectList(session.token, org.id, true, forceRefresh)
      const safe = Array.isArray(data) ? data : []
      setProjects(isAdminOrOwner ? safe : safe.filter((p) => !isSpecialDiscountProject(p)))
    } catch (e) {
      if (!silent) toast((e as Error).message, 'err')
    } finally {
      if (!silent) {
        setLoading(false)
        setRefreshing(false)
      }
    }
  }

  useEffect(() => {
    if (initialProjects && initialProjects.length > 0) {
      setProjects(isAdminOrOwner ? initialProjects : initialProjects.filter((p) => !isSpecialDiscountProject(p)))
      setLoading(false)
    }
  }, [initialProjects, isAdminOrOwner])

  useEffect(() => {
    loadProjects()
    api.orgMembers(session.token, org.id)
      .then((list) => { if (Array.isArray(list)) setShareMembers(list) })
      .catch(() => {})
  }, [org.id])

  useOrgSync(org.id, ['projects', 'locks', 'clients', 'members'], (changed) => {
    if (changed.includes('projects') || changed.includes('clients')) {
      void loadProjects(false, true)
    } else if (changed.includes('locks')) {
      api.orgActiveLocks(session.token, org.id)
        .then((locks) => setProjects((prev) => mergeProjectLocks(prev, locks)))
        .catch(() => {})
    }
    if (changed.includes('members')) {
      api.orgMembers(session.token, org.id)
        .then((list) => { if (Array.isArray(list)) setShareMembers(list) })
        .catch(() => {})
    }
  })

  const savedClientMaps = useMemo(() => {
    const byId = new Map<string, (typeof savedClients)[number]>()
    const byName = new Map<string, (typeof savedClients)[number]>()
    for (const c of savedClients) {
      if (c.id) byId.set(c.id, c)
      if (c.name) byName.set(c.name.toLowerCase(), c)
    }
    return { byId, byName }
  }, [savedClients])

  const amountsById = useMemo(() => {
    const map = new Map<string, { beforeGst: number; withGst: number }>()
    for (const p of projects) {
      const amts = resolveQuotationAmounts(p)
      map.set(p.id, { beforeGst: amts.beforeGst, withGst: amts.withGst })
    }
    return map
  }, [projects])

  // Count projects by scope (My Quotations vs Shared with Me)
  const { myProjectsCount, sharedProjectsCount } = useMemo(() => {
    let mine = 0
    let shared = 0
    const uLow = (session.username || '').trim().toLowerCase()
    const idLow = (session.user_id || '').trim().toLowerCase()
    for (const p of projects) {
      if (!showArchived && p.is_archived) continue
      const effectiveShared = getEffectiveProjectSharedWith(p, savedClients)
      const creatorLow = String(p.created_by || '').trim().toLowerCase()
      const isMine = (Boolean(uLow) && creatorLow === uLow) || (Boolean(idLow) && creatorLow === idLow)
      const isSharedWithMe =
        !isMine && isQuotationSharedWithUser(effectiveShared, session.username, session.user_id)

      if (isSharedWithMe) {
        if (p.status?.toLowerCase() !== 'approved') {
          shared++
        }
      } else if (isMine) {
        mine++
      }
    }
    return { myProjectsCount: mine, sharedProjectsCount: shared }
  }, [projects, savedClients, showArchived, session.username, session.user_id])

  const remindersCount = useMemo(() => {
    return projects.filter((p) => p.summary?.reminder && !p.summary.reminder.dismissed).length
  }, [projects])

  const staffOptions = useMemo(() => {
    const names = new Set<string>()
    for (const m of orgMembersList) {
      if (m.username) names.add(m.username)
    }
    for (const p of projects || []) {
      if (p.created_by) names.add(p.created_by)
      if (p.summary?.order_details?.assigned_to) names.add(String(p.summary.order_details.assigned_to))
      const sharedRes = resolveSharedStaffNames(getEffectiveProjectSharedWith(p, savedClients), orgMembersList)
      for (const sn of sharedRes.names) names.add(sn)
    }
    return Array.from(names).sort((a, b) => a.localeCompare(b))
  }, [orgMembersList, projects, savedClients])

  useEffect(() => {
    setVisibleLimit(DEFAULT_VISIBLE_LIMIT)
  }, [org.id, debouncedSearch, searchType, statusFilter, staffFilter, scopeFilter, showArchived, selectedFys, dateFrom, dateTo, viewMode, sortBy, sortAsc])

  const filteredProjects = useMemo(() => {
    const q = debouncedSearch.toLowerCase().trim()
    const uLow = (session.username || '').trim().toLowerCase()
    const idLow = (session.user_id || '').trim().toLowerCase()
    return (projects || [])
      .filter((p) => {
        const effectiveShared = getEffectiveProjectSharedWith(p, savedClients)
        const creatorLow = String(p.created_by || '').trim().toLowerCase()
        const isMine = (Boolean(uLow) && creatorLow === uLow) || (Boolean(idLow) && creatorLow === idLow)
        const isSharedWithMe =
          !isMine && isQuotationSharedWithUser(effectiveShared, session.username, session.user_id)

        // Staff can only see their own projects and active/shared projects shared with them (approved quotations removed from shared view)
        if (!isAdminOrOwner) {
          if (!isMine && !isSharedWithMe) return false
          if (isSharedWithMe && p.status?.toLowerCase() === 'approved') return false
        }

        // Financial Year filter (default: current FY only; user can select 'ALL' or multiple FYs;
        // when viewing Shared with Me without an explicit FY pick, show all shared quotations across FYs)
        if (!(scopeFilter === 'shared' && !fyUserEdited) && !matchesFiscalYearFilter(p, selectedFys)) return false

        // Custom date range filter (From / To)
        if ((dateFrom || dateTo) && !matchesDateRange(p.updated_at || p.created_at, dateFrom, dateTo)) return false

        // Scope filter
        if (scopeFilter === 'mine' && !isMine) return false
        if (scopeFilter === 'shared' && !isSharedWithMe) return false
        if (scopeFilter === 'reminders' && (!p.summary?.reminder || p.summary.reminder.dismissed)) return false

        // Staff filter (Creator, Shared With, or Assigned Order Staff)
        if (staffFilter !== 'all') {
          const staffLow = staffFilter.trim().toLowerCase()
          const matchedMember = orgMembersList.find((m) => m.username?.toLowerCase() === staffLow)
          const creatorLow = String(p.created_by || '').trim().toLowerCase()
          const assignedLow = String(p.summary?.order_details?.assigned_to || '').trim().toLowerCase()
          const effectiveShared = getEffectiveProjectSharedWith(p, savedClients)
          const isSharedTarget = isQuotationSharedWithUser(effectiveShared, staffFilter, matchedMember?.id)
          if (creatorLow !== staffLow && assignedLow !== staffLow && !isSharedTarget) {
            return false
          }
        }

        if (!showArchived && p.is_archived && statusFilter !== 'lost' && statusFilter !== 'loss') return false
        const isLoss = p.is_archived || p.status === 'loss' || p.status === 'archived' || p.status === 'lost'
        const isWon = !p.is_archived && isWonOrderStatus(p.status)
        const isCompleted = String(p.status || '').toLowerCase() === 'completed'
        const isNegotiating = p.status === 'negotiating'
        const isQuoted = p.status === 'quoted' || (!isLoss && !isWon && !isNegotiating)

        // Pipeline board view shows all non-archived projects across stages
        if (viewMode === 'pipeline') {
          if (!showArchived && p.is_archived) return false
          return true
        }
        if (statusFilter === 'all') {
          // By default, show all non-archived quotations & active orders except Completed ones (search still finds Completed)
          if (!q && isCompleted) return false
        } else {
          if ((statusFilter === 'won' || statusFilter === 'approved') && !isWon) return false
          if ((statusFilter === 'loss' || statusFilter === 'lost') && !isLoss) return false
          if (statusFilter === 'negotiating' && !isNegotiating) return false
          if (statusFilter === 'quoted' && !isQuoted) return false
        }
        if (q) {
          const clientInfo = p.summary?.client_info
          const clientName = (clientInfo?.buyer_name || '').toLowerCase()
          const qtnNo = (clientInfo?.qtn_no || '').toLowerCase()
          const desc = ((p.summary?.description || (p as any).description || '') + ' ' + (p.summary?.notes || '')).toLowerCase()

          // O(1) client directory lookup instead of linear array scan per project
          const dirClient = (p.summary?.client_id ? savedClientMaps.byId.get(p.summary.client_id) : undefined)
            || (clientName ? savedClientMaps.byName.get(clientName) : undefined)

          // 1. Compile all address strings associated with this quotation
          const addressStrings = [
            clientInfo?.buyer_address,
            clientInfo?.buyer_city,
            clientInfo?.buyer_state,
            clientInfo?.buyer_pin,
            (clientInfo as any)?.address,
            (clientInfo as any)?.city,
            (clientInfo as any)?.state,
            (clientInfo as any)?.pin,
            (clientInfo as any)?.pincode,
            (clientInfo as any)?.site_address,
            (clientInfo as any)?.delivery_address,
            dirClient?.address,
            (dirClient as any)?.city,
            (dirClient as any)?.state,
            (dirClient as any)?.pincode,
            (p.inputs as any)?.['buyer_address'],
            (p.inputs as any)?.['client_address'],
            (p.inputs as any)?.['address'],
            (p.inputs as any)?.['site_address'],
            (p.inputs as any)?.['delivery_address'],
          ].filter(Boolean).map((a) => String(a).toLowerCase())

          const matchesAddress = addressStrings.some((addr) => addr.includes(q))

          // 2. Compile contact strings (phone, email, GSTIN)
          const contactStrings = [
            clientInfo?.buyer_contact,
            clientInfo?.buyer_email,
            clientInfo?.buyer_gst,
            dirClient?.contact,
            dirClient?.email,
            dirClient?.gst,
            (p.inputs as any)?.['buyer_gst'],
            (p.inputs as any)?.['gst'],
            (p.inputs as any)?.['buyer_contact'],
            (p.inputs as any)?.['buyer_email'],
            ...(clientInfo?.contacts || []).map((c: any) => c.phone || ''),
            ...(clientInfo?.contacts || []).map((c: any) => c.email || ''),
            ...(dirClient?.contacts || []).map((c: any) => c.phone || ''),
            ...(dirClient?.contacts || []).map((c: any) => c.email || ''),
          ].filter(Boolean).map((c) => String(c).toLowerCase())

          const matchesContact = contactStrings.some((c) => c.includes(q))

          // 3. Compile numeric / currency amount strings (Using precomputed Map)
          const amts = amountsById.get(p.id) || { withGst: 0, beforeGst: 0 }
          const tot = amts.withGst
          const beforeGst = amts.beforeGst
          const totStr = String(tot)
          const totRoundedStr = String(Math.round(tot))
          const beforeRoundedStr = String(Math.round(beforeGst))
          const matchesAmount =
            totStr.includes(q) ||
            totRoundedStr.includes(q) ||
            beforeRoundedStr.includes(q) ||
            (q.includes(',') && Math.round(tot).toLocaleString('en-IN').toLowerCase().includes(q))

          // 4. Compile technical specs, models, bay, bodies, sets strings
          const systemsList = (p.summary?.systems || []) as any[]
          const bodies = p.summary?.bodies ?? p.summary?.total_combined_bodies
          const compartments = p.summary?.compartments
          const modelsList = (p.summary?.models || []) as any[]
          const rawInputs = (p.inputs || {}) as Record<string, any>
          const dfmuRows = Number(rawInputs['Total cal!A3'] ?? 0)
          const bayCount = Math.max(0, Math.round(dfmuRows / 2))

          const specsStrings = [
            'dfmu', 'sfmu', 'sffu', 'dffu', 'dfmu-d',
            'mechanical', 'double drive', 'reduction wheel',
            bayCount > 0 ? `${bayCount} bay` : '',
            bayCount > 0 ? `bay ${bayCount}` : '',
            bodies ? `${bodies} bodies` : '',
            bodies ? `${bodies} body` : '',
            compartments ? `${compartments} compartments` : '',
            ...systemsList.map((s) => s.name || ''),
            ...systemsList.map((s) => s.quantity ? `${s.quantity} sets` : ''),
            ...modelsList.map((m) => m.model_code || ''),
            ...modelsList.map((m) => m.name || ''),
            ...modelsList.map((m) => m.dimensions || ''),
          ].filter(Boolean).map((s) => String(s).toLowerCase())

          const matchesSpecs = specsStrings.some((s) => s.includes(q))

          const referralSource = String(dirClient?.referral_source || (clientInfo as any)?.referral_source || p.summary?.referral_source || '').toLowerCase()

          // ── Field-Specific Searches ──
          if (searchType === 'qtn') {
            if (p.name.toLowerCase().includes(q)) return true
            if (qtnNo.includes(q)) return true
            if (p.id && p.id.toLowerCase().includes(q)) return true
            if (p.summary?.qtn_code && p.summary.qtn_code.toLowerCase().includes(q)) return true
            return false
          }

          if (searchType === 'referral') {
            return Boolean(referralSource && referralSource.includes(q))
          }

          if (searchType === 'client') {
            if (clientName.includes(q)) return true
            if (clientInfo?.kind_att && clientInfo.kind_att.toLowerCase().includes(q)) return true
            if (dirClient && dirClient.name.toLowerCase().includes(q)) return true
            if ((clientInfo?.contacts || []).some((c: any) => (c.name || '').toLowerCase().includes(q))) return true
            if ((dirClient?.contacts || []).some((c: any) => (c.name || '').toLowerCase().includes(q))) return true
            if ((p.inputs as any)?.['buyer_name']?.toLowerCase().includes(q)) return true
            if ((p.inputs as any)?.['client_name']?.toLowerCase().includes(q)) return true
            return false
          }

          if (searchType === 'address') {
            return matchesAddress
          }

          if (searchType === 'contact') {
            return matchesContact
          }

          if (searchType === 'amount') {
            return matchesAmount
          }

          if (searchType === 'description') {
            if (desc.includes(q)) return true
            if (Array.isArray(clientInfo?.custom_rows)) {
              for (const row of clientInfo.custom_rows) {
                if ((row.label || '').toLowerCase().includes(q)) return true
                if ((row.value || '').toLowerCase().includes(q)) return true
              }
            }
            return false
          }

          if (searchType === 'specs') {
            return matchesSpecs
          }

          // ── searchType === 'all' (Default: Searches EVERYTHING across all quotations) ──
          if (p.name.toLowerCase().includes(q)) return true
          if (qtnNo.includes(q)) return true
          if (clientName.includes(q)) return true
          if (referralSource && referralSource.includes(q)) return true
          if (matchesAddress) return true
          if (matchesContact) return true
          if (matchesAmount) return true
          if (matchesSpecs) return true
          if (desc.includes(q)) return true
          if (p.created_by && p.created_by.toLowerCase().includes(q)) return true
          if (p.id && p.id.toLowerCase().includes(q)) return true
          if (p.status && p.status.toLowerCase().includes(q)) return true

          // Client contacts names and designations
          if (clientInfo) {
            if (clientInfo.kind_att && clientInfo.kind_att.toLowerCase().includes(q)) return true
            if (Array.isArray(clientInfo.contacts)) {
              for (const c of clientInfo.contacts) {
                if ((c.name || '').toLowerCase().includes(q)) return true
                if ((c.designation || '').toLowerCase().includes(q)) return true
              }
            }
            if (Array.isArray(clientInfo.custom_rows)) {
              for (const row of clientInfo.custom_rows) {
                if ((row.label || '').toLowerCase().includes(q)) return true
                if ((row.value || '').toLowerCase().includes(q)) return true
              }
            }
          }

          // Directory client matches
          if (dirClient) {
            if (dirClient.name.toLowerCase().includes(q)) return true
            if (Array.isArray(dirClient.contacts)) {
              for (const c of dirClient.contacts) {
                if ((c.name || '').toLowerCase().includes(q)) return true
                if ((c.designation || '').toLowerCase().includes(q)) return true
              }
            }
          }

          // Cached JSON fallback for custom specifications (computed at most once per project version)
          const cacheKey = `${p.id}:${p.updated_at || ''}`
          let rawJsonStr = searchJsonCacheRef.current.get(cacheKey)
          if (rawJsonStr === undefined) {
            try {
              rawJsonStr = `${p.summary ? JSON.stringify(p.summary) : ''} ${p.inputs ? JSON.stringify(p.inputs) : ''}`.toLowerCase()
            } catch {
              rawJsonStr = ''
            }
            searchJsonCacheRef.current.set(cacheKey, rawJsonStr)
          }
          if (rawJsonStr.includes(q)) return true

          return false
        }
        return true
      })
      .sort((a, b) => {
        let cmp = 0
        if (sortBy === 'name') cmp = a.name.localeCompare(b.name)
        else if (sortBy === 'total') {
          cmp = (amountsById.get(a.id)?.withGst || 0) - (amountsById.get(b.id)?.withGst || 0)
        } else if (sortBy === 'created_at') {
          cmp = new Date(a.created_at).getTime() - new Date(b.created_at).getTime()
        } else {
          cmp = new Date(a.updated_at).getTime() - new Date(b.updated_at).getTime()
        }
        return sortAsc ? cmp : -cmp
      })
  }, [projects, isAdminOrOwner, session.username, session.user_id, scopeFilter, staffFilter, orgMembersList, savedClients, selectedFys, dateFrom, dateTo, debouncedSearch, searchType, statusFilter, showArchived, sortBy, sortAsc, savedClientMaps, amountsById, viewMode])

  // Group filtered projects into Project Folders
  const projectFolders = useMemo(() => {
    const folders = groupProjectsIntoFolders(filteredProjects, currentProjectId)
    return folders.sort((a, b) => {
      let cmp = 0
      if (sortBy === 'name') cmp = a.folderName.localeCompare(b.folderName)
      else if (sortBy === 'total') {
        cmp = (amountsById.get(a.latestRevision.id)?.withGst || 0) - (amountsById.get(b.latestRevision.id)?.withGst || 0)
      } else if (sortBy === 'created_at') {
        cmp = new Date(a.revisions[0].created_at).getTime() - new Date(b.revisions[0].created_at).getTime()
      } else {
        cmp = new Date(a.latestRevision.updated_at).getTime() - new Date(b.latestRevision.updated_at).getTime()
      }
      return sortAsc ? cmp : -cmp
    })
  }, [filteredProjects, currentProjectId, sortBy, sortAsc, amountsById])

  const visibleFolders = useMemo(
    () => projectFolders.slice(0, visibleLimit),
    [projectFolders, visibleLimit],
  )
  const visibleFlatProjects = useMemo(
    () => filteredProjects.slice(0, visibleLimit),
    [filteredProjects, visibleLimit],
  )
  // Sales Pipeline Kanban Board States & Data
  const [dragOverColumn, setDragOverColumn] = useState<string | null>(null)
  const [draggedProjectId, setDraggedProjectId] = useState<string | null>(null)
  const [pendingOrderTarget, setPendingOrderTarget] = useState<Project | null>(null)
  const [savingPendingOrder, setSavingPendingOrder] = useState(false)

  const PIPELINE_COLUMNS: { id: ProjectStatus; title: string; color: string; icon: string; bg: string; border: string }[] = [
    { id: 'draft', title: 'Draft / Preparation', color: '#475569', icon: '📝', bg: '#f8fafc', border: '#cbd5e1' },
    { id: 'quoted', title: 'Quotation Sent', color: '#1d4ed8', icon: '📤', bg: '#eff6ff', border: '#93c5fd' },
    { id: 'negotiating', title: 'Negotiating / Review', color: '#b45309', icon: '🤝', bg: '#fffbeb', border: '#fcd34d' },
    {
      id: 'pending_order',
      title: 'Pending Order / Orders',
      color: '#15803d',
      icon: '📦',
      bg: '#f0fdf4',
      border: '#86efac',
    },
    { id: 'loss', title: 'Lost / Closed', color: '#b91c1c', icon: '✕', bg: '#fef2f2', border: '#fca5a5' },
  ]

  const pipelineData = useMemo(() => {
    const orderColId = 'pending_order'
    const groups: Record<string, Project[]> = {
      draft: [],
      quoted: [],
      negotiating: [],
      [orderColId]: [],
      loss: [],
    }
    if (viewMode !== 'pipeline') {
      return {
        groups,
        totals: { draft: 0, quoted: 0, negotiating: 0, [orderColId]: 0, loss: 0 },
        activePipelineTotal: 0,
      }
    }
    for (const p of filteredProjects) {
      if (p.is_archived || p.status === 'loss' || p.status === 'lost' || p.status === 'archived' || p.status === 'cancelled') {
        groups.loss.push(p)
      } else if (isWonOrderStatus(p.status)) {
        groups[orderColId].push(p)
      } else if (p.status === 'negotiating') {
        groups.negotiating.push(p)
      } else if (p.status === 'draft') {
        groups.draft.push(p)
      } else {
        groups.quoted.push(p)
      }
    }
    const sumAmounts = (arr: Project[]) => arr.reduce((sum, p) => sum + (amountsById.get(p.id)?.withGst || 0), 0)
    const totals = {
      draft: sumAmounts(groups.draft),
      quoted: sumAmounts(groups.quoted),
      negotiating: sumAmounts(groups.negotiating),
      [orderColId]: sumAmounts(groups[orderColId]),
      loss: sumAmounts(groups.loss),
    }
    const activePipelineTotal = totals.draft + totals.quoted + totals.negotiating
    return { groups, totals, activePipelineTotal }
  }, [filteredProjects, isAdminOrOwner, viewMode, amountsById])

  const handleUpdateProjectStatus = async (projectId: string, newStatus: ProjectStatus) => {
    const target = projects.find((p) => p.id === projectId)
    if (!target) return
    if (target.status === newStatus) return
    if (!ensureNotLockedByOther(target)) return
    if (!isAdminOrOwner && isWonOrderStatus(target.status)) {
      toast('Active order quotations are locked here. Manage them in Order Pipeline.', 'err')
      return
    }
    if (newStatus === 'pending_order') {
      setPendingOrderTarget(target)
      return
    }
    if (isWonOrderStatus(newStatus) && !isAdminOrOwner) {
      toast('Only Owner or Admin can move a quotation into Won/Production stages.', 'err')
      return
    }
    try {
      await api.projectUpdate(
        session.token,
        target.id,
        target.name,
        newStatus,
        target.inputs,
        target.formula_overrides,
        target.total,
        target.summary,
        `Quotation status moved to ${getOrderStageLabel(newStatus)}`
      )
      toast(`Quotation moved to ${getOrderStageLabel(newStatus)}`)
      loadProjects()
      onProjectsChanged?.()
    } catch (e) {
      toast((e as Error).message, 'err')
    }
  }

  const handleConfirmPendingOrderModal = async (
    orderDetails: OrderDetails,
    nextReminder?: { date: string; note: string; dismissed?: boolean } | null,
  ) => {
    if (!pendingOrderTarget) return
    setSavingPendingOrder(true)
    try {
      const nextSummary = {
        ...(pendingOrderTarget.summary || {}),
        _order_transition_only: true,
        order_details: orderDetails,
        ...(nextReminder !== undefined ? { reminder: nextReminder } : {}),
      }
      await api.projectUpdate(
        session.token,
        pendingOrderTarget.id,
        pendingOrderTarget.name,
        'pending_order',
        pendingOrderTarget.inputs,
        pendingOrderTarget.formula_overrides,
        pendingOrderTarget.total,
        nextSummary,
        'Moved quotation to Pending Order',
      )
      toast(`${pendingOrderTarget.name} moved to Pending Order — view in Order Pipeline`)
      setPendingOrderTarget(null)
      loadProjects()
      onProjectsChanged?.()
    } catch (e) {
      toast((e as Error).message, 'err')
    } finally {
      setSavingPendingOrder(false)
    }
  }

  // Selection helpers
  const allVisibleSelected = useMemo(() => {
    if (filteredProjects.length === 0) return false
    return filteredProjects.every((p) => selectedIds.has(p.id))
  }, [filteredProjects, selectedIds])

  const someVisibleSelected = useMemo(() => {
    return filteredProjects.some((p) => selectedIds.has(p.id))
  }, [filteredProjects, selectedIds])

  const handleToggleSelectAll = () => {
    if (allVisibleSelected) {
      setSelectedIds((prev) => {
        const next = new Set(prev)
        for (const p of filteredProjects) {
          next.delete(p.id)
        }
        return next
      })
    } else {
      setSelectedIds((prev) => {
        const next = new Set(prev)
        for (const p of filteredProjects) {
          next.add(p.id)
        }
        return next
      })
    }
  }

  const handleToggleSelectOne = (id: string, checked: boolean) => {
    setSelectedIds((prev) => {
      const next = new Set(prev)
      if (checked) {
        next.add(id)
      } else {
        next.delete(id)
      }
      return next
    })
  }

  const handleToggleFolderSelect = (folder: ProjectFolder, checked: boolean) => {
    setSelectedIds((prev) => {
      const next = new Set(prev)
      for (const rev of folder.revisions) {
        if (checked) {
          next.add(rev.id)
        } else {
          next.delete(rev.id)
        }
      }
      return next
    })
  }

  // Actions
  const handleRevise = async () => {
    if (!reviseProj) return
    const nm = revName.trim()
    if (!nm) return toast('Revision name cannot be empty', 'err')
    try {
      const fullSrc = reviseProj.template_snapshot?.definition
        ? reviseProj
        : await api.projectGet(session.token, reviseProj.id).catch(() => reviseProj)
      const res = await api.projectDuplicate(session.token, reviseProj.id, nm, false)
      const revNow = new Date()
      const revSummary = buildRevisionSummary(fullSrc.summary, res.name || nm, revNow)
      const revInputs =
        revSummary?.quotation_mode !== 'unit_wise' &&
        Array.isArray(revSummary?.systems) &&
        revSummary.systems[0]?.overrides &&
        Object.keys(revSummary.systems[0].overrides).length > 0
          ? revSummary.systems[0].overrides
          : fullSrc.inputs
      const revFO =
        revSummary?.quotation_mode !== 'unit_wise' &&
        Array.isArray(revSummary?.systems) &&
        revSummary.systems[0]?.formulaOverrides
          ? revSummary.systems[0].formulaOverrides
          : fullSrc.formula_overrides
      try {
        await api.projectUpdate(
          session.token,
          res.id,
          res.name,
          'quoted',
          revInputs,
          revFO,
          fullSrc.total,
          revSummary,
          `Revision ${res.name} created - Status set to Quoted`,
        )
      } catch (err) {
        await api.projectUpdate(
          session.token,
          res.id,
          res.name,
          'quoted',
          revInputs,
          revFO,
          fullSrc.total,
          revSummary,
          `Revision ${res.name} created`,
        )
      }
      toast(`Created revision “${res.name}” (Status: Quoted)`)
      setReviseProj(null)
      try {
        sessionStorage.setItem('apollo_just_revised_proj_id', res.id)
      } catch {}
      await loadProjects()
      onProjectsChanged?.()
      onOpenProject(res.id)
    } catch (e) {
      toast((e as Error).message, 'err')
    }
  }

  const handleRename = async () => {
    if (!renameProj) return
    if (!ensureNotLockedByOther(renameProj)) return
    const nm = newName.trim()
    if (!nm) return toast('Project name cannot be empty', 'err')
    try {
      await api.projectUpdate(session.token, renameProj.id, nm, renameProj.status, renameProj.inputs, renameProj.formula_overrides, renameProj.total, renameProj.summary, 'Renamed project')
      toast('Project renamed')
      setRenameProj(null)
      loadProjects()
      onProjectsChanged?.()
    } catch (e) {
      toast((e as Error).message, 'err')
    }
  }

  const handleDuplicate = async () => {
    if (!duplicateProj) return
    const nm = dupName.trim()
    if (!nm) return toast('Duplicate project name cannot be empty', 'err')
    try {
      const res = await api.projectDuplicate(session.token, duplicateProj.id, nm, dupUseLatest)
      const dupNow = new Date()
      const dupSummary = {
        ...(duplicateProj.summary || {}),
        fy: getFiscalYear(dupNow),
        client_info: {
          ...(duplicateProj.summary?.client_info || {}),
          qtn_no: buildOfficialQtnNo(res.name || nm, dupNow),
          date: formatPdfDate(dupNow),
        },
      }
      try {
        await api.projectUpdate(
          session.token,
          res.id,
          nm,
          'quoted',
          duplicateProj.inputs,
          duplicateProj.formula_overrides,
          duplicateProj.total,
          dupSummary,
          `Quotation ${nm} created as copy - Status set to Quoted`,
        )
      } catch {}
      toast(`Project copied successfully (Status: Quoted)`)
      setDuplicateProj(null)
      await loadProjects()
      onProjectsChanged?.()
      onOpenProject(res.id)
    } catch (e) {
      toast((e as Error).message, 'err')
    }
  }

  const handleArchive = async (p: Project) => {
    if (!ensureNotLockedByOther(p)) return
    if (!isAdminOrOwner) {
      toast('Staff members cannot archive or restore projects.', 'err')
      return
    }
    const toArchive = !p.is_archived
    const ok = await confirm({
      title: toArchive ? `Archive “${p.name}”?` : `Unarchive “${p.name}”?`,
      body: toArchive
        ? 'Archived projects are hidden from normal views and dashboard statistics but their historical calculations are preserved.'
        : 'The project will be restored to active projects.',
      confirmLabel: toArchive ? 'Archive' : 'Restore',
    })
    if (!ok) return
    try {
      await api.projectArchive(session.token, p.id, toArchive)
      toast(toArchive ? 'Project archived' : 'Project restored')
      loadProjects()
      onProjectsChanged?.()
    } catch (e) {
      toast((e as Error).message, 'err')
    }
  }

  const handleDelete = (p: Project) => {
    if (!ensureNotLockedByOther(p)) return
    if (!isAdminOrOwner) {
      toast('Staff members cannot delete projects or quotations.', 'err')
      return
    }
    setSingleDeleteProj(p)
    setConfirmNameInput('')
  }

  const handleConfirmSingleDelete = async () => {
    if (!singleDeleteProj) return
    if (confirmNameInput.trim() !== singleDeleteProj.name.trim()) {
      toast('Quotation name does not match', 'err')
      return
    }
    setDeletingSingle(true)
    try {
      await deleteProject(session, org, singleDeleteProj.id)
      toast(`Deleted quotation “${singleDeleteProj.name}”`)
      setSelectedIds((prev) => {
        const next = new Set(prev)
        next.delete(singleDeleteProj.id)
        return next
      })
      setSingleDeleteProj(null)
      setConfirmNameInput('')
      await loadProjects()
      onProjectsChanged?.()
    } catch (e) {
      toast((e as Error).message, 'err')
    } finally {
      setDeletingSingle(false)
    }
  }

  const handleTriggerBatchDelete = () => {
    if (!isAdminOrOwner) {
      toast('Staff members cannot delete projects or quotations.', 'err')
      return
    }
    if (selectedIds.size === 0) return
    if (selectedIds.size === 1) {
      const singleId = Array.from(selectedIds)[0]
      const target = projects.find((p) => p.id === singleId)
      if (target) {
        handleDelete(target)
      }
      return
    }
    setShowBatchDeleteModal(true)
    setBatchDeletePassword('')
    setBatchDeleteError('')
  }

  const handleConfirmBatchDelete = async () => {
    if (!batchDeletePassword) return
    setDeletingBatch(true)
    setBatchDeleteError('')
    try {
      let freshSession: Session
      try {
        freshSession = await api.login(session.username, batchDeletePassword)
      } catch {
        setBatchDeleteError('Incorrect password. Please enter your valid account password.')
        setDeletingBatch(false)
        return
      }

      // Synchronize fresh session immediately across storage, state and local session ref
      tokenStore.set(freshSession.token)
      session.token = freshSession.token
      onSessionChange?.(freshSession)

      const idsToDelete = Array.from(selectedIds)
      for (const id of idsToDelete) {
        await deleteProject(freshSession, org, id)
      }

      toast(`Successfully deleted ${idsToDelete.length} quotations`)
      setSelectedIds(new Set())
      setShowBatchDeleteModal(false)
      setBatchDeletePassword('')
      await loadProjects()
      onProjectsChanged?.()
    } catch (e) {
      toast((e as Error).message, 'err')
    } finally {
      setDeletingBatch(false)
    }
  }

  const activeFilterCount =
    (searchType !== 'qtn' ? 1 : 0) +
    (staffFilter !== 'all' ? 1 : 0) +
    (scopeFilter !== 'all' ? 1 : 0) +
    (statusFilter !== 'all' ? 1 : 0) +
    (showArchived ? 1 : 0) +
    (dateFrom || dateTo ? 1 : 0) +
    (sortBy !== 'updated_at' || sortAsc ? 1 : 0)

  // Render individual quotation revision file row
  const renderProjectRow = (p: Project, isSubRow = false) => {
    const isSelected = p.id === currentProjectId
    const hasNewerTemplate = (org.current_template_version || 1) > p.template_version
    const rev = parseRevision(p.name)

    const buyer = p.summary?.client_info?.buyer_name || ''
    const isWon = !p.is_archived && isWonOrderStatus(p.status)
    const isLoss = p.is_archived || p.status === 'loss' || p.status === 'archived' || p.status === 'lost' || p.status === 'cancelled'
    const isNegotiating = p.status === 'negotiating'
    const statusLabel = isWon ? getOrderStageLabel(p.status) : p.status === 'cancelled' ? 'Cancelled' : isLoss ? 'Loss' : isNegotiating ? 'Negotiating' : 'Quoted'
    const statusClass = isWon ? 'won' : isLoss ? 'loss' : isNegotiating ? 'negotiating' : 'quoted'

    return (
      <tr
        key={p.id}
        className={`${isSubRow ? 'file-subrow' : ''} ${isSelected ? 'selected-row' : ''} ${p.is_archived ? 'dim' : ''} ${selectedIds.has(p.id) ? 'batch-selected-row' : ''}`}
      >
        {selectionMode && (
          <td style={{ width: '36px', textAlign: 'center' }} onClick={(e) => e.stopPropagation()}>
            <input
              type="checkbox"
              aria-label={`Select quotation ${p.name}`}
              checked={selectedIds.has(p.id)}
              onChange={(e) => handleToggleSelectOne(p.id, e.target.checked)}
            />
          </td>
        )}
        <td className={isSubRow ? 'file-subrow-cell' : ''}>
          {isSubRow && (
            <>
              <div className="file-tree-guide" />
              <div className="file-tree-branch" />
            </>
          )}
          <div style={{ display: 'flex', flexDirection: 'column', gap: 2 }}>
            <div className="row gap" style={{ flexWrap: 'wrap' }}>
              {isSubRow && <span className="file-icon" title="Quotation File">{Icon.fileText}</span>}
              <button className="proj-title-btn" onClick={() => onOpenProject(p.id)}>
                <strong>{p.name}</strong>
              </button>
              {rev.currentRev ? (
                <span className="chip primary sm font-mono font-bold" title={`Revision ${rev.currentRev}`}>
                  Rev {rev.currentRev}
                </span>
              ) : null}
              {isSelected && <span className="chip ok">Current</span>}
              {p.active_lock && !p.active_lock.is_mine && (
                <span
                  className="chip sm"
                  title={`Currently open by @${p.active_lock.username} — cannot be opened until they close it`}
                  style={{
                    background: '#fef2f2',
                    color: '#991b1b',
                    border: '1px solid #fecaca',
                    fontWeight: 700,
                    fontSize: 10.5,
                  }}
                >
                  🔒 Open by @{p.active_lock.username}
                </span>
              )}
              {p.is_archived && <span className="chip muted-chip">Archived</span>}
              {p.summary?.reminder && !p.summary.reminder.dismissed && (() => {
                const remCreator = getReminderCreator(p).username
                return (
                  <span
                    className="chip warning sm"
                    style={{ fontSize: '10px', padding: '1px 5px', gap: '3px', fontWeight: 600 }}
                    title={`Alarm Reminder${remCreator ? ` by @${remCreator}` : ''}: ${p.summary.reminder.note || 'Follow up'} (Due: ${new Date(p.summary.reminder.date).toLocaleDateString()} at ${new Date(p.summary.reminder.date).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' })})`}
                  >
                    🔔 {new Date(p.summary.reminder.date).toLocaleDateString('en-IN', { month: 'short', day: 'numeric' })}, {new Date(p.summary.reminder.date).toLocaleTimeString('en-IN', { hour: '2-digit', minute: '2-digit' })}{remCreator ? ` · @${remCreator}` : ''}
                  </span>
                )
              })()}
              {(() => {
                const effectiveShared = getEffectiveProjectSharedWith(p, savedClients)
                const sharedInfo = resolveSharedStaffNames(effectiveShared, shareMembers)
                const isSharedToMe =
                  isQuotationSharedWithUser(effectiveShared, session.username, session.user_id) &&
                  p.created_by !== session.username
                if (isSharedToMe) {
                  return (
                    <span
                      className="chip sm"
                      style={{ background: '#f1f5f9', color: '#334155', border: '1px solid #e2e8f0' }}
                      title={`Shared by ${p.created_by || 'teammate'}${sharedInfo.label ? ` with ${sharedInfo.label}` : ''}`}
                    >
                      Shared by @{p.created_by || 'team'}{sharedInfo.label ? ` · ${sharedInfo.label}` : ''}
                    </span>
                  )
                }
                if (sharedInfo.isAll || sharedInfo.names.length > 0) {
                  return (
                    <span className="chip sm font-mono" title={`Shared with: ${sharedInfo.label}`}>
                      Shared: {sharedInfo.label}
                    </span>
                  )
                }
                return null
              })()}
            </div>
            {Boolean(p.summary?.description || (p as any).description) && (
              <div style={{ fontSize: '11px', color: '#64748b', fontStyle: 'italic', maxWidth: '380px', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
                {p.summary?.description || (p as any).description}
              </div>
            )}
          </div>
        </td>
        <td>
          {(() => {
              const clientInfo = p.summary?.client_info
            const clientName = clientInfo?.buyer_name || ''
            const qtnNo = clientInfo?.qtn_no
            const rowFy = getProjectFiscalYear(p)
            const city = clientInfo?.buyer_city || ''
            const address = clientInfo?.buyer_address || ''
            if (!clientName) {
              return (
                <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', alignItems: 'center' }}>
                  <span className="muted tiny">—</span>
                  <span className="chip sm font-mono" style={{ fontSize: '10px', background: '#f1f5f9', color: '#475569' }}>FY {rowFy}</span>
                </div>
              )
            }
            return (
              <div style={{ display: 'flex', flexDirection: 'column', gap: 2 }}>
                <div style={{ display: 'flex', gap: 6, alignItems: 'center', flexWrap: 'wrap' }}>
                  <strong style={{ color: '#0f172a', fontSize: '12px' }}>{clientName}</strong>
                  <span className="chip sm font-mono" style={{ fontSize: '10px', background: rowFy === currentFy ? '#eff6ff' : '#f1f5f9', color: rowFy === currentFy ? '#1d4ed8' : '#475569' }}>
                    FY {rowFy}
                  </span>
                </div>
                <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', alignItems: 'center' }}>
                  {qtnNo && <span className="tiny font-mono text-muted" style={{ fontSize: '10.5px' }}>{qtnNo}</span>}
                  {(city || address) && (
                    <span className="tiny text-muted" style={{ fontSize: '10.5px', color: '#64748b', display: 'inline-flex', alignItems: 'center', gap: '2px' }} title={address}>
                      📍 {city || (address.length > 25 ? address.slice(0, 25) + '…' : address)}
                    </span>
                  )}
                </div>
              </div>
            )
          })()}
        </td>
        <td>
          <span className={`status-pill status-${statusClass}`}>{statusLabel}</span>
          {p.summary?.discount_request?.status === 'pending' && (
            <span
              className="chip warning sm"
              style={{ marginLeft: '4px', fontSize: '11px', padding: '2px 6px' }}
              title={`Staff @${p.summary.discount_request.requested_by} requested ${p.summary.discount_request.requested_pct}% discount`}
            >
              ⏳ {p.summary.discount_request.requested_pct}% Disc Req
            </span>
          )}
        </td>
        <td>
          <div className="template-badge-wrap">
            <span className="version-pill">v{p.template_version}</span>
            {hasNewerTemplate && (
              <span
                className="upgrade-hint"
                title={`New default template v${org.current_template_version} available`}
              >
                ↑ v{org.current_template_version} avail
              </span>
            )}
          </div>
        </td>
        <td className="r font-bold text-green" title="Total Incl. 18% GST">
          {resolveQuotationAmounts(p).withGst > 0 ? inr(resolveQuotationAmounts(p).withGst) : '—'}
        </td>
        <td className="muted tiny">
          <div>{p.created_by || 'Unknown'}</div>
          {(() => {
            const sInfo = resolveSharedStaffNames(getEffectiveProjectSharedWith(p, savedClients), shareMembers)
            return sInfo.label ? (
              <div style={{ color: '#2563eb', fontSize: 10.5, marginTop: 1 }}>
                Shared: {sInfo.label}
              </div>
            ) : null
          })()}
        </td>
        <td className="muted tiny">{timeAgo(p.updated_at)}</td>
        <td className="r">
          <div className="row-actions">
            <button
              className="btn primary sm"
              onClick={() => onOpenProject(p.id)}
              title={
                p.active_lock && !p.active_lock.is_mine
                  ? `Locked: currently open by @${p.active_lock.username}`
                  : 'Open Calculator'
              }
              style={
                p.active_lock && !p.active_lock.is_mine
                  ? { opacity: 0.72, background: '#fee2e2', color: '#991b1b', borderColor: '#fca5a5' }
                  : undefined
              }
            >
              {p.active_lock && !p.active_lock.is_mine ? '🔒 Locked' : 'Open'}
            </button>
            <button
              className="btn ghost sm"
              title={`Revise quotation (Create Rev ${parseRevision(p.name).nextRev})`}
              onClick={() => {
                const info = parseRevision(p.name)
                setReviseProj(p)
                setRevName(info.nextName)
              }}
            >
              {Icon.refresh} Revise
            </button>
            {isAdminOrOwner && onOpenCadStudio && (
              <button
                type="button"
                className="icon-btn sm"
                title={p.summary?.cad_layout ? 'Open saved CAD drawing' : 'Open quotation in CAD Studio'}
                onClick={() => onOpenCadStudio(p.id)}
              >
                📐
              </button>
            )}
            <button
              className="icon-btn sm"
              title="Share quotation with team members"
              onClick={() => openShareModal(p)}
            >
              {Icon.users}
            </button>
            <button
              className="icon-btn sm"
              title="Rename"
              onClick={() => {
                setRenameProj(p)
                setNewName(p.name)
              }}
            >
              {Icon.edit}
            </button>
            <button
              className="icon-btn sm"
              title="Duplicate snapshot"
              onClick={() => {
                setDuplicateProj(p)
                setDupName(`${p.name} (Copy)`)
                setDupUseLatest(false)
              }}
            >
              {Icon.copy}
            </button>
            {isAdminOrOwner && (
              <button
                className="icon-btn sm"
                title={p.is_archived ? 'Unarchive' : 'Archive'}
                onClick={() => handleArchive(p)}
              >
                {Icon.archive}
              </button>
            )}
            {isAdminOrOwner && (
              <button
                className="icon-btn sm del"
                title="Delete permanently"
                onClick={() => handleDelete(p)}
              >
                {Icon.trash}
              </button>
            )}
          </div>
        </td>
      </tr>
    )
  }

  return (
    <div className="projects-page minimal-projects-page">
      {/* Minimal Header */}
      <div className="row between" style={{ flexWrap: 'wrap', gap: 10, alignItems: 'center' }}>
        <div className="row gap" style={{ flexWrap: 'wrap', alignItems: 'center', gap: 10 }}>
          <h2 style={{ fontSize: '16px', fontWeight: 700, margin: 0, color: '#0f172a' }}>
            {isAdminOrOwner
              ? scopeFilter === 'shared'
                ? 'Shared Quotations'
                : scopeFilter === 'mine'
                  ? 'My Quotations'
                  : 'Projects & Estimates'
              : scopeFilter === 'shared'
                ? 'Shared with Me'
                : scopeFilter === 'mine'
                  ? 'My Quotations'
                  : 'Projects & Estimates'}
          </h2>
          <div className="view-mode-tabs compact">
            <button
              className={`view-mode-btn ${viewMode === 'folders' ? 'active' : ''}`}
              onClick={() => setViewMode('folders')}
              title="Group quotations into Project Folders"
            >
              <span className="folder-icon">{Icon.folder}</span> Folders ({projectFolders.length})
            </button>
            <button
              className={`view-mode-btn ${viewMode === 'flat' ? 'active' : ''}`}
              onClick={() => setViewMode('flat')}
              title="Show all individual files"
            >
              <span className="file-icon">{Icon.fileText}</span> Files ({filteredProjects.length})
            </button>
            <button
              className={`view-mode-btn ${viewMode === 'pipeline' ? 'active' : ''}`}
              onClick={() => setViewMode('pipeline')}
              title="Sales Pipeline Board"
            >
              <span style={{ fontSize: 12 }}>📋</span> Pipeline
            </button>
          </div>
          {viewMode === 'folders' && projectFolders.length > 0 && (
            <div className="row gap" style={{ gap: 6 }}>
              <button className="link-inline tiny" onClick={expandAllFolders}>Expand</button>
              <span className="tiny text-muted">·</span>
              <button className="link-inline tiny" onClick={collapseAllFolders}>Collapse</button>
            </div>
          )}
        </div>
        <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
          <button
            type="button"
            className="btn ghost sm"
            onClick={() => loadProjects(true)}
            disabled={refreshing}
            title="Refresh quotations list from server"
            style={{ height: '32px', padding: '0 10px', fontSize: '12px' }}
          >
            {refreshing ? 'Refreshing…' : '↻ Refresh'}
          </button>
          <button className="btn primary sm" onClick={onNewProject} style={{ height: '32px', padding: '0 12px', fontSize: '12.5px' }}>
            {Icon.plus} New Project
          </button>
        </div>
      </div>

      {/* Slim Minimal Toolbar: Search + FY + Filters Toggle Button + Select Toggle Button */}
      <div className="card minimal-toolbar-card">
        <div className="minimal-toolbar-row" style={{ alignItems: 'flex-end' }}>
          <label className="field-stack" style={{ flex: '1 1 240px', margin: 0 }}>
            <span className="field-stack-label">Search Quotations</span>
            <div className="search-wrap minimal-search-wrap" style={{ width: '100%' }}>
              <span className="search-icon">{Icon.search}</span>
              <input
                type="text"
                className="search-input"
                placeholder={
                  searchType === 'qtn'
                    ? `Search by QTN # (e.g. 123 or MSSLP/${currentFy}/...)…`
                    : searchType === 'client'
                    ? 'Search by client, company, contact person…'
                    : searchType === 'referral'
                    ? 'Search by reference (IndiaMART, Architect, Google...)…'
                    : searchType === 'address'
                    ? 'Search by city, address, or pincode…'
                    : searchType === 'contact'
                    ? 'Search by phone, email, or GSTIN…'
                    : searchType === 'amount'
                    ? 'Search by quotation amount (₹)…'
                    : searchType === 'description'
                    ? 'Search by description or notes…'
                    : searchType === 'specs'
                    ? 'Search by height, bay, bodies, or models…'
                    : 'Search across all quotation fields…'
                }
                value={search}
                onChange={(e) => setSearch(e.target.value)}
              />
              {search && (
                <button className="icon-btn sm" onClick={() => setSearch('')} title="Clear search">
                  {Icon.close}
                </button>
              )}
            </div>
          </label>

          <label className="field-stack" style={{ margin: 0, minWidth: 145 }}>
            <span className="field-stack-label">Search By</span>
            <select
              aria-label="Search By"
              value={searchType}
              onChange={(e) => setSearchType(e.target.value as any)}
              className="select-input compact"
              style={{ height: 34, fontSize: 12 }}
            >
              <option value="qtn">QTN No (Default)</option>
              <option value="client">Client Name</option>
              <option value="referral">Reference</option>
              <option value="address">Address / City</option>
              <option value="contact">Phone / Email / GST</option>
              <option value="amount">Amount (₹)</option>
              <option value="description">Description / Notes</option>
              <option value="specs">Specs / Bay / Models</option>
              <option value="all">All Fields</option>
            </select>
          </label>

          {staffOptions.length > 0 && (
            <label className="field-stack" style={{ margin: 0, minWidth: 135 }}>
              <span className="field-stack-label">Staff</span>
              <select
                aria-label="Filter by Staff"
                value={staffFilter}
                onChange={(e) => setStaffFilter(e.target.value)}
                className="select-input compact"
                style={{ height: 34, fontSize: 12 }}
              >
                <option value="all">All Staff</option>
                {staffOptions.map((u) => (
                  <option key={u} value={u}>{u}</option>
                ))}
              </select>
            </label>
          )}

          {/* Compact FY Multi-Select Dropdown */}
          <div ref={fyDropdownRef} style={{ position: 'relative' }}>
            <button
              type="button"
              className="btn ghost sm minimal-pill-btn"
              onClick={() => setFyDropdownOpen((o) => !o)}
              title="Filter by Financial Year (default: Current FY). Select All FY or multiple years."
              style={{
                borderColor: selectedFys.includes('ALL') || selectedFys.length > 1 || selectedFys[0] !== currentFy ? '#2563eb' : '#e2e8f0',
                background: selectedFys.includes('ALL') || selectedFys.length > 1 || selectedFys[0] !== currentFy ? '#eff6ff' : '#ffffff',
                color: '#1e293b',
              }}
            >
              <span>📅 {fyButtonLabel}</span>
              <span style={{ fontSize: '9px', opacity: 0.65 }}>{fyDropdownOpen ? '▲' : '▼'}</span>
            </button>

            {fyDropdownOpen && (
              <div
                style={{
                  position: 'absolute',
                  top: 'calc(100% + 4px)',
                  right: 0,
                  zIndex: 60,
                  minWidth: '220px',
                  background: '#ffffff',
                  border: '1px solid #cbd5e1',
                  borderRadius: '8px',
                  boxShadow: '0 10px 25px rgba(15, 23, 42, 0.14)',
                  padding: '6px',
                }}
              >
                <div style={{ fontSize: '10.5px', fontWeight: 700, color: '#64748b', padding: '4px 8px', textTransform: 'uppercase', letterSpacing: '0.4px' }}>
                  Financial Year Filter
                </div>

                <label
                  style={{
                    display: 'flex',
                    alignItems: 'center',
                    justifyContent: 'space-between',
                    gap: '8px',
                    padding: '6px 8px',
                    borderRadius: '6px',
                    cursor: 'pointer',
                    fontSize: '12px',
                    fontWeight: 600,
                    background: selectedFys.includes('ALL') ? '#eff6ff' : 'transparent',
                    color: selectedFys.includes('ALL') ? '#1d4ed8' : '#0f172a',
                  }}
                >
                  <span style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                    <input
                      type="checkbox"
                      checked={selectedFys.includes('ALL')}
                      onChange={toggleAllFys}
                    />
                    <span>All FY</span>
                  </span>
                  <span className="tiny muted">{projects.length}</span>
                </label>

                <div style={{ height: '1px', background: '#e2e8f0', margin: '4px 0' }} />

                <div style={{ maxHeight: '190px', overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: '2px' }}>
                  {availableFys.map((fy) => {
                    const checked = !selectedFys.includes('ALL') && selectedFys.includes(fy)
                    const isCurr = fy === currentFy
                    return (
                      <label
                        key={fy}
                        style={{
                          display: 'flex',
                          alignItems: 'center',
                          justifyContent: 'space-between',
                          gap: '8px',
                          padding: '6px 8px',
                          borderRadius: '6px',
                          cursor: 'pointer',
                          fontSize: '12px',
                          fontWeight: isCurr ? 700 : 500,
                          background: checked ? '#f0fdf4' : 'transparent',
                          color: '#0f172a',
                        }}
                      >
                        <span style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                          <input
                            type="checkbox"
                            checked={checked}
                            onChange={() => toggleSingleFy(fy)}
                          />
                          <span>FY {fy}{isCurr ? ' (Current)' : ''}</span>
                        </span>
                        <span className="tiny muted">{fyCounts[fy] || 0}</span>
                      </label>
                    )
                  })}
                </div>

                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginTop: '6px', paddingTop: '6px', borderTop: '1px solid #e2e8f0' }}>
                  <button
                    type="button"
                    className="link-inline tiny"
                    onClick={() => {
                      setFyUserEdited(false)
                      setSelectedFys([currentFy])
                      setFyDropdownOpen(false)
                    }}
                  >
                    Reset to Current FY
                  </button>
                  <button
                    type="button"
                    className="btn ghost sm"
                    style={{ padding: '2px 8px', fontSize: '11px' }}
                    onClick={() => setFyDropdownOpen(false)}
                  >
                    Done
                  </button>
                </div>
              </div>
            )}
          </div>

          {/* Filters Box Toggle Button (click to reveal/hide filter box cleanly) */}
          <button
            type="button"
            className="btn ghost sm minimal-pill-btn"
            onClick={() => setFiltersOpen((o) => !o)}
            title="Show or hide Search Scope, Status, Sort, and Archive filters"
            style={{
              borderColor: filtersOpen || activeFilterCount > 0 ? '#2563eb' : '#e2e8f0',
              background: filtersOpen || activeFilterCount > 0 ? '#eff6ff' : '#ffffff',
              color: filtersOpen || activeFilterCount > 0 ? '#1d4ed8' : '#334155',
            }}
          >
            <span>🎛 Filters</span>
            {activeFilterCount > 0 && (
              <span className="minimal-count-dot">{activeFilterCount}</span>
            )}
          </button>

          {/* Select Mode Toggle Button (click to reveal/hide selection checkboxes) */}
          {viewMode !== 'pipeline' && (
            <button
              type="button"
              className="btn ghost sm minimal-pill-btn"
              onClick={() => {
                setSelectionMode((prev) => {
                  if (prev) setSelectedIds(new Set())
                  return !prev
                })
              }}
              title="Toggle row selection checkboxes for bulk actions"
              style={{
                borderColor: selectionMode ? '#2563eb' : '#e2e8f0',
                background: selectionMode ? '#eff6ff' : '#ffffff',
                color: selectionMode ? '#1d4ed8' : '#334155',
              }}
            >
              <span>{selectionMode ? '✕ Done' : '☑ Select'}</span>
            </button>
          )}
        </div>

        {/* Collapsible Filter Box — Hidden by default for minimal UI, appears when Filters button is clicked */}
        {filtersOpen && (
          <div className="minimal-filters-box">
            <div className="minimal-filter-group">
              <span className="minimal-filter-label">Scope</span>
              <div className="status-tabs scope-filter-tabs">
                <button
                  className={`status-tab ${scopeFilter === 'all' ? 'active' : ''}`}
                  onClick={() => setScopeFilter('all')}
                >
                  All ({isAdminOrOwner ? projects.length : myProjectsCount + sharedProjectsCount})
                </button>
                <button
                  className={`status-tab ${scopeFilter === 'mine' ? 'active' : ''}`}
                  onClick={() => setScopeFilter('mine')}
                >
                  My Quotations ({myProjectsCount})
                </button>
                <button
                  className={`status-tab ${scopeFilter === 'shared' ? 'active' : ''}`}
                  onClick={() => setScopeFilter('shared')}
                >
                  🤝 Shared with Me {sharedProjectsCount > 0 ? `(${sharedProjectsCount})` : ''}
                </button>
                {remindersCount > 0 && (
                  <button
                    className={`status-tab ${scopeFilter === 'reminders' ? 'active' : ''}`}
                    onClick={() => setScopeFilter('reminders')}
                    style={{ color: scopeFilter === 'reminders' ? '#fff' : '#b45309', background: scopeFilter === 'reminders' ? '#f59e0b' : '#fffbeb' }}
                  >
                    🔔 Reminders ({remindersCount})
                  </button>
                )}
              </div>
            </div>

            <div className="minimal-filter-group">
              <span className="minimal-filter-label">Status</span>
              <div className="status-tabs">
                {[
                  { id: 'all', label: 'Active' },
                  { id: 'quoted', label: 'Quoted' },
                  { id: 'negotiating', label: 'Negotiating' },
                  { id: 'won', label: 'Won / Orders' },
                  { id: 'loss', label: 'Loss' },
                ].map(({ id, label }) => (
                  <button
                    key={id}
                    className={`status-tab ${statusFilter === id ? 'active' : ''}`}
                    onClick={() => setStatusFilter(id)}
                  >
                    {label}
                  </button>
                ))}
              </div>
            </div>

            <div className="minimal-filter-group">
              <span className="minimal-filter-label">Date Range</span>
              <div style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
                <input
                  type="date"
                  className="select-input compact"
                  value={dateFrom}
                  onChange={(e) => setDateFrom(e.target.value)}
                  aria-label="Filter projects from date"
                  title="From date"
                />
                <span className="tiny muted">to</span>
                <input
                  type="date"
                  className="select-input compact"
                  value={dateTo}
                  onChange={(e) => setDateTo(e.target.value)}
                  aria-label="Filter projects to date"
                  title="To date"
                />
              </div>
            </div>

            <div className="minimal-filter-group" style={{ marginLeft: 'auto', flexDirection: 'row', alignItems: 'center', gap: 12 }}>
              <label className="checkbox-label" style={{ fontSize: '12px' }}>
                <input
                  type="checkbox"
                  checked={showArchived}
                  onChange={(e) => setShowArchived(e.target.checked)}
                />
                <span>Archived</span>
              </label>

              <div className="sort-group">
                <select
                  value={sortBy}
                  onChange={(e) => setSortBy(e.target.value as SortField)}
                  className="select-input compact"
                >
                  <option value="updated_at">Recently Updated</option>
                  <option value="name">Project Name</option>
                  <option value="total">Quotation Amount</option>
                  <option value="created_at">Date Created</option>
                </select>
                <button
                  className="icon-btn sm"
                  title={sortAsc ? 'Ascending' : 'Descending'}
                  onClick={() => setSortAsc(!sortAsc)}
                >
                  {sortAsc ? '↑' : '↓'}
                </button>
              </div>

              {activeFilterCount > 0 && (
                <button
                  type="button"
                  className="link-inline tiny"
                  onClick={() => {
                    setSearchType('qtn')
                    setStaffFilter('all')
                    setScopeFilter('all')
                    setStatusFilter('all')
                    setShowArchived(false)
                    setDateFrom('')
                    setDateTo('')
                    setSortBy('updated_at')
                    setSortAsc(false)
                  }}
                >
                  Reset
                </button>
              )}
            </div>
          </div>
        )}
      </div>

      {/* Batch Actions Bar */}
      {selectedIds.size > 0 && (
        <div className="batch-actions-bar">
          <div className="batch-actions-left">
            <span className="batch-count-badge">
              {selectedIds.size} quotation{selectedIds.size > 1 ? 's' : ''} selected
            </span>
            <button
              type="button"
              className="btn ghost sm"
              onClick={() => setSelectedIds(new Set())}
            >
              Clear Selection
            </button>
          </div>
          <div className="batch-actions-right">
            {isAdminOrOwner && (
              <button
                type="button"
                className="btn danger sm"
                onClick={handleTriggerBatchDelete}
                style={{ display: 'flex', alignItems: 'center', gap: '6px' }}
              >
                {Icon.trash} Delete Selected ({selectedIds.size})
              </button>
            )}
          </div>
        </div>
      )}

      {/* Projects Table */}
      <div className="card table-card">
        {loading ? (
          <div className="page-loading">
            <Spinner size={28} />
            <p className="muted">Loading projects…</p>
          </div>
        ) : filteredProjects.length === 0 ? (
          <EmptyGuide
            title={
              scopeFilter === 'shared'
                ? 'No quotations shared with you yet'
                : scopeFilter === 'mine'
                  ? 'No personal quotations yet'
                  : 'No quotations match these filters'
            }
            nextStep={
              search || statusFilter !== 'all' || showArchived
                ? 'Clear your search query or reset filters to see all quotations in this financial year.'
                : scopeFilter === 'shared'
                  ? 'Ask an Admin or colleague to share a quotation with you, or create your own quotation.'
                  : 'Click "+ New Project" to create a quotation and auto-generate its QTN number.'
            }
            actionLabel={search || statusFilter !== 'all' || showArchived ? 'Reset Filters' : '+ Create First Project'}
            onAction={
              search || statusFilter !== 'all' || showArchived
                ? () => {
                    setSearch('')
                    setStatusFilter('all')
                    setShowArchived(false)
                  }
                : onNewProject
            }
          />
        ) : viewMode === 'pipeline' ? (
          <div>
            {/* Pipeline Funnel Header */}
            <div
              style={{
                padding: '14px 18px',
                background: '#ffffff',
                borderBottom: '1px solid #e2e8f0',
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'space-between',
                flexWrap: 'wrap',
                gap: '12px',
              }}
            >
              <div style={{ display: 'flex', alignItems: 'center', gap: '18px', flexWrap: 'wrap' }}>
                <div>
                  <span style={{ fontSize: '10.5px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase', letterSpacing: '0.04em' }}>
                    Active Pipeline Value
                  </span>
                  <div style={{ fontSize: '18px', fontWeight: 800, color: '#0f172a' }}>
                    {inr(Math.round(pipelineData.activePipelineTotal))}
                  </div>
                </div>
                <div style={{ width: '1px', height: '28px', background: '#e2e8f0' }} />
                <div>
                  <span style={{ fontSize: '10.5px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase', letterSpacing: '0.04em' }}>
                    Won Deals Total
                  </span>
                  <div style={{ fontSize: '18px', fontWeight: 800, color: '#15803d' }}>
                    {inr(Math.round(pipelineData.totals.pending_order || 0))}
                  </div>
                </div>
                <div style={{ width: '1px', height: '28px', background: '#e2e8f0' }} />
                <div>
                  <span style={{ fontSize: '10.5px', fontWeight: 700, color: '#64748b', textTransform: 'uppercase', letterSpacing: '0.04em' }}>
                    Total Opportunities
                  </span>
                  <div style={{ fontSize: '18px', fontWeight: 800, color: '#0f172a' }}>
                    {filteredProjects.length} Deals
                  </div>
                </div>
              </div>
              <div className="tiny text-muted">
                Drag cards between columns or change stage cleanly
              </div>
            </div>

            {/* 5-Column Pipeline Kanban */}
            <div className="pipeline-board-container">
              {PIPELINE_COLUMNS.map((col) => {
                const colProjects = pipelineData.groups[col.id] || []
                const colTotal = pipelineData.totals[col.id as keyof typeof pipelineData.totals] || 0
                const isDragOver = dragOverColumn === col.id

                return (
                  <div
                    key={col.id}
                    className={'pipeline-column ' + (isDragOver ? 'drag-over' : '')}
                    onDragOver={(e) => {
                      e.preventDefault()
                      e.dataTransfer.dropEffect = 'move'
                      if (dragOverColumn !== col.id) setDragOverColumn(col.id)
                    }}
                    onDragLeave={(e) => {
                      if (dragOverColumn === col.id) setDragOverColumn(null)
                    }}
                    onDrop={(e) => {
                      e.preventDefault()
                      setDragOverColumn(null)
                      const pId = e.dataTransfer.getData('text/plain') || draggedProjectId
                      if (pId) handleUpdateProjectStatus(pId, col.id)
                      setDraggedProjectId(null)
                    }}
                  >
                    {/* Column Header */}
                    <div className="pipeline-column-header">
                      <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between' }}>
                        <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                          <span>{col.icon}</span>
                          <strong style={{ fontSize: '12.5px', color: col.color }}>{col.title}</strong>
                        </div>
                        <span
                          className="chip sm font-bold"
                          style={{
                            fontSize: '10px',
                            background: col.bg,
                            color: col.color,
                            borderColor: col.border,
                          }}
                        >
                          {colProjects.length}
                        </span>
                      </div>
                      <div style={{ fontSize: '11px', fontWeight: 700, color: '#047857' }}>
                        {inr(Math.round(colTotal))}
                      </div>
                    </div>

                    {/* Column Cards */}
                    <div className="pipeline-cards-list">
                      {colProjects.length === 0 ? (
                        <div
                          className="tiny muted text-center"
                          style={{ padding: '30px 10px', border: '1.5px dashed #e2e8f0', borderRadius: '6px' }}
                        >
                          No quotations in this stage
                        </div>
                      ) : (
                        colProjects.map((p) => {
                          const buyer = p.summary?.client_info?.buyer_name || p.summary?.client_info?.name || ''
                          const city = p.summary?.client_info?.city || p.summary?.client_info?.state || ''
                          const bodies = p.summary?.total_combined_bodies || p.summary?.bodies
                          const rev = parseRevision(p.name).currentRev

                          return (
                            <div
                              key={p.id}
                              className="pipeline-card"
                              draggable={true}
                              onDragStart={(e) => {
                                e.dataTransfer.setData('text/plain', p.id)
                                setDraggedProjectId(p.id)
                              }}
                              onDragEnd={() => setDraggedProjectId(null)}
                              onClick={() => onOpenProject(p.id)}
                              title="Click to open quotation in Calculator (Drag to move stage)"
                            >
                              {/* Card Header: QTN Name & Stage Selector */}
                              <div style={{ display: 'flex', alignItems: 'flex-start', justifyContent: 'space-between', gap: 6 }}>
                                <div>
                                  <strong style={{ fontSize: '13px', color: '#1e40af', display: 'flex', alignItems: 'center', gap: 5, flexWrap: 'wrap' }}>
                                    📄 {p.name}
                                    {p.active_lock && !p.active_lock.is_mine && (
                                      <span style={{ fontSize: 10, padding: '1px 5px', borderRadius: 4, background: '#fef2f2', color: '#991b1b', border: '1px solid #fecaca' }}>
                                        🔒 @{p.active_lock.username}
                                      </span>
                                    )}
                                  </strong>
                                  {rev && (
                                    <span className="version-pill" style={{ fontSize: 9.5, padding: '0 4px', marginTop: 2 }}>
                                      Rev {rev}
                                    </span>
                                  )}
                                </div>
                                <select
                                  value={isWonOrderStatus(p.status) ? (p.status === 'won' || p.status === 'approved' ? (isAdminOrOwner ? 'pending_order' : p.status) : p.status) : col.id}
                                  onChange={(e) => handleUpdateProjectStatus(p.id, e.target.value as ProjectStatus)}
                                  onClick={(e) => e.stopPropagation()}
                                  className="pipeline-status-select"
                                  title="Change deal stage"
                                  disabled={!isAdminOrOwner && isWonOrderStatus(p.status)}
                                >
                                  <option value="draft">📝 Draft</option>
                                  {getAllowedQuoteSelectStatuses(p.status, isAdminOrOwner).map((opt) => (
                                    <option key={opt.value} value={opt.value}>
                                      {opt.label}
                                    </option>
                                  ))}
                                </select>
                              </div>

                              {/* Client & Specs */}
                              <div style={{ fontSize: '11.5px', color: '#334155' }}>
                                <div style={{ fontWeight: 600, color: '#0f172a' }}>
                                  {buyer || '(Client not specified)'}
                                </div>
                                {city && <div className="tiny muted">{city}</div>}
                                {bodies ? (
                                  <div className="tiny" style={{ color: '#0369a1', fontWeight: 600, marginTop: 2 }}>
                                    📦 {bodies} Bodies
                                  </div>
                                ) : null}
                              </div>

                              {/* Quotation Amount & Badges */}
                              <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', borderTop: '1px dashed #e2e8f0', paddingTop: 6 }}>
                                <strong style={{ fontSize: '13.5px', color: '#16a34a' }} title="Total Incl. 18% GST">
                                  {resolveQuotationAmounts(p).withGst > 0 ? inr(resolveQuotationAmounts(p).withGst) : '—'}
                                </strong>
                                <div className="tiny text-muted">
                                  @{p.created_by || 'staff'}
                                </div>
                              </div>

                              {/* Active Reminders / Badges */}
                              {p.summary?.reminder && !p.summary.reminder.dismissed && (
                                <div
                                  className="chip warning sm"
                                  style={{ fontSize: 9.5, padding: '1px 5px', display: 'flex', alignItems: 'center', gap: 3 }}
                                >
                                  🔔 {new Date(p.summary.reminder.date).toLocaleDateString('en-IN', { month: 'short', day: 'numeric' })}, {new Date(p.summary.reminder.date).toLocaleTimeString('en-IN', { hour: '2-digit', minute: '2-digit' })}
                                </div>
                              )}
                            </div>
                          )
                        })
                      )}
                    </div>
                  </div>
                )
              })}
            </div>
          </div>
        ) : (
          <div className="table-scroll-wrap">
            <table className="tbl full-table">
            <thead>
              <tr>
                {selectionMode && (
                  <th style={{ width: '36px', textAlign: 'center' }}>
                    <input
                      type="checkbox"
                      aria-label="Select all visible quotations"
                      checked={allVisibleSelected}
                      ref={(el) => {
                        if (el) el.indeterminate = someVisibleSelected && !allVisibleSelected
                      }}
                      onChange={handleToggleSelectAll}
                    />
                  </th>
                )}
                <th>{viewMode === 'folders' ? 'Project / Quotation' : 'Project Name'}</th>
                <th>Client</th>
                <th>Status</th>
                <th>Ver</th>
                <th className="r">Total</th>
                <th>Owner</th>
                <th>Updated</th>
                <th className="r">Actions</th>
              </tr>
            </thead>
            <tbody>
              {viewMode === 'folders' ? (
                visibleFolders.map((folder) => {
                  const isOpen = Boolean(openFolders[folder.id])
                  const latest = folder.latestRevision
                  const hasNewer = (org.current_template_version || 1) > latest.template_version
                  const folderAllSelected = folder.revisions.length > 0 && folder.revisions.every((r) => selectedIds.has(r.id))
                  const folderSomeSelected = folder.revisions.some((r) => selectedIds.has(r.id))

                  return (
                    <Fragment key={folder.id}>
                      {/* Project Folder Header Row (Click anywhere to open/close) */}
                      <tr
                        className={`folder-header-row ${folder.hasActive ? 'selected-row' : ''}`}
                        onClick={() => toggleFolder(folder.id)}
                        style={{ cursor: 'pointer' }}
                      >
                        {selectionMode && (
                          <td style={{ width: '36px', textAlign: 'center' }} onClick={(e) => e.stopPropagation()}>
                            <input
                              type="checkbox"
                              aria-label={`Select folder ${folder.folderName}`}
                              checked={folderAllSelected}
                              ref={(el) => {
                                if (el) el.indeterminate = folderSomeSelected && !folderAllSelected
                              }}
                              onChange={(e) => handleToggleFolderSelect(folder, e.target.checked)}
                            />
                          </td>
                        )}
                        <td>
                          <div className="row gap" style={{ flexWrap: 'wrap' }}>
                            <button
                              className="folder-toggle-btn"
                              onClick={(e) => {
                                e.stopPropagation()
                                toggleFolder(folder.id)
                              }}
                              title={isOpen ? 'Click to close folder' : 'Click to open folder'}
                            >
                              <span className="folder-icon">{Icon.folder}</span>
                              <strong>{folder.folderName}</strong>
                              <span style={{ color: 'var(--muted)', display: 'inline-flex' }}>
                                {isOpen ? Icon.chevronDown : Icon.chevronRight}
                              </span>
                            </button>
                            <span className="folder-count-badge">
                              {folder.totalCount} File{folder.totalCount > 1 ? 's' : ''} ({folder.revisions.map((r) => parseRevision(r.name).currentRev).join(', ')})
                            </span>
                            {folder.hasActive && <span className="chip ok">Active Folder</span>}
                            {(() => {
                              const folderSharedRaw = Array.from(
                                new Set(
                                  folder.revisions.flatMap((r) => getEffectiveProjectSharedWith(r, savedClients)),
                                ),
                              )
                              const folderShared = resolveSharedStaffNames(folderSharedRaw, shareMembers)
                              const hasSharedToMe = folder.revisions.some(
                                (r) =>
                                  isQuotationSharedWithUser(
                                    getEffectiveProjectSharedWith(r, savedClients),
                                    session.username,
                                    session.user_id,
                                  ) && r.created_by !== session.username,
                              )
                              if (!hasSharedToMe && !folderShared.label) return null
                              return (
                                <span
                                  className="chip purple sm"
                                  title={folderShared.label ? `Shared with: ${folderShared.label}` : 'Contains shared quotations'}
                                >
                                  Shared: {folderShared.label || 'You'}
                                </span>
                              )
                            })()}
                          </div>
                        </td>
                        <td>
                          {(() => {
                            const clientInfo = latest.summary?.client_info || folder.revisions.find((r) => r.summary?.client_info?.buyer_name)?.summary?.client_info
                            const folderClient = clientInfo?.buyer_name || ''
                            const qtnNo = clientInfo?.qtn_no
                            const city = clientInfo?.buyer_city || ''
                            const address = clientInfo?.buyer_address || ''
                            if (!folderClient) return <span className="muted tiny">—</span>
                            return (
                              <div style={{ display: 'flex', flexDirection: 'column', gap: 2 }}>
                                <strong style={{ color: '#0f172a', fontSize: '12px' }}>{folderClient}</strong>
                                <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap', alignItems: 'center' }}>
                                  {qtnNo && <span className="tiny font-mono text-muted" style={{ fontSize: '10.5px' }}>{qtnNo}</span>}
                                  {(city || address) && (
                                    <span className="tiny text-muted" style={{ fontSize: '10.5px', color: '#64748b', display: 'inline-flex', alignItems: 'center', gap: '2px' }} title={address}>
                                      📍 {city || (address.length > 25 ? address.slice(0, 25) + '…' : address)}
                                    </span>
                                  )}
                                </div>
                              </div>
                            )
                          })()}
                        </td>
                        <td>
                          {(() => {
                            const isWon = !latest.is_archived && isWonOrderStatus(latest.status)
                            const isLoss = latest.is_archived || latest.status === 'loss' || latest.status === 'archived' || latest.status === 'lost' || latest.status === 'cancelled'
                            const isNeg = latest.status === 'negotiating'
                            const label = isWon ? getOrderStageLabel(latest.status) : latest.status === 'cancelled' ? 'Cancelled' : isLoss ? 'Loss' : isNeg ? 'Negotiating' : 'Quoted'
                            const cls = isWon ? 'won' : isLoss ? 'loss' : isNeg ? 'negotiating' : 'quoted'
                            const sc = isWon ? getOrderStageColors(latest.status) : null
                            return (
                              <span
                                className={`status-pill status-${cls}`}
                                style={sc && latest.status !== 'won' && latest.status !== 'approved' ? { background: sc.bg, color: sc.color, border: `1px solid ${sc.border}` } : undefined}
                              >
                                {label}
                              </span>
                            )
                          })()}
                          {latest.summary?.discount_request?.status === 'pending' && (
                            <span
                              className="chip warning sm"
                              style={{ marginLeft: '4px', fontSize: '11px', padding: '2px 6px' }}
                              title={`Staff @${latest.summary.discount_request.requested_by} requested ${latest.summary.discount_request.requested_pct}% discount`}
                            >
                              ⏳ {latest.summary.discount_request.requested_pct}% Disc Req
                            </span>
                          )}
                          {latest.summary?.reminder && !latest.summary.reminder.dismissed && (
                            <span
                              className="chip warning sm"
                              style={{ marginLeft: '4px', fontSize: '10px', padding: '1px 5px', gap: '3px', fontWeight: 600 }}
                              title={`Alarm Reminder: ${latest.summary.reminder.note || 'Follow up'} (Due: ${new Date(latest.summary.reminder.date).toLocaleDateString()} at ${new Date(latest.summary.reminder.date).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' })})`}
                            >
                              🔔 {new Date(latest.summary.reminder.date).toLocaleDateString('en-IN', { month: 'short', day: 'numeric' })}, {new Date(latest.summary.reminder.date).toLocaleTimeString('en-IN', { hour: '2-digit', minute: '2-digit' })}
                            </span>
                          )}
                        </td>
                        <td>
                          <div className="template-badge-wrap">
                            <span className="version-pill">v{latest.template_version}</span>
                            {hasNewer && (
                              <span className="upgrade-hint" title={`Template v${org.current_template_version} available`}>
                                ↑ v{org.current_template_version}
                              </span>
                            )}
                          </div>
                        </td>
                        <td className="r font-bold text-green" title="Total Incl. 18% GST">
                          {resolveQuotationAmounts(latest).withGst > 0 ? inr(resolveQuotationAmounts(latest).withGst) : '—'}
                        </td>
                        <td className="muted tiny">
                          {latest.created_by || 'Unknown'}
                        </td>
                        <td className="muted tiny">{timeAgo(latest.updated_at)}</td>
                        <td className="r">
                          <div className="folder-actions" onClick={(e) => e.stopPropagation()}>
                            <button
                              className="btn primary sm folder-open-btn"
                              onClick={() => onOpenProject(latest.id)}
                              title={
                                latest.active_lock && !latest.active_lock.is_mine
                                  ? `Locked: currently open by @${latest.active_lock.username}`
                                  : `Open latest revision (${folder.latestRevChar})`
                              }
                              style={
                                latest.active_lock && !latest.active_lock.is_mine
                                  ? { opacity: 0.75, background: '#fee2e2', color: '#991b1b', borderColor: '#fca5a5' }
                                  : undefined
                              }
                            >
                              {latest.active_lock && !latest.active_lock.is_mine
                                ? `🔒 Open by @${latest.active_lock.username}`
                                : `Open Latest (${folder.latestRevChar})`}
                            </button>
                            {isAdminOrOwner && onOpenCadStudio && (
                              <button
                                type="button"
                                className="btn ghost sm"
                                title={latest.summary?.cad_layout ? 'Open saved CAD drawing' : 'Open latest revision in CAD Studio'}
                                onClick={() => onOpenCadStudio(latest.id)}
                              >
                                📐 CAD
                              </button>
                            )}
                            <button
                              className="btn ghost sm"
                              title={`Revise to Rev ${folder.nextRevChar}`}
                              onClick={() => {
                                setReviseProj(latest)
                                setRevName(folder.nextName)
                              }}
                            >
                              {Icon.refresh} Revise ({folder.nextRevChar})
                            </button>
                          </div>
                        </td>
                      </tr>

                      {/* Contained Revision Files (Only opened when folder is clicked!) */}
                      {isOpen && folder.revisions.map((file) => renderProjectRow(file, true))}
                    </Fragment>
                  )
                })
              ) : (
                visibleFlatProjects.map((p) => renderProjectRow(p, false))
              )}
            </tbody>
          </table>
          {(viewMode === 'folders' ? projectFolders.length > visibleLimit : filteredProjects.length > visibleLimit) && (
            <div
              style={{
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'space-between',
                flexWrap: 'wrap',
                gap: '10px',
                padding: '10px 14px',
                borderTop: '1px solid #e2e8f0',
                background: '#f8fafc',
              }}
            >
              <span className="tiny muted">
                Showing {Math.min(visibleLimit, viewMode === 'folders' ? projectFolders.length : filteredProjects.length)} of{' '}
                {viewMode === 'folders' ? projectFolders.length : filteredProjects.length} {viewMode === 'folders' ? 'folders' : 'quotations'}
              </span>
              <div style={{ display: 'flex', gap: '8px' }}>
                <button
                  type="button"
                  className="btn ghost sm"
                  onClick={() => setVisibleLimit((prev) => prev + DEFAULT_VISIBLE_LIMIT)}
                >
                  Show {DEFAULT_VISIBLE_LIMIT} more
                </button>
                <button
                  type="button"
                  className="btn ghost sm"
                  onClick={() => setVisibleLimit(viewMode === 'folders' ? projectFolders.length : filteredProjects.length)}
                >
                  Show all ({viewMode === 'folders' ? projectFolders.length : filteredProjects.length})
                </button>
              </div>
            </div>
          )}
          </div>
        )}
      </div>

      {/* Revise Quotation Dialog */}
      {reviseProj && (
        <div className="overlay" onMouseDown={() => setReviseProj(null)}>
          <div className="dialog" role="dialog" onMouseDown={(e) => e.stopPropagation()}>
            <div className="dialog-header">
              {Icon.refresh}
              <div>
                <h3 style={{ margin: 0 }}>Create Revision {parseRevision(reviseProj.name).nextRev}</h3>
                <span className="tiny text-muted">From “{reviseProj.name}”</span>
              </div>
            </div>
            <p className="tiny muted mt-2" style={{ lineHeight: 1.5 }}>
              This will create a new quotation snapshot <strong>Rev {parseRevision(reviseProj.name).nextRev}</strong> with all current inputs, rates, profit margins, and discounts intact.
              The prior quotation (<strong>Rev {parseRevision(reviseProj.name).currentRev}</strong>) will remain preserved in your projects list.
            </p>
            <div className="form mt-3">
              <label>
                <span>Revision Quotation Name</span>
                <input
                  type="text"
                  autoFocus
                  className="modal-input"
                  value={revName}
                  onChange={(e) => setRevName(e.target.value)}
                  onKeyDown={(e) => e.key === 'Enter' && handleRevise()}
                />
              </label>
            </div>
            <div className="dialog-actions mt-4">
              <button className="btn ghost" onClick={() => setReviseProj(null)}>
                Cancel
              </button>
              <button className="btn primary" onClick={handleRevise} disabled={!revName.trim()}>
                {Icon.refresh} Create Rev {parseRevision(reviseProj.name).nextRev}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Rename Dialog */}
      {renameProj && (
        <div className="overlay" onMouseDown={() => setRenameProj(null)}>
          <div className="dialog" role="dialog" onMouseDown={(e) => e.stopPropagation()}>
            <h3>Rename Project</h3>
            <p className="tiny muted">Enter a new title for this project</p>
            <input
              type="text"
              autoFocus
              className="modal-input"
              value={newName}
              onChange={(e) => setNewName(e.target.value)}
              onKeyDown={(e) => e.key === 'Enter' && handleRename()}
            />
            <div className="dialog-actions mt-4">
              <button className="btn ghost" onClick={() => setRenameProj(null)}>
                Cancel
              </button>
              <button className="btn primary" onClick={handleRename}>
                Save Name
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Duplicate Dialog */}
      {duplicateProj && (
        <div className="overlay" onMouseDown={() => setDuplicateProj(null)}>
          <div className="dialog" role="dialog" onMouseDown={(e) => e.stopPropagation()}>
            <h3>Duplicate Project</h3>
            <p className="tiny muted">
              Creates an independent copy of <strong>{duplicateProj.name}</strong>. Changes to the copy will never affect the original project.
            </p>
            <div className="form">
              <label>
                <span>New Project Name</span>
                <input
                  type="text"
                  autoFocus
                  value={dupName}
                  onChange={(e) => setDupName(e.target.value)}
                  onKeyDown={(e) => e.key === 'Enter' && handleDuplicate()}
                />
              </label>

              <div className="duplicate-template-choice">
                <span className="tiny font-bold text-muted">Template Version for Duplicate:</span>
                <label className="radio-label">
                  <input
                    type="radio"
                    name="dup_version"
                    checked={!dupUseLatest}
                    onChange={() => setDupUseLatest(false)}
                  />
                  <div>
                    <strong>Retain original Template (v{duplicateProj.template_version})</strong>
                    <span className="tiny muted block">Keep identical formula and rule definitions as the source</span>
                  </div>
                </label>
                <label className="radio-label">
                  <input
                    type="radio"
                    name="dup_version"
                    checked={dupUseLatest}
                    onChange={() => setDupUseLatest(true)}
                  />
                  <div>
                    <strong>Apply Organisation Default (v{org.current_template_version || 1})</strong>
                    <span className="tiny muted block">Snapshots the currently published default template rules</span>
                  </div>
                </label>
              </div>
            </div>

            <div className="dialog-actions mt-4">
              <button className="btn ghost" onClick={() => setDuplicateProj(null)}>
                Cancel
              </button>
              <button className="btn primary" onClick={handleDuplicate}>
                Create Duplicate
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Share Quotation Dialog */}
      {shareProj && (
        <div className="overlay" onMouseDown={() => setShareProj(null)}>
          <div className="dialog" role="dialog" onMouseDown={(e) => e.stopPropagation()} style={{ maxWidth: 440 }}>
            <div className="dialog-header">
              {Icon.users}
              <div>
                <h3 style={{ margin: 0 }}>Share Quotation</h3>
                <span className="tiny text-muted">“{shareProj.name}”</span>
              </div>
            </div>

            <div className="share-member-list mt-3">
              {loadingMembers ? (
                <div style={{ textAlign: 'center', padding: '16px 0' }}>
                  <Spinner size={20} />
                </div>
              ) : filterShareableStaffMembers(shareMembers, session.username).length === 0 ? (
                <div className="empty" style={{ padding: '14px 0' }}>
                  <p className="tiny muted">No other staff members found.</p>
                </div>
              ) : (
                filterShareableStaffMembers(shareMembers, session.username)
                  .map((m) => {
                    const currentShared = Array.isArray(shareProj.summary?.shared_with)
                      ? shareProj.summary.shared_with
                      : []
                    const isShared = currentShared.includes(m.username)
                    return (
                      <div
                        key={m.username}
                        className="row between p-2"
                        style={{ borderBottom: '1px solid var(--line)' }}
                      >
                        <div className="row gap">
                          <div className="avatar sm" style={{ background: '#1e3a8a', color: '#fff', fontSize: 11 }}>
                            {m.username[0].toUpperCase()}
                          </div>
                          <div>
                            <strong>@{m.username}</strong>
                            <div className="tiny muted">Staff</div>
                          </div>
                        </div>
                        <button
                          className={`btn sm ${isShared ? 'danger ghost' : 'primary'}`}
                          onClick={() => handleToggleShare(m.username)}
                        >
                          {isShared ? 'Revoke Access' : 'Share Access'}
                        </button>
                      </div>
                    )
                  })
              )}
            </div>

            <div className="dialog-actions mt-4">
              <button className="btn primary" onClick={() => setShareProj(null)}>
                Done
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Single Quotation Permanent Deletion Dialog (Requires Exact Name) */}
      {singleDeleteProj && (
        <div className="overlay" onMouseDown={() => !deletingSingle && setSingleDeleteProj(null)}>
          <div className="dialog danger-dialog" role="dialog" onMouseDown={(e) => e.stopPropagation()} style={{ maxWidth: 440 }}>
            <div className="dialog-header">
              <span style={{ color: '#dc2626', display: 'flex', alignItems: 'center' }}>{Icon.trash}</span>
              <div>
                <h3 style={{ margin: 0, color: '#dc2626' }}>Delete Quotation</h3>
                <span className="tiny text-muted">{singleDeleteProj.name}</span>
              </div>
            </div>
            <p className="tiny muted mt-2" style={{ lineHeight: 1.5 }}>
              This will permanently delete quotation <strong>“{singleDeleteProj.name}”</strong> and its calculation history. This action <strong>cannot be undone</strong>.
            </p>
            <div className="form mt-3">
              <label>
                <span style={{ fontSize: '12px' }}>
                  To confirm, type <strong>{singleDeleteProj.name}</strong> in the box below:
                </span>
                <div className="confirm-name-target">{singleDeleteProj.name}</div>
                <input
                  type="text"
                  autoFocus
                  className="modal-input"
                  placeholder="Type quotation name to confirm"
                  value={confirmNameInput}
                  onChange={(e) => setConfirmNameInput(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter' && confirmNameInput.trim() === singleDeleteProj.name.trim()) {
                      handleConfirmSingleDelete()
                    }
                  }}
                />
              </label>
            </div>
            <div className="dialog-actions mt-4" style={{ flexDirection: 'column', alignItems: 'stretch', gap: 6 }}>
              <div className="dialog-footer-split">
                <button
                  type="button"
                  className="btn ghost sm"
                  onClick={() => setSingleDeleteProj(null)}
                  disabled={deletingSingle}
                >
                  Cancel
                </button>
                <button
                  type="button"
                  className="btn danger sm"
                  disabled={confirmNameInput.trim() !== singleDeleteProj.name.trim() || deletingSingle}
                  title={
                    deletingSingle
                      ? 'Deleting quotation…'
                      : confirmNameInput.trim() !== singleDeleteProj.name.trim()
                        ? `Disabled: Type exact name "${singleDeleteProj.name}" above to confirm`
                        : 'Permanently delete this quotation'
                  }
                  onClick={handleConfirmSingleDelete}
                  style={{ display: 'flex', alignItems: 'center', gap: '6px' }}
                >
                  {deletingSingle ? <Spinner size={14} /> : Icon.trash} Delete Permanently
                </button>
              </div>
              {confirmNameInput.trim() !== singleDeleteProj.name.trim() && (
                <div className="disabled-hint" style={{ justifyContent: 'flex-end' }}>
                  Type the exact quotation name above to unlock Delete
                </div>
              )}
            </div>
          </div>
        </div>
      )}

      {/* Multiple Quotations Batch Deletion Dialog (Requires Account Password) */}
      {showBatchDeleteModal && (
        <div className="overlay" onMouseDown={() => !deletingBatch && setShowBatchDeleteModal(false)}>
          <div className="dialog danger-dialog" role="dialog" onMouseDown={(e) => e.stopPropagation()} style={{ maxWidth: 460 }}>
            <div className="dialog-header">
              <span style={{ color: '#dc2626', display: 'flex', alignItems: 'center' }}>{Icon.trash}</span>
              <div>
                <h3 style={{ margin: 0, color: '#dc2626' }}>Delete {selectedIds.size} Quotations</h3>
                <span className="tiny text-muted">Batch Permanent Deletion</span>
              </div>
            </div>
            <p className="tiny muted mt-2" style={{ lineHeight: 1.5 }}>
              You are about to permanently delete <strong>{selectedIds.size}</strong> quotations and their entire calculation histories. This action <strong>cannot be undone</strong>.
            </p>
            <div
              className="batch-delete-preview-box mt-2"
              style={{
                maxHeight: '120px',
                overflowY: 'auto',
                background: '#f8fafc',
                border: '1px solid #e2e8f0',
                borderRadius: '6px',
                padding: '8px 12px',
              }}
            >
              <ul style={{ margin: 0, paddingLeft: '18px', fontSize: '12px', color: '#475569' }}>
                {Array.from(selectedIds).map((id) => {
                  const p = projects.find((proj) => proj.id === id)
                  const buyer = p?.summary?.client_info?.buyer_name
                  return (
                    <li key={id} style={{ marginBottom: '2px' }}>
                      <strong>{p?.name || id}</strong>
                      {buyer ? <span className="tiny muted"> — {buyer}</span> : null}
                    </li>
                  )
                })}
              </ul>
            </div>
            <div className="form mt-3">
              <label>
                <span style={{ fontSize: '12px', fontWeight: 600 }}>Enter your account password to confirm deletion:</span>
                <input
                  type="password"
                  autoFocus
                  className="modal-input"
                  placeholder="Enter your account password"
                  value={batchDeletePassword}
                  onChange={(e) => {
                    setBatchDeletePassword(e.target.value)
                    if (batchDeleteError) setBatchDeleteError('')
                  }}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter' && batchDeletePassword && !deletingBatch) {
                      handleConfirmBatchDelete()
                    }
                  }}
                />
              </label>
              {batchDeleteError && (
                <div className="tiny mt-1" style={{ color: '#dc2626', fontWeight: 600 }}>
                  {batchDeleteError}
                </div>
              )}
            </div>
            <div className="dialog-actions mt-4" style={{ flexDirection: 'column', alignItems: 'stretch', gap: 6 }}>
              <div className="dialog-footer-split">
                <button
                  type="button"
                  className="btn ghost sm"
                  onClick={() => setShowBatchDeleteModal(false)}
                  disabled={deletingBatch}
                >
                  Cancel
                </button>
                <button
                  type="button"
                  className="btn danger sm"
                  disabled={!batchDeletePassword || deletingBatch}
                  title={
                    deletingBatch
                      ? 'Deleting selected quotations…'
                      : !batchDeletePassword
                        ? 'Disabled: Enter your account password above to confirm'
                        : `Permanently delete ${selectedIds.size} quotations`
                  }
                  onClick={handleConfirmBatchDelete}
                  style={{ display: 'flex', alignItems: 'center', gap: '6px' }}
                >
                  {deletingBatch ? <Spinner size={14} /> : Icon.trash} Confirm &amp; Delete All ({selectedIds.size})
                </button>
              </div>
              {!batchDeletePassword && (
                <div className="disabled-hint" style={{ justifyContent: 'flex-end' }}>
                  Enter your account password above to unlock batch deletion
                </div>
              )}
            </div>
          </div>
        </div>
      )}
      <PendingOrderModal
        open={Boolean(pendingOrderTarget)}
        project={pendingOrderTarget}
        org={org}
        token={session.token}
        actorUsername={session.username}
        saving={savingPendingOrder}
        onCancel={() => setPendingOrderTarget(null)}
        onConfirm={handleConfirmPendingOrderModal}
      />
    </div>
  )
}
