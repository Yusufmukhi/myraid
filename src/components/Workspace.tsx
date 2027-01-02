function validateMixedPassword(pwd: string): { valid: boolean; error?: string } {
  if (!pwd || pwd.length < 10) {
    return { valid: false, error: 'Password must be at least 10 characters long.' }
  }
  const hasUpper = /[A-Z]/.test(pwd)
  const hasLower = /[a-z]/.test(pwd)
  const hasDigit = /[0-9]/.test(pwd)
  if (!hasUpper || !hasLower || !hasDigit) {
    return { valid: false, error: 'Password must contain a mix of uppercase letters, lowercase letters, and numbers.' }
  }
  return { valid: true }
}

import { Suspense, useCallback, useEffect, useMemo, useRef, useState } from 'react'
import { lazyWithRetry as lazy } from '../lib/lazyRetry'
import data from '../lib/clientWorkbook.json'
import c2cData from '../lib/clientWorkbook_c2c.json'
import { api, invalidateProjectListCache, Member, mergeProjectLocks, Org, OrgNotificationItem, Project, Session, Template } from '../lib/api'
import { DEFAULT_NAMED_CONSTANTS, Overrides, SheetData, Workbook } from '../lib/engine'
import { inr, timeAgo, formatOrgDisplayName } from '../lib/format'
import { cleanOverrides, extractTemplateDefaults, extractTemplateFormulaOverrides, extractC2CTemplateDefaults, extractC2CTemplateFormulaOverrides, summarize, filterCutToCutOverrides, filterCutToCutTemplateDefaults } from '../lib/model'
import { buildOfficialQtnNo, buildRevisionSummary, formatInitialProjectName, formatPdfDate, getFiscalYear, parseRevision, type ValueChange } from '../lib/revision'
import { detectMultiSystemChanges } from '../lib/auditDiff'
import { cleanCopiedText, fuzzyTextMatch } from '../lib/cleanText'
import {
  getSavedClients,
  fetchClientsFromSupabase,
  isQuotationSharedWithUser,
  mergeClientSharedWith,
  resolveProjectClientName,
  SavedClient,
} from '../lib/clientDirectory'
import { getMergedCadDrawings, SavedCadSnapshot, subscribeCadLocalChanges } from '../lib/cadStorage'
import { canStaffSeeOrder, isSpecialDiscountProject } from '../lib/orderWorkflow'
import {
  getRecentProjectsForUser,
  getReminderCreator,
  isReminderOwnedByUser,
  recordUserRecentProject,
} from '../lib/userRecent'
import { Navigation, NavTab } from './Navigation'
import { saveScrollPosition, restoreScrollPosition } from '../lib/viewState'
import { setActiveSyncOrgId, startOrgSync, useOrgSync } from '../lib/orgSync'
import { Dashboard } from './pages/Dashboard'
import { CadDrawingsPage } from './pages/CadDrawingsPage'
import { CadLayoutPage } from './pages/CadLayoutPage'
const ActivityPage = lazy(() => import('./pages/ActivityPage').then((m) => ({ default: m.ActivityPage })))
const ApprovalsPage = lazy(() => import('./pages/ApprovalsPage').then((m) => ({ default: m.ApprovalsPage })))
const CalculationDetails = lazy(() => import('./pages/CalculationDetails').then((m) => ({ default: m.CalculationDetails })))
const CalculatorPage = lazy(() => import('./pages/CalculatorPage').then((m) => ({ default: m.CalculatorPage })))
const CalendarPage = lazy(() => import('./pages/CalendarPage').then((m) => ({ default: m.CalendarPage })))
const MembersPage = lazy(() => import('./pages/MembersPage').then((m) => ({ default: m.MembersPage })))
const OrganisationSettings = lazy(() => import('./pages/OrganisationSettings').then((m) => ({ default: m.OrganisationSettings })))
const ProjectsPage = lazy(() => import('./pages/ProjectsPage').then((m) => ({ default: m.ProjectsPage })))
const ClientsPage = lazy(() => import('./pages/ClientsPage').then((m) => ({ default: m.ClientsPage })))
const ClientRelationsPage = lazy(() => import('./pages/ClientRelationsPage').then((m) => ({ default: m.ClientRelationsPage })))
const BusinessProfilePage = lazy(() => import('./pages/BusinessProfilePage').then((m) => ({ default: m.BusinessProfilePage })))
const StaffPerformancePage = lazy(() => import('./pages/StaffPerformancePage').then((m) => ({ default: m.StaffPerformancePage })))
const OrderProfitAnalyticsPage = lazy(() => import('./pages/OrderProfitAnalyticsPage').then((m) => ({ default: m.OrderProfitAnalyticsPage })))
const OrderPipelinePage = lazy(() => import('./pages/OrderPipelinePage').then((m) => ({ default: m.OrderPipelinePage })))
import { Logo } from './Screens'
import { Icon, Spinner, useCopy, useSavePulse, useUI } from './ui'
import { NotificationsModal } from './ui/NotificationsModal'
import {
  filterNotificationsForRole,
  filterVisibleNotifications,
  getLocalNotifState,
  isNotificationUnread,
  mergeNotifState,
  saveLocalNotifState,
} from '../lib/notifications'

// Single base workbook definition loaded into engine
const baseWb = new Workbook(data as unknown as { sheets: SheetData[] }, DEFAULT_NAMED_CONSTANTS)
const c2cWb = new Workbook(c2cData as unknown as { sheets: SheetData[] }, DEFAULT_NAMED_CONSTANTS)

interface Props {
  session: Session
  org: Org
  orgs: Org[]
  onSwitchOrg: (o: Org) => void
  onAddOrg: () => void
  onOrgsChanged: () => void
  onLogout: () => void
  onSessionChange?: (s: Session) => void
}

export function Workspace({ session, org, orgs, onSwitchOrg, onAddOrg, onOrgsChanged, onLogout, onSessionChange }: Props) {
  const { toast, confirm } = useUI()
  const copy = useCopy()
  const isAdminOrOwner = org.role === 'owner' || org.role === 'admin'
  const isOffice = org.role === 'office'
  const isFloorOperator = org.role === 'viewer' || org.role === 'floor_operator'
  const isRestrictedPortalRole = isOffice || isFloorOperator
  const canAccessOrderPipeline = isAdminOrOwner || isRestrictedPortalRole || org.role === 'member'
  const mainRef = useRef<HTMLElement>(null)
  const [justSaved, triggerSavePulse] = useSavePulse()

  const [tab, setTab] = useState<NavTab>(() => (org.role === 'office' || org.role === 'viewer' || org.role === 'floor_operator' ? 'order_pipeline' : 'dashboard'))
  const [calculatorDirty, setCalculatorDirty] = useState(false)
  const hydratedProjectIdRef = useRef<string | null>(null)
  const [hasUnsavedChanges, setHasUnsavedChanges] = useState(false)
  const calculatorSaveRef = useRef<(() => Promise<boolean>) | null>(null)
  const [cadDirty, setCadDirty] = useState(false)
  const [cadUnsavedDiffs, setCadUnsavedDiffs] = useState<ValueChange[]>([])
  const cadSaveRef = useRef<(() => Promise<boolean>) | null>(null)
  const cadDiscardRef = useRef<(() => void) | null>(null)
  const [remoteCadDrawings, setRemoteCadDrawings] = useState<SavedCadSnapshot[]>([])
  const [showWorkspaceUnsavedModal, setShowWorkspaceUnsavedModal] = useState(false)
  const [pendingTab, setPendingTab] = useState<NavTab | null>(null)
  const [worksheetsLoaded, setWorksheetsLoaded] = useState(false)

  // Dynamically load full 15 worksheets into baseWb & c2cWb shortly after initial render
  // so Edge Function + formula JSON parsing doesn't delay initial Dashboard paint.
  useEffect(() => {
    if (!isAdminOrOwner) return
    let active = true
    const timer = setTimeout(() => {
      if (!active) return
      api.getFullWorksheets(session.token, org.id)
        .then((res) => {
          if (!active) return
          if (res.actual_workbook?.sheets) {
            baseWb.loadSheets(res.actual_workbook.sheets, res.named_constants)
          }
          if (res.c2c_workbook?.sheets) {
            c2cWb.loadSheets(res.c2c_workbook.sheets, res.named_constants)
          }
          setWorksheetsLoaded(true)
        })
        .catch((err) => {
          console.warn('Could not load dynamic worksheets for workspace:', err)
        })
    }, 120)
    return () => {
      active = false
      clearTimeout(timer)
    }
  }, [session.token, org.id, isAdminOrOwner])

  const activeLockProjectIdRef = useRef<string | null>(null)
  const lastLocalProjectSaveAtRef = useRef<number>(0)
  const [openLockBlockModal, setOpenLockBlockModal] = useState<{
    projectName: string
    lockedBy: string
  } | null>(null)
  const [cadLaunchTarget, setCadLaunchTarget] = useState<{
    projectId?: string
    cadId?: string
    isBlank?: boolean
    seq: number
  } | null>(null)
  const [cadRefreshSeq, setCadRefreshSeq] = useState(0)
  const [currentCadName, setCurrentCadName] = useState<string | null>(null)

  const [justCreatedProjectId, setJustCreatedProjectId] = useState<string | null>(() => {
    try {
      return sessionStorage.getItem('apollo_just_created_proj_id') || null
    } catch {
      return null
    }
  })

  // State for rescheduling/extending reminders with custom date & time
  const [reschedulingProjectId, setReschedulingProjectId] = useState<string | null>(null)
  const [rescheduleDateTimeInput, setRescheduleDateTimeInput] = useState<string>('')
  const [rescheduleNoteInput, setRescheduleNoteInput] = useState<string>('')

  const formatDateTimeForInput = (d: Date): string => {
    const pad = (n: number) => String(n).padStart(2, '0')
    return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}T${pad(d.getHours())}:${pad(d.getMinutes())}`
  }

  const ADMIN_ONLY_TABS: NavTab[] = ['details', 'approvals', 'settings', 'members', 'activity', 'business', 'staff_analytics', 'order_analytics', 'cad_drawings', 'cad_studio']

  useEffect(() => {
    if (isRestrictedPortalRole) {
      if (tab !== 'order_pipeline') setTab('order_pipeline')
      return
    }
    if (!isAdminOrOwner && ADMIN_ONLY_TABS.includes(tab)) {
      setTab('dashboard')
    }
    setSidebarCollapsedDesktop(tab === 'cad_studio')
  }, [isAdminOrOwner, isRestrictedPortalRole, tab])

  const loadRemoteCadDrawings = useCallback(() => {
    if (!isAdminOrOwner || !session?.token || !org?.id) return
    api.cadDrawingList(session.token, org.id, true)
      .then((rows) => {
        if (Array.isArray(rows) && rows.length > 0) {
          setRemoteCadDrawings(rows as SavedCadSnapshot[])
          setCadRefreshSeq((v) => v + 1)
        }
      })
      .catch(() => {})
  }, [isAdminOrOwner, session?.token, org?.id])

  useEffect(() => {
    loadRemoteCadDrawings()
  }, [loadRemoteCadDrawings])

  useEffect(() => {
    return subscribeCadLocalChanges(org.id, () => setCadRefreshSeq((v) => v + 1))
  }, [org.id])

  const handleTabSwitch = useCallback((newTab: NavTab) => {
    if (isRestrictedPortalRole && newTab !== 'order_pipeline') {
      toast(isFloorOperator ? 'Production accounts can only access Manufacturing Production.' : 'Office accounts can only access Order Pipeline.', 'err')
      return
    }
    if (!isAdminOrOwner && !(canAccessOrderPipeline && newTab === 'order_pipeline') && (ADMIN_ONLY_TABS.includes(newTab) || newTab === 'order_analytics')) {
      toast('Owner / Admin access required for this page.', 'err')
      return
    }
    if (tab === 'calculator' && calculatorDirty && newTab !== 'calculator') {
      toast('Please save your changes first', 'err')
      setPendingTab(newTab)
      setShowWorkspaceUnsavedModal(true)
      return
    }
    if (tab === 'details' && hasUnsavedChanges && newTab !== 'details') {
      toast('Please save your Calculation Details changes first', 'err')
      setPendingTab(newTab)
      setShowWorkspaceUnsavedModal(true)
      return
    }
    if (tab === 'cad_studio' && cadDirty && newTab !== 'cad_studio') {
      toast('Please save your CAD drawing changes first', 'err')
      setPendingTab(newTab)
      setShowWorkspaceUnsavedModal(true)
      return
    }
    if (newTab !== 'calculator' && newTab !== 'details') {
      setJustCreatedProjectId(null)
      try {
        sessionStorage.removeItem('apollo_just_created_proj_id')
      } catch {}
    }
    saveScrollPosition(`workspace_tab:${tab}`, mainRef.current)
    setTab(newTab)
    setNavOpen(false)
  }, [isAdminOrOwner, isRestrictedPortalRole, isFloorOperator, tab, calculatorDirty, hasUnsavedChanges, cadDirty, toast])

  useEffect(() => {
    restoreScrollPosition(`workspace_tab:${tab}`, mainRef.current)
  }, [tab])

  const [projects, setProjects] = useState<Project[]>([])
  const [notifications, setNotifications] = useState<OrgNotificationItem[]>([])
  const [notifSeenAt, setNotifSeenAt] = useState<string | null>(null)
  const [notifClearedBefore, setNotifClearedBefore] = useState<string | null>(null)
  const [notifDismissedIds, setNotifDismissedIds] = useState<Set<string>>(() => new Set())
  const [notifDeletedIds, setNotifDeletedIds] = useState<Set<string>>(() => new Set())
  const [notifFocusProjectId, setNotifFocusProjectId] = useState<string | null>(null)
  const [notifLoading, setNotifLoading] = useState(false)
  const [showNotificationsModal, setShowNotificationsModal] = useState(false)
  const [dueReminders, setDueReminders] = useState<Project[]>([])
  const [showDueReminderModal, setShowDueReminderModal] = useState(false)
  const [reminderModalTab, setReminderModalTab] = useState<'mine' | 'team'>('mine')
  const hasCheckedDueRemindersRef = useRef(false)

  // All org reminders visible in Team Reminders / Calendar
  const activeRemindersList = useMemo(() => {
    return projects.filter((p) => p.summary?.reminder && !p.summary.reminder.dismissed)
  }, [projects])

  // Only reminders set by the signed-in user (popups & personal bell count)
  const myActiveRemindersList = useMemo(() => {
    return activeRemindersList.filter((p) => isReminderOwnedByUser(p, session.username, session.user_id))
  }, [activeRemindersList, session.username, session.user_id])

  const teamOtherRemindersList = useMemo(() => {
    return activeRemindersList.filter((p) => !isReminderOwnedByUser(p, session.username, session.user_id))
  }, [activeRemindersList, session.username, session.user_id])

  const unreadNotificationsCount = useMemo(() => {
    const nowMs = Date.now()
    return notifications.filter((it) => isNotificationUnread(it, notifSeenAt, notifDismissedIds, nowMs)).length
  }, [notifications, notifSeenAt, notifDismissedIds])

  const loadNotifications = useCallback(async (showSpinner = false) => {
    if (!session?.token || !org?.id) return
    if (showSpinner) setNotifLoading(true)
    try {
      const res = await api.notificationsList(session.token, org.id, 50)
      const localState = getLocalNotifState(org.id, session.user_id || session.username)
      const merged = mergeNotifState(
        res?.seen_at,
        res?.dismissed_ids,
        localState,
        res?.cleared_before,
        res?.deleted_ids,
      )
      setNotifSeenAt(merged.seenAt)
      setNotifClearedBefore(merged.clearedBefore)
      setNotifDismissedIds(merged.dismissedIds)
      setNotifDeletedIds(merged.deletedIds)
      const rawItems = Array.isArray(res?.items) ? res.items : []
      const officeCheckedItems = isOffice
        ? rawItems.filter(
            (it) =>
              String(it.project_status || '').toLowerCase() !== 'completed' &&
              String(it.details?.status || '').toLowerCase() !== 'completed',
          )
        : rawItems
      const roleFilteredItems = filterNotificationsForRole(officeCheckedItems, org.role)
      setNotifications(filterVisibleNotifications(roleFilteredItems, merged.clearedBefore, merged.deletedIds))
    } catch {
      /* ignore transient notification fetch failure */
    } finally {
      if (showSpinner) setNotifLoading(false)
    }
  }, [session?.token, session?.user_id, session?.username, org?.id, org?.role, isOffice])

  const handleMarkAllNotificationsRead = async () => {
    const nowIso = new Date().toISOString()
    const emptySet = new Set<string>()
    setNotifSeenAt(nowIso)
    setNotifDismissedIds(emptySet)
    saveLocalNotifState(org.id, session.user_id || session.username, {
      seenAt: nowIso,
      clearedBefore: notifClearedBefore,
      dismissedIds: [],
      deletedIds: Array.from(notifDeletedIds),
    })
    try {
      const res = await api.notificationsMarkRead(session.token, org.id, 'all')
      if (res?.seen_at) {
        setNotifSeenAt(res.seen_at)
        saveLocalNotifState(org.id, session.user_id || session.username, {
          seenAt: res.seen_at,
          clearedBefore: res.cleared_before ?? notifClearedBefore,
          dismissedIds: Array.isArray(res.dismissed_ids) ? res.dismissed_ids : [],
          deletedIds: Array.isArray(res.deleted_ids) ? res.deleted_ids : Array.from(notifDeletedIds),
        })
      }
    } catch {}
  }

  const handleMarkOneNotificationRead = async (notifId: string) => {
    if (!notifId) return
    const nextSet = new Set(notifDismissedIds)
    nextSet.add(notifId)
    setNotifDismissedIds(nextSet)
    saveLocalNotifState(org.id, session.user_id || session.username, {
      seenAt: notifSeenAt,
      clearedBefore: notifClearedBefore,
      dismissedIds: Array.from(nextSet),
      deletedIds: Array.from(notifDeletedIds),
    })
    try {
      await api.notificationsMarkRead(session.token, org.id, 'one', notifId)
    } catch {}
  }

  const handleDeleteOneNotification = async (notifId: string) => {
    if (!notifId) return
    const nextDel = new Set(notifDeletedIds)
    nextDel.add(notifId)
    setNotifDeletedIds(nextDel)
    setNotifications((prev) => prev.filter((it) => it.id !== notifId))
    saveLocalNotifState(org.id, session.user_id || session.username, {
      seenAt: notifSeenAt,
      clearedBefore: notifClearedBefore,
      dismissedIds: Array.from(notifDismissedIds),
      deletedIds: Array.from(nextDel),
    })
    try {
      await api.notificationsMarkRead(session.token, org.id, 'delete_one', notifId)
    } catch {}
  }

  const handleDeleteAllNotifications = async () => {
    const nowIso = new Date().toISOString()
    setNotifSeenAt(nowIso)
    setNotifClearedBefore(nowIso)
    setNotifDismissedIds(new Set())
    setNotifDeletedIds(new Set())
    setNotifications([])
    saveLocalNotifState(org.id, session.user_id || session.username, {
      seenAt: nowIso,
      clearedBefore: nowIso,
      dismissedIds: [],
      deletedIds: [],
    })
    try {
      const res = await api.notificationsMarkRead(session.token, org.id, 'delete_all')
      if (res?.cleared_before) {
        setNotifClearedBefore(res.cleared_before)
        setNotifSeenAt(res.seen_at || res.cleared_before)
        saveLocalNotifState(org.id, session.user_id || session.username, {
          seenAt: res.seen_at || res.cleared_before,
          clearedBefore: res.cleared_before,
          dismissedIds: [],
          deletedIds: [],
        })
      }
      toast('All notifications deleted')
    } catch {}
  }

  const handleSelectNotification = (item: OrgNotificationItem) => {
    void handleMarkOneNotificationRead(item.id)
    setShowNotificationsModal(false)
    if (!item.project_id || item.action === 'project_deleted') return
    const st = String(item.project_status || '').toLowerCase()
    if (isOffice && st === 'completed') return
    const isOrderEvent =
      isRestrictedPortalRole ||
      item.details?.log_kind === 'order_pipeline' ||
      ['pending_order', 'manufacturing', 'ready', 'on_hold', 'cancelled', 'dispatched', 'completed', 'won'].includes(st)

    if (isOrderEvent) {
      setTab('order_pipeline')
      setTimeout(() => {
        window.dispatchEvent(
          new CustomEvent('apollo:focus-order', {
            detail: {
              projectId: item.project_id,
              orderNo: item.order_no || item.details?.order_no || '',
              qtnNo: isFloorOperator ? '' : item.qtn_no || item.project_name || '',
              projectStatus: item.project_status || '',
            },
          }),
        )
      }, 60)
      return
    }
    void handleOpenProject(item.project_id)
  }

  const dueRemindersCount = useMemo(() => {

    const endOfToday = new Date()
    endOfToday.setHours(23, 59, 59, 999)
    return myActiveRemindersList.filter((p) => {
      const remTime = new Date(p.summary.reminder.date).getTime()
      return !isNaN(remTime) && remTime <= endOfToday.getTime()
    }).length
  }, [myActiveRemindersList])
  const [currentProject, setCurrentProject] = useState<Project | null>(null)
  const currentProjectNotifs = useMemo(() => {
    if (!currentProject?.id) return []
    const pid = currentProject.id.trim().toLowerCase()
    return notifications.filter((it) => String(it.project_id || '').trim().toLowerCase() === pid)
  }, [notifications, currentProject?.id])
  const currentProjectUnreadCount = useMemo(() => {
    const nowMs = Date.now()
    return currentProjectNotifs.filter((it) => isNotificationUnread(it, notifSeenAt, notifDismissedIds, nowMs)).length
  }, [currentProjectNotifs, notifSeenAt, notifDismissedIds])
  const [loading, setLoading] = useState(true)
  const [navOpen, setNavOpen] = useState(false)
  const [sidebarCollapsedDesktop, setSidebarCollapsedDesktop] = useState(false)
  const [orgMenu, setOrgMenu] = useState(false)
  const [members, setMembers] = useState<Member[] | null>(null)

  // Profile Modal state
  const [showProfileModal, setShowProfileModal] = useState(Boolean(session.must_change_password))
  const [profileUsername, setProfileUsername] = useState(session.username)
  const [profileEmail, setProfileEmail] = useState(session.email || '')
  const [currentPassword, setCurrentPassword] = useState('')
  const [newPassword, setNewPassword] = useState('')
  const [confirmPassword, setConfirmPassword] = useState('')
  const [updatingProfile, setUpdatingProfile] = useState(false)

  // Create Project Modal state
  const [showCreateModal, setShowCreateModal] = useState(false)
  const [newProjectName, setNewProjectName] = useState('QTN NO ')
  const [availableTemplates, setAvailableTemplates] = useState<Template[]>([])
  const [selectedTemplateId, setSelectedTemplateId] = useState<string>('')
  const [selectedClientForNewProj, setSelectedClientForNewProj] = useState<string>('')
  const [selectedClientObjForNewProj, setSelectedClientObjForNewProj] = useState<SavedClient | null>(null)
  const [clientSearchTermForNewProj, setClientSearchTermForNewProj] = useState<string>('')
  const [clientDropdownOpen, setClientDropdownOpen] = useState(false)
  const [showAllClients, setShowAllClients] = useState(false)
  const [highlightedClientIndex, setHighlightedClientIndex] = useState(-1)
  const clientDropdownListRef = useRef<HTMLDivElement>(null)
  const [creating, setCreating] = useState(false)
  const [savedClients, setSavedClients] = useState<SavedClient[]>(() => getSavedClients(org.id))

  // Fetch latest clients from Supabase cloud immediately on mount & org switch
  // Ensure current user email is always loaded from server
  useEffect(() => {
    if (session?.token && !session.email) {
      api.me(session.token).then((me) => {
        if (me?.email) {
          session.email = me.email
          setProfileEmail(me.email)
        }
      }).catch(() => {})
    }
  }, [session?.token])

  useEffect(() => {
    if (isRestrictedPortalRole) return
    let active = true
    setSavedClients(getSavedClients(org.id))
    fetchClientsFromSupabase(session.token, org.id)
      .then((loaded) => {
        if (active && Array.isArray(loaded)) {
          setSavedClients(loaded)
        }
      })
      .catch(() => {})

    const handleClientsUpdated = (e: any) => {
      if (active) {
        setSavedClients(e?.detail?.clients || getSavedClients(org.id))
      }
    }

    if (typeof window !== 'undefined') {
      window.addEventListener('examcalc:clients-updated', handleClientsUpdated)
    }

    return () => {
      active = false
      if (typeof window !== 'undefined') {
        window.removeEventListener('examcalc:clients-updated', handleClientsUpdated)
      }
    }
  }, [org.id, session.token])

  // Also verify clients are fetched when create modal opens
  useEffect(() => {
    if (showCreateModal) {
      const current = getSavedClients(org.id)
      setSavedClients(current)
      if (current.length === 0) {
        fetchClientsFromSupabase(session.token, org.id)
          .then((loaded) => {
            if (Array.isArray(loaded)) setSavedClients(loaded)
          })
          .catch(() => {})
      }
    }
  }, [showCreateModal, org.id, session.token])

  const currentProjectClientName = useMemo(
    () => resolveProjectClientName(currentProject, org.id, savedClients),
    [currentProject, org.id, savedClients],
  )

  const filteredClientsForNewProj = useMemo(() => {
    if (showAllClients) return savedClients || []
    const q = cleanCopiedText(clientSearchTermForNewProj)
    if (!q) return savedClients || []
    return (savedClients || []).filter(
      (c) =>
        fuzzyTextMatch(c.name, q) ||
        (c.gst && fuzzyTextMatch(c.gst, q)) ||
        (c.kind_att && fuzzyTextMatch(c.kind_att, q)) ||
        (c.contact && fuzzyTextMatch(c.contact, q)) ||
        (c.address && fuzzyTextMatch(c.address, q))
    )
  }, [savedClients, clientSearchTermForNewProj, showAllClients])

  // Protect restricted tabs from non-admins
  useEffect(() => {
    if (isRestrictedPortalRole) {
      if (tab !== 'order_pipeline') setTab('order_pipeline')
      return
    }
    if (!isAdminOrOwner && ['details', 'settings', 'members', 'activity', 'approvals', 'business', 'staff_analytics', 'order_analytics', 'cad_studio'].includes(tab)) {
      setTab('dashboard')
    }
  }, [isAdminOrOwner, isRestrictedPortalRole, tab])

  const openCreateModal = async () => {
    if (isRestrictedPortalRole) return
    setShowCreateModal(true)
    setNewProjectName('QTN NO ')
    setSelectedTemplateId('')
    setSelectedClientForNewProj('')
    setSelectedClientObjForNewProj(null)
    setClientSearchTermForNewProj('')
    setClientDropdownOpen(false)
    setShowAllClients(false)
    setHighlightedClientIndex(-1)
    try {
      const list = await api.templateList(session.token, org.id)
      setAvailableTemplates(list)
    } catch {
      setAvailableTemplates([])
    }
  }

  // Load all projects for current organisation
  const loadProjects = useCallback(async (selectId?: string, opts?: { silent?: boolean }) => {
    const isSilent = Boolean(opts?.silent)
    try {
      if (!isSilent) setLoading(true)
      const res = await api.projectList(session.token, org.id, true)
      const rawList = Array.isArray(res) ? res : []
      const list = isAdminOrOwner ? rawList : rawList.filter((p) => !isSpecialDiscountProject(p))
      setProjects(list)

      // Alert pop-up on software launch ONLY for due reminders owned by this user
      if (!isRestrictedPortalRole && !hasCheckedDueRemindersRef.current) {
        hasCheckedDueRemindersRef.current = true
        const endOfToday = new Date()
        endOfToday.setHours(23, 59, 59, 999)
        const due = list.filter((p) => {
          if (!isReminderOwnedByUser(p, session.username, session.user_id)) return false
          const rem = p.summary?.reminder
          const remTime = new Date(rem.date).getTime()
          return !isNaN(remTime) && remTime <= endOfToday.getTime()
        })
        if (due.length > 0) {
          setDueReminders(due)
          setReminderModalTab('mine')
          setShowDueReminderModal(true)
        }
      }

      if (selectId && !isRestrictedPortalRole) {
        const found = list.find((p) => p.id === selectId)
        if (found) setCurrentProject(found)
      } else if (!currentProject && !isRestrictedPortalRole) {
        const userProjects = !isAdminOrOwner
          ? list.filter((p) => {
              const shared = (p.summary?.shared_with || (p as any).shared_with) as string[] | undefined
              const isShared = isQuotationSharedWithUser(shared, session.username, session.user_id)
              const isMine = p.created_by === session.user_id || p.created_by === session.username
              if (isMine) return true
              if (isShared) return p.status?.toLowerCase() !== 'approved'
              return false
            })
          : list
        if (userProjects.length > 0) {
          const orderedRecent = getRecentProjectsForUser(userProjects, org.id, session.username, session.user_id)
          const active = orderedRecent.find((p) => !p.is_archived && (!p.active_lock || p.active_lock.is_mine)) || orderedRecent.find((p) => !p.is_archived) || orderedRecent[0]
          setCurrentProject(active)
        }
      } else if (isSilent && currentProject?.id) {
        const latestRow = list.find((p) => p.id === currentProject.id)
        if (
          latestRow &&
          latestRow.updated_at &&
          currentProject.updated_at &&
          latestRow.updated_at !== currentProject.updated_at &&
          !calculatorDirty &&
          !hasUnsavedChanges
        ) {
          api.projectGet(session.token, currentProject.id)
            .then((fresh) => {
              if (!fresh) return
              try {
                const cloned = JSON.parse(JSON.stringify(fresh))
                lastSavedProjectSnapshotRef.current = cloned
                setSavedProjectBaseline(cloned)
              } catch {
                lastSavedProjectSnapshotRef.current = fresh
                setSavedProjectBaseline(fresh)
              }
              setCurrentProject(fresh)
            })
            .catch(() => {})
        }
      }
    } catch (e) {
      if (!isSilent) toast((e as Error).message, 'err')
    } finally {
      if (!isSilent) setLoading(false)
    }
  }, [session.token, session.user_id, session.username, org.id, currentProject, tab, isAdminOrOwner, isRestrictedPortalRole, calculatorDirty, hasUnsavedChanges, toast])

  useEffect(() => {
    setActiveSyncOrgId(org.id)
    loadProjects()
    void loadNotifications()
  }, [org.id])

  // Refresh notifications when user returns to browser tab
  useEffect(() => {
    const onVis = () => {
      if (document.visibilityState === 'visible') {
        void loadNotifications()
      }
    }
    document.addEventListener('visibilitychange', onVis)
    return () => document.removeEventListener('visibilitychange', onVis)
  }, [loadNotifications])

  // Real-time multi-user sync (Supabase Broadcast + cursor check + focus/visibility)
  useEffect(() => {
    if (!session?.token || !org?.id) return
    return startOrgSync(session.token, org.id)
  }, [session.token, org.id])

  useOrgSync(
    org.id,
    ['projects', 'locks', 'clients', 'cad_drawings', 'templates', 'members', 'org', 'business', 'activity'],
    (changed, meta) => {
      const s = new Set(changed)
      if (s.has('cad_drawings')) {
        loadRemoteCadDrawings()
        setCadRefreshSeq((v) => v + 1)
      }
      if (s.has('projects') || s.has('clients')) {
        const justSavedLocally = !meta?.isRemote && Date.now() - lastLocalProjectSaveAtRef.current < 1500
        if (!justSavedLocally) {
          void loadProjects(undefined, { silent: true })
        }
      } else if (s.has('locks')) {
        void api.orgActiveLocks(session.token, org.id)
          .then((locks) => setProjects((prev) => mergeProjectLocks(prev, locks)))
          .catch(() => {})
      }
      if (s.has('activity') || s.has('projects')) {
        void loadNotifications()
      }
      if (s.has('clients')) {
        void fetchClientsFromSupabase(session.token, org.id).catch(() => {})
      }
      if (s.has('templates') || s.has('org')) {
        void api.templateList(session.token, org.id).then(setAvailableTemplates).catch(() => {})
        onOrgsChanged()
      }
      if (s.has('members')) {
        void api.orgMembers(session.token, org.id).then(setMembers).catch(() => {})
      }
    },
  )

  // Maintain exclusive quotation open lock while user is actively in Calculator or Calculation Details
  useEffect(() => {
    if (!session?.token || !org?.id || isRestrictedPortalRole) return
    const isEditorTab = tab === 'calculator' || tab === 'details'
    const targetId = currentProject?.id || null

    if (!isEditorTab || !targetId) {
      if (activeLockProjectIdRef.current && !calculatorDirty && !hasUnsavedChanges) {
        const toRelease = activeLockProjectIdRef.current
        activeLockProjectIdRef.current = null
        void api.projectReleaseLock(session.token, toRelease)
      }
      return
    }

    let cancelled = false
    const acquireOrVerify = async () => {
      try {
        if (activeLockProjectIdRef.current && activeLockProjectIdRef.current !== targetId) {
          const prevId = activeLockProjectIdRef.current
          activeLockProjectIdRef.current = null
          void api.projectReleaseLock(session.token, prevId)
        }
        const res = await api.projectAcquireLock(session.token, targetId)
        if (cancelled) return
        if (!res.acquired) {
          activeLockProjectIdRef.current = null
          const blocker = res.locked_by_username || 'another user'
          const qName = currentProject?.name || 'This quotation'
          setOpenLockBlockModal({ projectName: qName, lockedBy: blocker })
          setCurrentProject(null)
          setTab('projects')
          void loadProjects(undefined, { silent: true })
          return
        }
        activeLockProjectIdRef.current = targetId
      } catch {
        /* ignore transient network errors on heartbeat */
      }
    }

    void acquireOrVerify()
    const heartbeatTimer = setInterval(() => {
      if (cancelled || !activeLockProjectIdRef.current) return
      api
        .projectHeartbeatLock(session.token, activeLockProjectIdRef.current)
        .then((res) => {
          if (cancelled) return
          if (!res.acquired) {
            const blocker = res.locked_by_username || 'another user'
            const qName = currentProject?.name || 'This quotation'
            activeLockProjectIdRef.current = null
            setCalculatorDirty(false)
            setHasUnsavedChanges(false)
            setCurrentProject(null)
            setTab('projects')
            setOpenLockBlockModal({ projectName: qName, lockedBy: blocker })
          }
        })
        .catch(() => {})
    }, 25_000)

    const onBeforeUnload = () => {
      if (activeLockProjectIdRef.current) {
        api.projectReleaseLockKeepalive(session.token, activeLockProjectIdRef.current)
      }
    }
    const onVisChange = () => {
      if (document.visibilityState === 'visible' && activeLockProjectIdRef.current) {
        void api.projectHeartbeatLock(session.token, activeLockProjectIdRef.current).catch(() => {})
      }
    }
    window.addEventListener('pagehide', onBeforeUnload)
    window.addEventListener('beforeunload', onBeforeUnload)
    document.addEventListener('visibilitychange', onVisChange)

    return () => {
      cancelled = true
      clearInterval(heartbeatTimer)
      window.removeEventListener('pagehide', onBeforeUnload)
      window.removeEventListener('beforeunload', onBeforeUnload)
      document.removeEventListener('visibilitychange', onVisChange)
    }
  }, [tab, currentProject?.id, currentProject?.name, session.token, org.id, isRestrictedPortalRole, calculatorDirty, hasUnsavedChanges])

  // Release any held quotation lock when Workspace unmounts (org switch / logout)
  useEffect(() => {
    return () => {
      if (activeLockProjectIdRef.current && session?.token) {
        api.projectReleaseLockKeepalive(session.token, activeLockProjectIdRef.current)
        activeLockProjectIdRef.current = null
      }
    }
  }, [session?.token])

  const hasFullProjectPayload = (p?: Project | null): boolean =>
    Boolean(
      p &&
      (p.template_snapshot?.definition ||
        Array.isArray((p as any).revisions) ||
        (p as any).__hydratedFull),
    )

  // Lazy-hydrate full project payload (formula_overrides, PDF specs, template_snapshot)
  // only when entering Calculator or Calculation Details, keeping lightweight project_list fast.
  // Works identically for both Owner/Admin (definition present) and Staff (revisions / __hydratedFull present).
  useEffect(() => {
    if (tab !== 'calculator' && tab !== 'details') return
    if (!currentProject?.id || !session?.token) return
    if (hasFullProjectPayload(currentProject)) return
    if (hydratedProjectIdRef.current === currentProject.id) return
    hydratedProjectIdRef.current = currentProject.id
    let cancelled = false
    api
      .projectGet(session.token, currentProject.id)
      .then((full) => {
        if (cancelled || !full) return
        if (full.template_snapshot?.definition) {
          const defs = extractTemplateDefaults(full.template_snapshot.definition)
          const tplFormulas = extractTemplateFormulaOverrides(full.template_snapshot.definition)
          const c2cDefs = extractC2CTemplateDefaults(full.template_snapshot.definition)
          const c2cTplFormulas = extractC2CTemplateFormulaOverrides(full.template_snapshot.definition)
          baseWb.setTemplateDefaults(defs)
          baseWb.setFormulaOverrides({ ...tplFormulas, ...(full.formula_overrides || {}) })
          baseWb.setOverrides(full.inputs || {})
          c2cWb.setTemplateDefaults(filterCutToCutTemplateDefaults(defs, c2cDefs))
          c2cWb.setFormulaOverrides({
            ...tplFormulas,
            ...c2cTplFormulas,
            ...(full.formula_overrides || {}),
            ...(full.summary?.c2c_formula_overrides || {}),
          })
          c2cWb.setOverrides({
            ...filterCutToCutOverrides(full.inputs || {}, c2cDefs),
            ...(full.summary?.c2c_overrides || {}),
          })
        }
        try {
          const cloned = JSON.parse(JSON.stringify(full))
          lastSavedProjectSnapshotRef.current = cloned
          setSavedProjectBaseline(cloned)
        } catch {
          lastSavedProjectSnapshotRef.current = full
          setSavedProjectBaseline(full)
        }
        setHasUnsavedChanges(false)
        setCalculatorDirty(false)
        setCurrentProject(full)
      })
      .catch(() => {
        if (hydratedProjectIdRef.current === currentProject.id) {
          hydratedProjectIdRef.current = null
        }
      })
    return () => {
      cancelled = true
    }
  }, [tab, currentProject, session?.token])

  const loadMembers = async () => {
    setMembers(null)
    try {
      setMembers(await api.orgMembers(session.token, org.id))
    } catch {
      setMembers([])
    }
  }

  // Open an existing project and switch to calculator
  const handleOpenProject = async (projectId: string) => {
    if (isRestrictedPortalRole) return
    let acquiredLockHere = false
    try {
      const existingRow = projects.find((item) => item.id === projectId)
      const lockRes = await api.projectAcquireLock(session.token, projectId)
      if (!lockRes.acquired) {
        const blocker = lockRes.locked_by_username || existingRow?.active_lock?.username || 'another user'
        const qName = existingRow?.name || 'This quotation'
        setOpenLockBlockModal({ projectName: qName, lockedBy: blocker })
        toast(`"${qName}" is currently open by @${blocker}`, 'err')
        void loadProjects(undefined, { silent: true })
        return
      }
      acquiredLockHere = true
      if (activeLockProjectIdRef.current && activeLockProjectIdRef.current !== projectId) {
        const prevLock = activeLockProjectIdRef.current
        void api.projectReleaseLock(session.token, prevLock)
      }
      activeLockProjectIdRef.current = projectId

      let openAsEditableRevision = false
      try {
        openAsEditableRevision = sessionStorage.getItem('apollo_just_revised_proj_id') === projectId
        sessionStorage.removeItem('apollo_just_revised_proj_id')
      } catch {}
      if (openAsEditableRevision) {
        setJustCreatedProjectId(projectId)
        try {
          sessionStorage.setItem('apollo_just_created_proj_id', projectId)
        } catch {}
      } else {
        setJustCreatedProjectId(null)
        try {
          sessionStorage.removeItem('apollo_just_created_proj_id')
        } catch {}
      }
      const p = await api.projectGet(session.token, projectId)
      hydratedProjectIdRef.current = p.id
      if (p.template_snapshot?.definition) {
        const defs = extractTemplateDefaults(p.template_snapshot.definition)
        const tplFormulas = extractTemplateFormulaOverrides(p.template_snapshot.definition)
        const c2cDefs = extractC2CTemplateDefaults(p.template_snapshot.definition)
        const c2cTplFormulas = extractC2CTemplateFormulaOverrides(p.template_snapshot.definition)
        const mergedFormulas = { ...tplFormulas, ...(p.formula_overrides || {}) }
        baseWb.setTemplateDefaults(defs)
        baseWb.setFormulaOverrides(mergedFormulas)
        baseWb.setOverrides(p.inputs || {})
        c2cWb.setTemplateDefaults(filterCutToCutTemplateDefaults(defs, c2cDefs))
        c2cWb.setFormulaOverrides({ ...tplFormulas, ...c2cTplFormulas, ...(p.formula_overrides || {}), ...(p.summary?.c2c_formula_overrides || {}) })
        c2cWb.setOverrides({ ...filterCutToCutOverrides(p.inputs || {}, c2cDefs), ...(p.summary?.c2c_overrides || {}) })
      }
      recordUserRecentProject(org.id, session.user_id || session.username, p.id)
      setHasUnsavedChanges(false)
      setCalculatorDirty(false)
      try {
        const cloned = JSON.parse(JSON.stringify(p))
        lastSavedProjectSnapshotRef.current = cloned
        setSavedProjectBaseline(cloned)
      } catch {
        lastSavedProjectSnapshotRef.current = p
        setSavedProjectBaseline(p)
      }
      setCurrentProject(p)
      setTab('calculator')
      setNavOpen(false)
    } catch (e) {
      if (acquiredLockHere && activeLockProjectIdRef.current === projectId) {
        activeLockProjectIdRef.current = null
        void api.projectReleaseLock(session.token, projectId)
      }
      toast((e as Error).message, 'err')
    }
  }

  const handleRescheduleReminder = async (p: Project, targetDate: string | Date, customNote?: string) => {
    try {
      const dateObj = typeof targetDate === 'string' ? new Date(targetDate) : targetDate
      if (isNaN(dateObj.getTime())) {
        toast('Please enter a valid date and time', 'err')
        return
      }
      const creator = getReminderCreator(p)
      const updatedReminder = {
        ...(p.summary?.reminder || { note: 'Follow up' }),
        date: dateObj.toISOString(),
        note: customNote !== undefined ? customNote.trim() : (p.summary?.reminder?.note || 'Follow up with client'),
        dismissed: false,
        created_by: creator.username || session.username,
        created_by_id: creator.userId || session.user_id,
      }
      const updatedSummary = {
        ...p.summary,
        reminder: updatedReminder,
      }
      await api.projectUpdate(
        session.token,
        p.id,
        p.name,
        p.status,
        p.inputs,
        p.formula_overrides,
        p.total,
        updatedSummary,
        'Reschedule reminder',
      )
      const endOfToday = new Date()
      endOfToday.setHours(23, 59, 59, 999)
      if (dateObj.getTime() > endOfToday.getTime()) {
        setDueReminders((prev) => prev.filter((item) => item.id !== p.id))
      } else {
        setDueReminders((prev) => prev.map((item) => item.id === p.id ? { ...item, summary: updatedSummary } : item))
      }
      setProjects((prev) => prev.map((item) => item.id === p.id ? { ...item, summary: updatedSummary } : item))
      if (currentProject && currentProject.id === p.id) {
        setCurrentProject((prev) => prev ? { ...prev, summary: updatedSummary } : prev)
      }
      setReschedulingProjectId(null)
      const dateFormatted = dateObj.toLocaleDateString('en-IN', { month: 'short', day: 'numeric', year: 'numeric' })
      const timeFormatted = dateObj.toLocaleTimeString('en-IN', { hour: '2-digit', minute: '2-digit' })
      toast(`⏰ Reminder set for ${dateFormatted} at ${timeFormatted}`, 'ok')
    } catch (e: any) {
      toast(e.message, 'err')
    }
  }

  const handleSnoozeReminder = async (p: Project, days = 1) => {
    try {
      const nextDate = new Date()
      nextDate.setDate(nextDate.getDate() + days)
      await handleRescheduleReminder(p, nextDate, p.summary?.reminder?.note)
    } catch (e: any) {
      toast(e.message, 'err')
    }
  }

  const handleDismissReminder = async (p: Project) => {
    try {
      const creator = getReminderCreator(p)
      const updatedReminder = {
        ...(p.summary?.reminder || { note: 'Follow up', date: new Date().toISOString() }),
        dismissed: true,
        created_by: creator.username || session.username,
        created_by_id: creator.userId || session.user_id,
      }
      const updatedSummary = {
        ...p.summary,
        reminder: updatedReminder,
      }
      await api.projectUpdate(
        session.token,
        p.id,
        p.name,
        p.status,
        p.inputs,
        p.formula_overrides,
        p.total,
        updatedSummary,
        'Dismiss reminder',
      )
      setDueReminders((prev) => prev.filter((item) => item.id !== p.id))
      setProjects((prev) => prev.map((item) => item.id === p.id ? { ...item, summary: updatedSummary } : item))
      toast('Reminder dismissed', 'ok')
    } catch (e: any) {
      toast(e.message, 'err')
    }
  }

  // Create project flow
  const handleCreateProject = async () => {
    const raw = newProjectName.trim()
    if (!raw) return toast('Please enter a project name', 'err')
    const nm = formatInitialProjectName(raw)
    setCreating(true)
    try {
      let initialSummary: any = {}
      // Safe zero defaults for new quotation: Bay = 0, Model Qties = 0, Sets Qty = 0
      const initialOverrides: Record<string, any> = {
        'Total cal!A3': 0,
        'Total cal!G4': 0,
        'Total cal!G8': 0,
        'Total cal!G12': 0,
        'Total cal!G16': 0,
        'Total cal!G20': 0,
      }
      const cleanedSearchTerm = cleanCopiedText(clientSearchTermForNewProj)
      const freshSavedClients = getSavedClients(org.id)
      const clientPool = freshSavedClients.length > 0 ? freshSavedClients : savedClients
      const foundFromPool =
        (selectedClientForNewProj ? clientPool.find((c) => c.id === selectedClientForNewProj) : undefined) ||
        (cleanedSearchTerm ? clientPool.find((c) => fuzzyTextMatch(c.name, cleanedSearchTerm)) : undefined)
      const cl: SavedClient | undefined = foundFromPool
        ? {
            ...(selectedClientObjForNewProj && selectedClientObjForNewProj.id === foundFromPool.id ? selectedClientObjForNewProj : {}),
            ...foundFromPool,
            default_include_installation:
              foundFromPool.default_include_installation !== undefined
                ? foundFromPool.default_include_installation
                : selectedClientObjForNewProj && selectedClientObjForNewProj.id === foundFromPool.id
                ? selectedClientObjForNewProj.default_include_installation
                : undefined,
          }
        : (selectedClientObjForNewProj && (!selectedClientForNewProj || selectedClientObjForNewProj.id === selectedClientForNewProj)
          ? selectedClientObjForNewProj
          : undefined)
      if (cl) {
        const clientMargin = cl.profit_margin_pct !== undefined ? cl.profit_margin_pct : 25
        const includeInstDefault = cl.default_include_installation !== undefined ? Boolean(cl.default_include_installation) : true
        const inheritedSharedWith = mergeClientSharedWith(cl.shared_with)
        initialSummary = {
          client_id: cl.id,
          profit_pct: clientMargin,
          include_full_proposal: cl.include_full_proposal !== undefined ? Boolean(cl.include_full_proposal) : false,
          quotation_mode: cl.default_quotation_mode === 'unit_wise' ? 'unit_wise' : 'set_wise',
          include_installation: includeInstDefault,
          includeInstallation: includeInstDefault,
          ...(inheritedSharedWith.length > 0 ? { shared_with: inheritedSharedWith } : {}),
          client_info: {
            client_id: cl.id,
            buyer_name: cl.name,
            buyer_address: cl.address,
            buyer_gst: cl.gst || '',
            buyer_email: cl.email || '',
            kind_att: cl.kind_att || '',
            buyer_contact: cl.contact || '',
            contacts: (cl.contacts || []).map((cp) => ({ ...cp, visible: false })),
            extra_fields: cl.extra_fields || [],
          },
        }
        initialOverrides['__profit_pct'] = clientMargin
        initialOverrides['__include_installation'] = includeInstDefault ? 1 : 0
      } else if (cleanedSearchTerm) {
        initialSummary = {
          client_info: {
            buyer_name: cleanedSearchTerm,
          },
        }
      }
      if (!initialSummary.systems) {
        const defaultIncInst = initialSummary.include_installation !== undefined ? Boolean(initialSummary.include_installation) : true
        initialSummary.systems = [
          {
            id: '1',
            name: 'SYSTEM A',
            quantity: 0,
            unit: 'SET',
            overrides: { ...initialOverrides },
            formulaOverrides: {},
            includeInstallation: defaultIncInst,
            extraAmount: 0,
          },
        ]
      }
      const nowDate = new Date()
      initialSummary.fy = getFiscalYear(nowDate)
      initialSummary.client_info = {
        ...(initialSummary.client_info || {}),
        qtn_no: buildOfficialQtnNo(nm, nowDate),
        date: formatPdfDate(nowDate),
      }
      const res = await api.projectCreate(
        session.token,
        org.id,
        nm,
        selectedTemplateId || null,
        initialOverrides,
        {},
        null,
        initialSummary,
      )
      toast(`Created quotation “${res.name}”`)
      recordUserRecentProject(org.id, session.user_id || session.username, res.id)
      setJustCreatedProjectId(res.id)
      try {
        sessionStorage.setItem('apollo_just_created_proj_id', res.id)
      } catch {}
      setShowCreateModal(false)
      setNewProjectName('QTN NO ')
      setSelectedTemplateId('')
      setSelectedClientForNewProj('')
      setSelectedClientObjForNewProj(null)
      await api.projectAcquireLock(session.token, res.id).catch(() => null)
      activeLockProjectIdRef.current = res.id
      const fullProj = await api.projectGet(session.token, res.id)
      setHasUnsavedChanges(false)
      setCalculatorDirty(false)
      try {
        const cloned = JSON.parse(JSON.stringify(fullProj))
        lastSavedProjectSnapshotRef.current = cloned
        setSavedProjectBaseline(cloned)
      } catch {
        lastSavedProjectSnapshotRef.current = fullProj
        setSavedProjectBaseline(fullProj)
      }
      await api.projectAcquireLock(session.token, res.id).catch(() => null)
      activeLockProjectIdRef.current = res.id
      await loadProjects(res.id)
      setCurrentProject(fullProj)
      setTab('calculator')
    } catch (e) {
      toast((e as Error).message, 'err')
    } finally {
      setCreating(false)
    }
  }

  const handleOpenInCadStudio = useCallback(
    (projectId?: string, cadId?: string) => {
      if (!isAdminOrOwner) return
      setCadLaunchTarget({ projectId, cadId, seq: Date.now() })
      handleTabSwitch('cad_studio')
    },
    [isAdminOrOwner, handleTabSwitch],
  )

  const handleCreateQuotationFromCad = async (payload: {
    name: string
    clientId?: string
    clientName?: string
    templateId?: string | null
    systems: Array<{
      name: string
      quantity: number
      bay: number
      heightMm: number
      overrides: Overrides
    }>
    cadLayout: any
  }): Promise<Project | null> => {
    const nm = (payload.name || '').trim()
    if (!nm) {
      toast('Please enter a quotation name', 'err')
      return null
    }
    if (!payload.systems || payload.systems.length === 0) {
      toast('No CAD system specifications found to create quotation.', 'err')
      return null
    }
    try {
      const freshSavedClients = getSavedClients(org.id)
      const clientPool = freshSavedClients.length > 0 ? freshSavedClients : savedClients
      const clNameClean = cleanCopiedText(payload.clientName || '')
      const cl: SavedClient | undefined =
        (payload.clientId ? clientPool.find((c) => c.id === payload.clientId) : undefined) ||
        (clNameClean ? clientPool.find((c) => fuzzyTextMatch(c.name, clNameClean)) : undefined)

      const clientMargin = cl?.profit_margin_pct !== undefined ? cl.profit_margin_pct : 25
      const includeInstDefault = cl?.default_include_installation !== undefined ? Boolean(cl.default_include_installation) : true
      const inheritedSharedWith = cl ? mergeClientSharedWith(cl.shared_with) : []

      const builtSystems = payload.systems.map((sys, idx) => {
        const mergedOv: Overrides = {
          ...sys.overrides,
          __profit_pct: clientMargin,
          'Total cal!C26': clientMargin,
          __include_installation: includeInstDefault ? 1 : 0,
        }
        return {
          id: String(idx + 1),
          name: sys.name || `SYSTEM ${String.fromCharCode(65 + idx)}`,
          quantity: sys.quantity,
          unit: 'SET',
          bay: sys.bay,
          height_mm: sys.heightMm,
          overrides: mergedOv,
          formulaOverrides: {},
          includeInstallation: includeInstDefault,
          extraAmount: 0,
        }
      })

      const nowDate = new Date()
      const nowIso = new Date().toISOString()
      const finalCadLayout = {
        ...(payload.cadLayout || {}),
        isFinal: true,
        finalizedAt: payload.cadLayout?.finalizedAt || nowIso,
        finalizedBy: payload.cadLayout?.finalizedBy || session.username,
        savedAt: payload.cadLayout?.savedAt || nowIso,
        savedBy: payload.cadLayout?.savedBy || session.username,
      }
      const primaryOv = { ...builtSystems[0].overrides }
      const initialSummary: any = {
        profit_pct: clientMargin,
        include_full_proposal: cl?.include_full_proposal !== undefined ? Boolean(cl.include_full_proposal) : false,
        quotation_mode: cl?.default_quotation_mode === 'unit_wise' ? 'unit_wise' : 'set_wise',
        include_installation: includeInstDefault,
        includeInstallation: includeInstDefault,
        ...(cl ? { client_id: cl.id } : {}),
        ...(inheritedSharedWith.length > 0 ? { shared_with: inheritedSharedWith } : {}),
        client_info: cl
          ? {
              client_id: cl.id,
              buyer_name: cl.name,
              buyer_address: cl.address,
              buyer_gst: cl.gst || '',
              buyer_email: cl.email || '',
              kind_att: cl.kind_att || '',
              buyer_contact: cl.contact || '',
              contacts: (cl.contacts || []).map((cp) => ({ ...cp, visible: false })),
              extra_fields: cl.extra_fields || [],
              qtn_no: buildOfficialQtnNo(nm, nowDate),
              date: formatPdfDate(nowDate),
            }
          : {
              ...(clNameClean ? { buyer_name: clNameClean } : {}),
              qtn_no: buildOfficialQtnNo(nm, nowDate),
              date: formatPdfDate(nowDate),
            },
        fy: getFiscalYear(nowDate),
        systems: builtSystems,
        cad_layout: finalCadLayout,
      }

      const res = await api.projectCreate(
        session.token,
        org.id,
        nm,
        payload.templateId || null,
        primaryOv,
        {},
        null,
        initialSummary,
      )
      recordUserRecentProject(org.id, session.user_id || session.username, res.id)
      setJustCreatedProjectId(res.id)
      try {
        sessionStorage.setItem('apollo_just_created_proj_id', res.id)
      } catch {}
      await api.projectAcquireLock(session.token, res.id).catch(() => null)
      activeLockProjectIdRef.current = res.id
      const fullProj = await api.projectGet(session.token, res.id)
      hydratedProjectIdRef.current = fullProj.id
      if (fullProj.template_snapshot?.definition) {
        const defs = extractTemplateDefaults(fullProj.template_snapshot.definition)
        const tplFormulas = extractTemplateFormulaOverrides(fullProj.template_snapshot.definition)
        const c2cDefs = extractC2CTemplateDefaults(fullProj.template_snapshot.definition)
        const c2cTplFormulas = extractC2CTemplateFormulaOverrides(fullProj.template_snapshot.definition)
        baseWb.setTemplateDefaults(defs)
        baseWb.setFormulaOverrides({ ...tplFormulas, ...(fullProj.formula_overrides || {}) })
        baseWb.setOverrides(fullProj.inputs || {})
        c2cWb.setTemplateDefaults(filterCutToCutTemplateDefaults(defs, c2cDefs))
        c2cWb.setFormulaOverrides({ ...tplFormulas, ...c2cTplFormulas, ...(fullProj.formula_overrides || {}) })
        c2cWb.setOverrides(filterCutToCutOverrides(fullProj.inputs || {}, c2cDefs))
      }
      setHasUnsavedChanges(false)
      setCalculatorDirty(false)
      try {
        const cloned = JSON.parse(JSON.stringify(fullProj))
        lastSavedProjectSnapshotRef.current = cloned
        setSavedProjectBaseline(cloned)
      } catch {
        lastSavedProjectSnapshotRef.current = fullProj
        setSavedProjectBaseline(fullProj)
      }
      await loadProjects(res.id)
      setCurrentProject(fullProj)
      setTab('calculator')
      toast(`Created quotation "${res.name}" (${builtSystems.length} ${builtSystems.length === 1 ? 'System' : 'Systems'}) from CAD!`)
      return fullProj
    } catch (e) {
      toast((e as Error).message, 'err')
      return null
    }
  }

  const handleSelectClient = useCallback((c: SavedClient | null) => {
    if (!c) {
      setSelectedClientForNewProj('')
      setSelectedClientObjForNewProj(null)
      setClientSearchTermForNewProj('')
      setClientDropdownOpen(false)
      setShowAllClients(false)
      setHighlightedClientIndex(-1)
      return
    }
    setSelectedClientForNewProj(c.id)
    setSelectedClientObjForNewProj(c)
    setClientSearchTermForNewProj(c.name)
    setClientDropdownOpen(false)
    setShowAllClients(false)
    setHighlightedClientIndex(-1)
  }, [])

  const handleToggleClientDropdown = useCallback(() => {
    setClientDropdownOpen((prev) => {
      const next = !prev
      if (next) {
        setShowAllClients(true)
        setHighlightedClientIndex(0)
      } else {
        setShowAllClients(false)
        setHighlightedClientIndex(-1)
      }
      return next
    })
  }, [])

  const handleClientInputKeyDown = useCallback((e: React.KeyboardEvent<HTMLInputElement>) => {
    if (e.key === 'ArrowDown') {
      e.preventDefault()
      if (!clientDropdownOpen) {
        setShowAllClients(true)
        setClientDropdownOpen(true)
        setHighlightedClientIndex(0)
        return
      }
      setHighlightedClientIndex((prev) => {
        const next = prev + 1 >= filteredClientsForNewProj.length ? 0 : prev + 1
        return next
      })
    } else if (e.key === 'ArrowUp') {
      e.preventDefault()
      if (!clientDropdownOpen) {
        setShowAllClients(true)
        setClientDropdownOpen(true)
        setHighlightedClientIndex(Math.max(0, filteredClientsForNewProj.length - 1))
        return
      }
      setHighlightedClientIndex((prev) => {
        const next = prev - 1 < 0 ? Math.max(0, filteredClientsForNewProj.length - 1) : prev - 1
        return next
      })
    } else if (e.key === 'Enter') {
      if (clientDropdownOpen && highlightedClientIndex >= 0 && highlightedClientIndex < filteredClientsForNewProj.length) {
        e.preventDefault()
        e.stopPropagation()
        handleSelectClient(filteredClientsForNewProj[highlightedClientIndex])
      } else if (!clientDropdownOpen && newProjectName.trim()) {
        handleCreateProject()
      }
    } else if (e.key === 'Escape') {
      setClientDropdownOpen(false)
      setShowAllClients(false)
      setHighlightedClientIndex(-1)
    }
  }, [clientDropdownOpen, filteredClientsForNewProj, highlightedClientIndex, handleSelectClient, newProjectName, handleCreateProject])

  useEffect(() => {
    if (clientDropdownOpen && highlightedClientIndex >= 0 && clientDropdownListRef.current) {
      const el = clientDropdownListRef.current.children[highlightedClientIndex + 1] as HTMLElement | undefined
      if (el && typeof el.scrollIntoView === 'function') {
        el.scrollIntoView({ block: 'nearest' })
      }
    }
  }, [highlightedClientIndex, clientDropdownOpen])

  // Synchronize template defaults & formula overrides to baseWb/c2cWb whenever currentProject changes
  useEffect(() => {
    if (!currentProject) return
    let active = true
    const applyTpl = async () => {
      let defs: Record<string, number | null> = {}
      let tplFormulas: Record<string, string> = {}
      let c2cDefs: Record<string, number | null> = {}
      let c2cTplFormulas: Record<string, string> = {}
      if (currentProject.template_snapshot?.definition) {
        defs = extractTemplateDefaults(currentProject.template_snapshot.definition)
        tplFormulas = extractTemplateFormulaOverrides(currentProject.template_snapshot.definition)
        c2cDefs = extractC2CTemplateDefaults(currentProject.template_snapshot.definition)
        c2cTplFormulas = extractC2CTemplateFormulaOverrides(currentProject.template_snapshot.definition)
      } else {
        try {
          const list = await api.templateList(session.token, org.id)
          const matching = list.find((t) => t.id === currentProject.template_id || t.version_num === currentProject.template_version)
          if (matching?.definition) {
            defs = extractTemplateDefaults(matching.definition)
            tplFormulas = extractTemplateFormulaOverrides(matching.definition)
            c2cDefs = extractC2CTemplateDefaults(matching.definition)
            c2cTplFormulas = extractC2CTemplateFormulaOverrides(matching.definition)
          }
        } catch {
          // ignore
        }
      }
      if (active) {
        const mergedFormulas = { ...tplFormulas, ...(currentProject.formula_overrides || {}) }
        baseWb.setTemplateDefaults(defs)
        baseWb.setFormulaOverrides(mergedFormulas)
        baseWb.setOverrides(currentProject.inputs || {})
        c2cWb.setTemplateDefaults(filterCutToCutTemplateDefaults(defs, c2cDefs))
        c2cWb.setFormulaOverrides({ ...tplFormulas, ...c2cTplFormulas, ...(currentProject.formula_overrides || {}), ...(currentProject.summary?.c2c_formula_overrides || {}) })
        c2cWb.setOverrides({ ...filterCutToCutOverrides(currentProject.inputs || {}, c2cDefs), ...(currentProject.summary?.c2c_overrides || {}) })
      }
    }
    applyTpl()
    return () => {
      active = false
    }
  }, [currentProject?.id, currentProject?.template_id, currentProject?.template_version, currentProject?.template_snapshot, org.id, session.token])

  // Save copy / revision flow from calculator
  const handleSaveAsCopy = async (
    copyName: string,
    latestData?: { inputs?: any; formula_overrides?: any; total?: number; summary?: any }
  ) => {
    if (!currentProject) return
    try {
      const res = await api.projectDuplicate(session.token, currentProject.id, copyName, false)
      const rawSummaryToSave = latestData?.summary
        ? { ...currentProject.summary, ...latestData.summary }
        : (currentProject.summary || {})
      const primarySysOv =
        rawSummaryToSave?.quotation_mode !== 'unit_wise' &&
        Array.isArray(rawSummaryToSave?.systems) &&
        rawSummaryToSave.systems[0]?.overrides &&
        Object.keys(rawSummaryToSave.systems[0].overrides).length > 0
          ? rawSummaryToSave.systems[0].overrides
          : null
      const primarySysFo =
        rawSummaryToSave?.quotation_mode !== 'unit_wise' &&
        Array.isArray(rawSummaryToSave?.systems) &&
        rawSummaryToSave.systems[0]?.formulaOverrides
          ? rawSummaryToSave.systems[0].formulaOverrides
          : null
      const inputsToSave = primarySysOv || latestData?.inputs || currentProject.inputs
      const foToSave = primarySysFo || latestData?.formula_overrides || currentProject.formula_overrides
      const totalToSave = latestData?.total ?? currentProject.total
      const revNow = new Date()
      const summaryToSave = buildRevisionSummary(rawSummaryToSave, res.name || copyName, revNow)

      try {
        await api.projectUpdate(
          session.token,
          res.id,
          res.name,
          'quoted',
          inputsToSave,
          foToSave,
          totalToSave,
          summaryToSave,
          `Quotation ${res.name} created as revision - Status set to Quoted`,
        )
      } catch (err) {
        await api.projectUpdate(
          session.token,
          res.id,
          res.name,
          'quoted',
          inputsToSave,
          foToSave,
          totalToSave,
          summaryToSave,
          `Revision ${res.name} created`,
        )
      }
      toast(`Quotation “${res.name}” created successfully (Status: Quoted)!`)
      setJustCreatedProjectId(res.id)
      try {
        sessionStorage.setItem('apollo_just_created_proj_id', res.id)
      } catch {}
      setHasUnsavedChanges(false)
      setCalculatorDirty(false)
      await api.projectAcquireLock(session.token, res.id).catch(() => null)
      activeLockProjectIdRef.current = res.id
      await loadProjects(res.id)
      const newProj = await api.projectGet(session.token, res.id)
      try {
        const cloned = JSON.parse(JSON.stringify(newProj))
        lastSavedProjectSnapshotRef.current = cloned
        setSavedProjectBaseline(cloned)
      } catch {
        lastSavedProjectSnapshotRef.current = newProj
        setSavedProjectBaseline(newProj)
      }
      setCurrentProject(newProj)
      setTab('calculator')
    } catch (e) {
      toast((e as Error).message, 'err')
    }
  }

  // Profile update handler
  const handleUpdateProfile = async (e: React.FormEvent) => {
    e.preventDefault()
    const trimmedUser = profileUsername.trim()
    if (!trimmedUser || trimmedUser.length < 3) {
      return toast('Username must be at least 3 characters', 'err')
    }
    if (newPassword) {
      const check = validateMixedPassword(newPassword)
      if (!check.valid) {
        return toast(check.error!, 'err')
      }
    }
    if (session.must_change_password && !newPassword) {
      return toast('You must set a new password of at least 10 characters with mixed letters and numbers', 'err')
    }
    if (newPassword && !session.must_change_password && !currentPassword) {
      return toast('Current password is required to change your password', 'err')
    }
    if (newPassword && newPassword !== confirmPassword) {
      return toast('Passwords do not match', 'err')
    }

    const trimmedEmail = profileEmail.trim()
    if (trimmedEmail && (!trimmedEmail.includes('@') || !trimmedEmail.includes('.'))) {
      return toast('Please enter a valid email address', 'err')
    }

    setUpdatingProfile(true)
    try {
      const res = await api.updateProfile(
        session.token,
        trimmedUser !== session.username ? trimmedUser : undefined,
        newPassword || undefined,
        trimmedEmail !== (session.email || '') ? (trimmedEmail || undefined) : undefined,
        currentPassword || undefined,
      )
      if (res && res.username) {
        session.username = res.username
      }
      if (res && res.email !== undefined) {
        session.email = res.email
      } else if (trimmedEmail) {
        session.email = trimmedEmail
      }
      session.must_change_password = false
      toast('Profile updated successfully!')
      setShowProfileModal(false)
      setCurrentPassword('')
      setNewPassword('')
      setConfirmPassword('')
    } catch (err) {
      toast((err as Error).message, 'err')
    } finally {
      setUpdatingProfile(false)
    }
  }

  // Projects created by the current user (only ones created by user, excluding shared)
  const myCreatedProjects = useMemo(() => {
    return (projects || []).filter((p) => {
      if (p.is_archived) return false
      if (isAdminOrOwner) return true
      if (isSpecialDiscountProject(p)) return false
      return p.created_by === session.user_id || p.created_by === session.username
    })
  }, [projects, isAdminOrOwner, session.user_id, session.username])

  // Projects shared with the current user by other staff or owner
  const mySharedProjects = useMemo(() => {
    if (isAdminOrOwner) return []
    return (projects || []).filter((p) => {
      if (p.is_archived) return false
      if (isSpecialDiscountProject(p)) return false
      // If approved, automatically remove from the shared side
      if (p.status?.toLowerCase() === 'approved') return false
      const shared = (p.summary?.shared_with || (p as any).shared_with) as string[] | undefined
      const isShared = isQuotationSharedWithUser(shared, session.username, session.user_id)
      const isCreatedByOther = p.created_by !== session.username && p.created_by !== session.user_id
      return isShared && isCreatedByOther
    })
  }, [projects, isAdminOrOwner, session.user_id, session.username])

  // Filter projects visible to current user (including shared projects)
  const myVisibleProjects = useMemo(() => {
    return (projects || []).filter((p) => {
      if (p.is_archived) return false
      if (isAdminOrOwner) return true
      if (isSpecialDiscountProject(p)) return false
      const shared = (p.summary?.shared_with || (p as any).shared_with) as string[] | undefined
      const isShared = isQuotationSharedWithUser(shared, session.username, session.user_id)
      const isMine = p.created_by === session.user_id || p.created_by === session.username
      if (isMine) return true
      if (isShared) {
        // If approved, automatically remove from the shared side
        return p.status?.toLowerCase() !== 'approved'
      }
      return false
    })
  }, [projects, isAdminOrOwner, session.user_id, session.username])

  const pendingDiscountCount = useMemo(() => {
    return (projects || []).filter((p) => p.summary?.discount_request?.status === 'pending').length
  }, [projects])

  const totalPendingApprovals = pendingDiscountCount

  const [isSavingProject, setIsSavingProject] = useState(false)
  const [detailsSystemIdx, setDetailsSystemIdx] = useState<number>(0)
  const lastSavedProjectSnapshotRef = useRef<Project | null>(null)
  const [savedProjectBaseline, setSavedProjectBaseline] = useState<Project | null>(null)

  // Sync detailsSystemIdx and last saved snapshot when loaded project changes
  useEffect(() => {
    if (currentProject?.summary?.active_system_idx !== undefined) {
      setDetailsSystemIdx(Number(currentProject.summary.active_system_idx) || 0)
    } else {
      setDetailsSystemIdx(0)
    }
    if (currentProject) {
      setHasUnsavedChanges(false)
      setCalculatorDirty(false)
      try {
        const cloned = JSON.parse(JSON.stringify(currentProject))
        lastSavedProjectSnapshotRef.current = cloned
        setSavedProjectBaseline(cloned)
      } catch {
        lastSavedProjectSnapshotRef.current = currentProject
        setSavedProjectBaseline(currentProject)
      }
    }
  }, [currentProject?.id])

  const savingInFlightRef = useRef(false)

  // Centralized project save that first calls server calculate and saves its summary and total
  const saveProjectToServer = useCallback(
    async (proj = currentProject, showToast = false) => {
      if (!proj || !session?.token || savingInFlightRef.current) return
      savingInFlightRef.current = true

      // Read required quotation settings from project summary or inputs (supporting snake_case, camelCase & defaults)
      const summary = proj.summary || {}

      const incSetting =
        summary.include_installation !== undefined
          ? Boolean(summary.include_installation)
          : summary.includeInstallation !== undefined
          ? Boolean(summary.includeInstallation)
          : proj.inputs?.['__include_installation'] !== undefined
          ? Number(proj.inputs['__include_installation']) === 1
          : true

      const extraSetting =
        summary.extra_amount !== undefined
          ? Number(summary.extra_amount)
          : summary.extraAmount !== undefined
          ? Number(summary.extraAmount)
          : proj.inputs?.['__extra_amount'] !== undefined
          ? Number(proj.inputs['__extra_amount'])
          : 0

      const profitSetting =
        summary.profit_pct !== undefined
          ? Number(summary.profit_pct)
          : summary.profitPct !== undefined
          ? Number(summary.profitPct)
          : proj.inputs?.['Total cal!C26'] !== undefined
          ? Number(proj.inputs['Total cal!C26'])
          : proj.inputs?.['__profit_pct'] !== undefined
          ? Number(proj.inputs['__profit_pct'])
          : 25

      const discountSetting =
        summary.discount_pct !== undefined
          ? Number(summary.discount_pct)
          : summary.discountPct !== undefined
          ? Number(summary.discountPct)
          : proj.inputs?.['__discount_pct'] !== undefined
          ? Number(proj.inputs['__discount_pct'])
          : 0

      const isAdminRole = org.role === 'owner' || org.role === 'admin'
      const cleanSystems = Array.isArray(summary.systems) && summary.systems.length > 0
        ? summary.systems.map((sys: any, idx: number) => ({
            name: String(sys.name || `SYSTEM ${String.fromCharCode(65 + idx)}`),
            quantity: Math.max(1, Number(sys.quantity) || 1),
            unit: String(sys.unit || 'SET'),
            overrides: (sys.overrides && Object.keys(sys.overrides).length > 0) ? sys.overrides : (idx === 0 ? (proj.inputs || {}) : {}),
            ...(isAdminRole
              ? {
                  formulaOverrides: (sys.formulaOverrides && Object.keys(sys.formulaOverrides).length > 0) ? sys.formulaOverrides : (idx === 0 ? (proj.formula_overrides || {}) : {}),
                  c2c_overrides: sys.c2c_overrides || (idx === 0 ? summary.c2c_overrides : undefined),
                  c2c_formula_overrides: sys.c2c_formula_overrides || (idx === 0 ? summary.c2c_formula_overrides : undefined),
                }
              : {}),
          }))
        : undefined

      setIsSavingProject(true)
      try {
        const calcRes = await api.serverCalculate(
          session.token,
          {
            org_id: org.id,
            project_id: proj.id,
            client_id: summary.client_id || summary.client_info?.client_id || undefined,
            inputs: cleanOverrides(baseWb, proj.inputs || {}),
            profit_pct: profitSetting,
            discount_pct: discountSetting,
            include_installation: incSetting,
            extra_amount: extraSetting,
            systems: cleanSystems,
            ...(isAdminRole
              ? {
                  formula_overrides: proj.formula_overrides,
                  c2c_overrides: summary.c2c_overrides || undefined,
                  c2c_formula_overrides: summary.c2c_formula_overrides || undefined,
                }
              : {}),
          },
          org.id,
        )

        if (!calcRes || !calcRes.summary) {
          toast('Server calculation failed, not saved: empty calculation result', 'err')
          return
        }

        const syncedCalcSystems = Array.isArray(summary.systems) && summary.systems.length > 0
          ? summary.systems.map((sys: any, idx: number) => ({
              ...sys,
              summary: calcRes.systems?.[idx]?.summary || sys.summary,
            }))
          : undefined
        const syncedQuotationSets = Array.isArray(summary.quotation_sets) && summary.quotation_sets.length > 0 && Array.isArray(calcRes.systems) && calcRes.systems.length > 0
          ? summary.quotation_sets.map((qSet: any, idx: number) => {
              const srvSys = calcRes.systems[idx]
              if (!srvSys) return qSet
              const qty = Math.max(1, Number(qSet.quantity ?? srvSys.quantity ?? 1) || 1)
              const rate = Math.round(Number(srvSys.rate ?? srvSys.summary?.beforeGst ?? qSet.rate ?? 0))
              const amount = Math.round(Number(srvSys.amount ?? (rate * qty)))
              const srvPreDisc = Number(srvSys.summary?.subtotalWithProfit)
              const discFactor = 1 - Math.min(Math.max(Number(srvSys.summary?.discountPct ?? discountSetting ?? 0), 0), 99.99) / 100
              const preDiscRate = Number.isFinite(srvPreDisc) && srvPreDisc > 0
                ? Math.round(srvPreDisc)
                : Math.round(discFactor > 0 ? rate / discFactor : rate)
              const srvModels: any[] = Array.isArray(srvSys.summary?.models) ? srvSys.summary.models : []
              const syncedItems = Array.isArray(qSet.items) && srvModels.length > 0
                ? qSet.items.map((it: any) => {
                    const matched = srvModels.find((m: any) =>
                      (it.model_code && m.code === it.model_code) ||
                      (it.model_name && m.code && it.model_name.includes(m.code)),
                    )
                    if (!matched) return it
                    return { ...it, unit_qty: matched.qty }
                  })
                : qSet.items
              return {
                ...qSet,
                rate,
                amount,
                pre_discount_rate: preDiscRate,
                pre_discount_amount: Math.round(preDiscRate * qty),
                items: syncedItems,
                summary: srvSys.summary || qSet.summary,
              }
            })
          : summary.quotation_sets
        const noGstFlag = isAdminRole && Boolean(summary.special_discount || summary.no_gst || Number(proj.inputs?.['__special_discount'] || 0) === 1)
        const preservedClientId = summary.client_id || summary.client_info?.client_id || (proj as any).client_id
        const preservedClientInfo = summary.client_info
        const serverSummary = {
          ...summary,
          ...calcRes.summary,
          ...(preservedClientId ? { client_id: preservedClientId } : {}),
          ...(preservedClientInfo ? { client_info: preservedClientInfo } : {}),
          c2c_overrides: summary.c2c_overrides || undefined,
          c2c_formula_overrides: summary.c2c_formula_overrides || undefined,
          c2cSummary: calcRes.c2c_summary || summary.c2cSummary,
          c2c_summary: calcRes.c2c_summary || summary.c2c_summary,
          c2cAllSystems: calcRes.c2c_all_systems || summary.c2cAllSystems,
          c2c_all_systems: calcRes.c2c_all_systems || summary.c2c_all_systems,
          c2cProfit: calcRes.c2c_profit !== undefined ? calcRes.c2c_profit : summary.c2cProfit,
          c2c_profit: calcRes.c2c_profit !== undefined ? calcRes.c2c_profit : summary.c2c_profit,
          c2cTotal: calcRes.c2c_total !== undefined ? calcRes.c2c_total : summary.c2cTotal,
          c2c_total: calcRes.c2c_total !== undefined ? calcRes.c2c_total : summary.c2c_total,
          c2cRatio: calcRes.c2c_ratio !== undefined ? calcRes.c2c_ratio : summary.c2cRatio,
          c2c_ratio: calcRes.c2c_ratio !== undefined ? calcRes.c2c_ratio : summary.c2c_ratio,
          include_installation: incSetting,
          includeInstallation: incSetting,
          extra_amount: extraSetting,
          extraAmount: extraSetting,
          profit_pct: profitSetting,
          profitPct: profitSetting,
          discount_pct: discountSetting,
          discountPct: discountSetting,
          systems: syncedCalcSystems,
          ...(syncedQuotationSets ? { quotation_sets: syncedQuotationSets } : {}),
          calculated_on_server: true,
        }
        const gstFactor = noGstFlag ? 1 : 1.18
        const serverTotal = calcRes.computed_total !== undefined
          ? Math.round(Number(calcRes.computed_total) * gstFactor)
          : Math.round(Number(calcRes.summary.sales || 0))

        const sheetDiffs = lastSavedProjectSnapshotRef.current
          ? detectMultiSystemChanges(
              lastSavedProjectSnapshotRef.current,
              {
                name: proj.name,
                status: proj.status,
                profitPct: profitSetting,
                discountPct: discountSetting,
                includeInstallation: incSetting,
                extraAmount: extraSetting,
                total: serverTotal,
                inputs: proj.inputs,
                formulaOverrides: proj.formula_overrides,
                c2cOverrides: summary.c2c_overrides,
                c2cFormulaOverrides: summary.c2c_formula_overrides,
                systems: cleanSystems || summary.systems,
              },
              baseWb,
            )
          : []
        const formattedSheetDiffs = sheetDiffs.map((d) => d.diff)
        const finalSummaryWithChanges = {
          ...serverSummary,
          ...(formattedSheetDiffs.length > 0 ? { changes: formattedSheetDiffs } : {}),
        }
        const sheetAuditNote = formattedSheetDiffs.length > 0
          ? formattedSheetDiffs.join('; ')
          : 'Updated worksheet cells/formulas'

        await api.projectUpdate(
          session.token,
          proj.id,
          proj.name,
          proj.status,
          proj.inputs,
          proj.formula_overrides,
          serverTotal,
          finalSummaryWithChanges,
          sheetAuditNote,
        )

        const nextSavedProj = { ...proj, total: serverTotal, summary: finalSummaryWithChanges }
        try {
          const cloned = JSON.parse(JSON.stringify(nextSavedProj))
          lastSavedProjectSnapshotRef.current = cloned
          setSavedProjectBaseline(cloned)
        } catch {
          lastSavedProjectSnapshotRef.current = nextSavedProj
          setSavedProjectBaseline(nextSavedProj)
        }
        setCurrentProject((prev) => (prev ? { ...prev, total: serverTotal, summary: finalSummaryWithChanges } : null))
        setProjects((prev) =>
          prev.map((item) =>
            item.id === proj.id
              ? {
                  ...item,
                  name: proj.name,
                  status: proj.status,
                  inputs: proj.inputs,
                  total: serverTotal,
                  summary: finalSummaryWithChanges,
                  updated_at: new Date().toISOString(),
                }
              : item,
          ),
        )
        setHasUnsavedChanges(false)
        triggerSavePulse()
        if (showToast) toast('Saved & synced with server')
        return true
      } catch (calcErr: any) {
        console.error('Server calculation failed:', calcErr)
        toast(`Server calculation failed: ${calcErr?.message || 'not saved'}`, 'err')
        return false
      } finally {
        savingInFlightRef.current = false
        setIsSavingProject(false)
      }
    },
    [currentProject, session?.token, org.id, baseWb, toast],
  )

  // 3-second idle auto-save
  useEffect(() => {
    if (!hasUnsavedChanges || !currentProject || !session?.token) return
    const timer = setTimeout(() => {
      saveProjectToServer(currentProject, false)
    }, 3000)
    return () => clearTimeout(timer)
  }, [hasUnsavedChanges, currentProject, saveProjectToServer, session?.token])

  // Formula override handler for CalculationDetails page (screen state only, no immediate API call)
  const handleSetFormulaOverride = (key: string, formula: string | undefined, targetWorkbook: 'actual' | 'c2c' = 'actual') => {
    if (!currentProject) return

    if (targetWorkbook === 'c2c') {
      const currentC2CFormulas = { ...(currentProject.summary?.c2c_formula_overrides || {}) }
      if (formula === undefined) {
        delete currentC2CFormulas[key]
      } else {
        currentC2CFormulas[key] = formula
      }
      const effectiveFormulas = { ...(currentProject.formula_overrides || {}), ...currentC2CFormulas }
      c2cWb.setFormulaOverrides(effectiveFormulas)
      const newC2CSummary = summarize(c2cWb)

      const systems = currentProject.summary?.systems ? [...currentProject.summary.systems] : undefined
      if (systems && systems[0]) {
        systems[0] = { ...systems[0], c2c_formula_overrides: currentC2CFormulas }
      }

      const updated: Project = {
        ...currentProject,
        summary: {
          ...(currentProject.summary || {}),
          ...(systems ? { systems } : {}),
          c2c_formula_overrides: currentC2CFormulas,
          c2c_summary: newC2CSummary,
          c2cSummary: newC2CSummary,
        },
      }
      setCurrentProject(updated)
      setHasUnsavedChanges(true)
      return
    }

    const nextOverrides = { ...currentProject.formula_overrides }
    if (formula === undefined) {
      delete nextOverrides[key]
    } else {
      nextOverrides[key] = formula
    }
    baseWb.setFormulaOverrides(nextOverrides)
    c2cWb.setFormulaOverrides({ ...nextOverrides, ...(currentProject.summary?.c2c_formula_overrides || {}) })
    const newSummary = summarize(baseWb)
    const newC2CSummary = summarize(c2cWb)

    const systems = currentProject.summary?.systems ? [...currentProject.summary.systems] : undefined
    if (systems && systems[0]) {
      systems[0] = { ...systems[0], formulaOverrides: nextOverrides }
    }

    const updated: Project = {
      ...currentProject,
      formula_overrides: nextOverrides,
      total: newSummary.sales,
      summary: {
        ...(currentProject.summary || {}),
        ...newSummary,
        ...(currentProject.summary?.client_id ? { client_id: currentProject.summary.client_id } : {}),
        ...(currentProject.summary?.client_info ? { client_info: currentProject.summary.client_info } : {}),
        ...(systems ? { systems } : {}),
        c2c_summary: newC2CSummary,
        c2cSummary: newC2CSummary,
      },
    }
    setCurrentProject(updated)
    setHasUnsavedChanges(true)
  }

  // Input override handler for CalculationDetails page (screen state only, no immediate API call)
  const handleSetInput = (key: string, value: number | null | undefined, targetWorkbook: 'actual' | 'c2c' = 'actual') => {
    if (!currentProject) return

    if (targetWorkbook === 'c2c') {
      const currentC2C = { ...(currentProject.summary?.c2c_overrides || {}) }
      if (value === undefined) {
        delete currentC2C[key]
      } else {
        currentC2C[key] = value
      }

      const effectiveC2C = { ...filterCutToCutOverrides(currentProject.inputs || {}), ...currentC2C }
      c2cWb.setOverrides(effectiveC2C)
      const newC2CSummary = summarize(c2cWb)

      const systems = currentProject.summary?.systems ? [...currentProject.summary.systems] : undefined
      if (systems && systems[0]) {
        systems[0] = { ...systems[0], c2c_overrides: currentC2C }
      }

      const updated: Project = {
        ...currentProject,
        summary: {
          ...(currentProject.summary || {}),
          ...(systems ? { systems } : {}),
          c2c_overrides: currentC2C,
          c2c_summary: newC2CSummary,
          c2cSummary: newC2CSummary,
        },
      }
      setCurrentProject(updated)
      setHasUnsavedChanges(true)
      return
    }

    const nextInputs = { ...currentProject.inputs }
    if (value === undefined) {
      delete nextInputs[key]
    } else {
      nextInputs[key] = value
    }
    const cleaned = cleanOverrides(baseWb, nextInputs)
    baseWb.setOverrides(cleaned)
    const effectiveC2C = { ...filterCutToCutOverrides(cleaned), ...(currentProject.summary?.c2c_overrides || {}) }
    c2cWb.setOverrides(effectiveC2C)
    const newSummary = summarize(baseWb)
    const newC2CSummary = summarize(c2cWb)

    const systems = currentProject.summary?.systems ? [...currentProject.summary.systems] : undefined
    if (systems && systems[0]) {
      systems[0] = { ...systems[0], overrides: cleaned }
    }

    const updated: Project = {
      ...currentProject,
      inputs: cleaned,
      total: newSummary.sales,
      summary: {
        ...(currentProject.summary || {}),
        ...newSummary,
        ...(currentProject.summary?.client_id ? { client_id: currentProject.summary.client_id } : {}),
        ...(currentProject.summary?.client_info ? { client_info: currentProject.summary.client_info } : {}),
        ...(systems ? { systems } : {}),
        c2c_summary: newC2CSummary,
        c2cSummary: newC2CSummary,
      },
    }
    setCurrentProject(updated)
    setHasUnsavedChanges(true)
  }

  // Input override handler for a specific system in CalculationDetails
  const handleSetSystemInput = (sysIdx: number, key: string, value: number | null | undefined, targetWorkbook: 'actual' | 'c2c' = 'actual') => {
    if (!currentProject) return

    const systems = [...(currentProject.summary?.systems || [])]
    if (systems[sysIdx]) {
      if (targetWorkbook === 'c2c') {
        const c2cOvr = { ...(systems[sysIdx].c2c_overrides || {}) }
        if (value === undefined || value === null) delete c2cOvr[key]
        else c2cOvr[key] = value
        systems[sysIdx] = { ...systems[sysIdx], c2c_overrides: c2cOvr }
      } else {
        const sysOvr = { ...(systems[sysIdx].overrides || {}) }
        if (value === undefined || value === null) delete sysOvr[key]
        else sysOvr[key] = value
        systems[sysIdx] = { ...systems[sysIdx], overrides: sysOvr }
      }
    }

    if (sysIdx === 0) {
      handleSetInput(key, value, targetWorkbook)
    } else {
      setCurrentProject({
        ...currentProject,
        summary: {
          ...(currentProject.summary || {}),
          systems,
        },
      })
      setHasUnsavedChanges(true)
    }
  }

  // Formula override handler for a specific system in CalculationDetails
  const handleSetSystemFormulaOverride = (sysIdx: number, key: string, formula: string | undefined, targetWorkbook: 'actual' | 'c2c' = 'actual') => {
    if (!currentProject) return

    const systems = [...(currentProject.summary?.systems || [])]
    if (systems[sysIdx]) {
      if (targetWorkbook === 'c2c') {
        const c2cFO = { ...(systems[sysIdx].c2c_formula_overrides || {}) }
        if (formula === undefined) delete c2cFO[key]
        else c2cFO[key] = formula
        systems[sysIdx] = { ...systems[sysIdx], c2c_formula_overrides: c2cFO }
      } else {
        const sysFO = { ...(systems[sysIdx].formulaOverrides || {}) }
        if (formula === undefined) delete sysFO[key]
        else sysFO[key] = formula
        systems[sysIdx] = { ...systems[sysIdx], formulaOverrides: sysFO }
      }
    }

    if (sysIdx === 0) {
      handleSetFormulaOverride(key, formula, targetWorkbook)
    } else {
      setCurrentProject({
        ...currentProject,
        summary: {
          ...(currentProject.summary || {}),
          systems,
        },
      })
      setHasUnsavedChanges(true)
    }
  }

  return (
    <div className="app-shell">
      {/* ---------------------------------------------------- Global Top Bar */}
      <header className="topbar">
        <button
          className={`icon-btn ${tab === 'cad_studio' ? '' : 'only-mobile'}`}
          onClick={() => {
            if (window.innerWidth <= 960) {
              setNavOpen((v) => !v)
            } else {
              setSidebarCollapsedDesktop((v) => !v)
            }
          }}
          aria-label="Toggle navigation"
          title={sidebarCollapsedDesktop ? 'Open Navigation Menu' : 'Hide Navigation Menu'}
        >
          {Icon.menu}
        </button>
        <Logo light />

        <div className="topbar-current-tab">
          <span className="topbar-tab-title">
            {tab === 'dashboard' && 'Dashboard Overview'}
            {tab === 'projects' && 'Projects & Quotations'}
            {tab === 'calendar' && 'Calendar & Follow-Up Schedule'}
            {tab === 'clients' && 'Client Directory'}
            {tab === 'client_relations' && 'Client & Staff Relations'}
            {tab === 'business' && 'Business Profile & PDF Branding'}
            {tab === 'staff_analytics' && 'Staff Quotation & Performance Analytics'}
            {tab === 'order_analytics' && 'Order Profit, Steel & Cost Analytics'}
            {tab === 'cad_studio' && 'CAD Layout (.DXF) Studio'}
            {tab === 'calculator' && (currentProject ? `Calculator — ${currentProject.name}` : 'Calculator')}
            {tab === 'details' && (currentProject ? `Calculation Details — ${currentProject.name}${currentProjectClientName ? ` · ${currentProjectClientName}` : ''}` : 'Calculation Details')}
            {tab === 'approvals' && 'Requests & Approvals Hub'}
            {tab === 'settings' && 'Organisation Settings & Versioning'}
            {tab === 'members' && 'Team Members & Permissions'}
            {tab === 'activity' && 'Audit Trail & Event History'}
          </span>
        </div>

        {currentProject && (
          <div className="row gap" style={{ alignItems: 'center', marginLeft: 16 }}>
            {(hasUnsavedChanges || calculatorDirty) ? (
              <>
                <span
                  className="chip warn font-mono"
                  style={{ fontSize: 11, padding: '2px 8px' }}
                  title="This quotation has unsaved modifications"
                >
                  ● Unsaved
                </span>
                <button
                  type="button"
                  className={`btn primary sm ${justSaved ? 'btn-save-confirmed' : 'btn-save-ready'}`}
                  onClick={async () => {
                    if (tab === 'calculator' && calculatorSaveRef.current) {
                      const ok = await calculatorSaveRef.current()
                      if (ok !== false) triggerSavePulse()
                    } else {
                      const ok = await saveProjectToServer(currentProject, true)
                      if (ok) triggerSavePulse()
                    }
                  }}
                  disabled={isSavingProject}
                  style={{ height: 28, fontSize: 12, display: 'inline-flex', alignItems: 'center', gap: 6, background: justSaved ? undefined : '#2563eb' }}
                  title={isSavingProject ? 'Saving changes to server…' : 'Save changes to server'}
                >
                  {isSavingProject ? <Spinner size={12} /> : justSaved ? '✓' : '💾'}
                  {isSavingProject ? 'Saving…' : justSaved ? 'Saved!' : 'Save'}
                </button>
              </>
            ) : (
              <span
                className={`tiny font-mono ${justSaved ? 'btn-save-confirmed' : ''}`}
                style={{
                  color: justSaved ? '#ffffff' : '#10b981',
                  background: justSaved ? '#059669' : '#ecfdf5',
                  padding: '2px 8px',
                  borderRadius: 4,
                  border: `1px solid ${justSaved ? '#059669' : '#a7f3d0'}`,
                  fontSize: 11,
                }}
              >
                ✓ Saved
              </span>
            )}
            {currentProjectNotifs.length > 0 && (
              <button
                type="button"
                className="btn ghost sm"
                aria-label="Quotation Changes"
                onClick={() => {
                  setNotifFocusProjectId(currentProject.id)
                  setShowNotificationsModal(true)
                  void loadNotifications(true)
                }}
                title="View changes made to this quotation by teammates"
                style={{
                  height: 28,
                  padding: '0 9px',
                  fontSize: 11.5,
                  gap: 5,
                  background: currentProjectUnreadCount > 0 ? '#eff6ff' : '#f8fafc',
                  borderColor: currentProjectUnreadCount > 0 ? '#93c5fd' : '#e2e8f0',
                  color: currentProjectUnreadCount > 0 ? '#1d4ed8' : '#334155',
                  fontWeight: 700,
                }}
              >
                <span aria-hidden="true">{currentProjectUnreadCount > 0 ? '🔔' : '📜'}</span>
                <span>Changes</span>
                <span
                  className="chip sm"
                  style={{
                    background: currentProjectUnreadCount > 0 ? '#dc2626' : '#e2e8f0',
                    color: currentProjectUnreadCount > 0 ? '#fff' : '#334155',
                    fontSize: 10,
                    fontWeight: 800,
                    padding: '0 5px',
                    borderRadius: 999,
                    lineHeight: 1.3,
                  }}
                >
                  {currentProjectUnreadCount > 0 ? currentProjectUnreadCount : currentProjectNotifs.length}
                </span>
              </button>
            )}
          </div>
        )}

        <div className="grow" />

        {/* Global Team Change Notifications Bell (visible for Admin, Staff, Office & Production) */}
        <button
          type="button"
          className="btn ghost sm"
          aria-label="Change Notifications"
          onClick={() => {
            setNotifFocusProjectId(null)
            setShowNotificationsModal(true)
            void loadNotifications(true)
          }}
          title={
            unreadNotificationsCount > 0
              ? `${unreadNotificationsCount} unread change notification(s)`
              : 'Team change notifications'
          }
          style={{
            position: 'relative',
            gap: 5,
            height: 32,
            padding: '0 9px',
            marginRight: 6,
            background: unreadNotificationsCount > 0 ? '#eff6ff' : undefined,
            borderColor: unreadNotificationsCount > 0 ? '#93c5fd' : undefined,
          }}
        >
          <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke={unreadNotificationsCount > 0 ? '#1d4ed8' : '#475569'} strokeWidth="2.1" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">
            <path d="M18 8A6 6 0 0 0 6 8c0 7-3 9-3 9h18s-3-2-3-9" />
            <path d="M13.73 21a2 2 0 0 1-3.46 0" />
          </svg>
          <span
            className="hide-mobile"
            style={{
              fontSize: 12,
              fontWeight: 700,
              color: unreadNotificationsCount > 0 ? '#1d4ed8' : '#475569',
            }}
          >
            Updates
          </span>
          {unreadNotificationsCount > 0 && (
            <span
              className="chip sm"
              style={{
                background: '#dc2626',
                color: '#fff',
                fontSize: 10,
                fontWeight: 800,
                padding: '1px 6px',
                borderRadius: 10,
                lineHeight: 1.2,
              }}
            >
              {unreadNotificationsCount}
            </span>
          )}
        </button>

        {/* Global Reminders Bell Button */}
        {!isRestrictedPortalRole && (
        <button
          className="btn ghost sm"
          onClick={() => {
            if (myActiveRemindersList.length === 0 && isAdminOrOwner && teamOtherRemindersList.length > 0) {
              setReminderModalTab('team')
            } else {
              setReminderModalTab('mine')
            }
            setDueReminders(myActiveRemindersList)
            setShowDueReminderModal(true)
          }}
          title={
            myActiveRemindersList.length > 0
              ? `${myActiveRemindersList.length} personal follow-up reminder(s)`
              : isAdminOrOwner && teamOtherRemindersList.length > 0
                ? `${teamOtherRemindersList.length} team reminder(s) visible`
                : 'No active quotation reminders'
          }
          style={{
            position: 'relative',
            gap: 6,
            height: 32,
            padding: '0 10px',
            marginRight: 6,
            background: myActiveRemindersList.length > 0 ? '#fef3c7' : undefined,
            borderColor: myActiveRemindersList.length > 0 ? '#fcd34d' : undefined,
          }}
        >
          <span style={{ fontSize: 13 }}>🔔</span>
          <span style={{ fontSize: 12, fontWeight: 700, color: myActiveRemindersList.length > 0 ? '#92400e' : '#475569' }}>
            Reminders
          </span>
          {myActiveRemindersList.length > 0 ? (
            <span
              className="chip sm"
              style={{
                background: dueRemindersCount > 0 ? '#ef4444' : '#f59e0b',
                color: '#fff',
                fontSize: 10,
                fontWeight: 800,
                padding: '1px 6px',
                borderRadius: 10,
                lineHeight: 1.2,
              }}
            >
              {myActiveRemindersList.length}
            </span>
          ) : isAdminOrOwner && teamOtherRemindersList.length > 0 ? (
            <span
              className="chip sm"
              style={{
                background: '#e2e8f0',
                color: '#334155',
                fontSize: 10,
                fontWeight: 700,
                padding: '1px 6px',
                borderRadius: 10,
                lineHeight: 1.2,
              }}
              title="Team reminders set by other team members"
            >
              {teamOtherRemindersList.length} team
            </span>
          ) : null}
        </button>
        )}

        {/* User Profile Quick Access */}
        <button
          className="btn ghost sm"
          onClick={async () => {
            let emailToShow = session.email || ''
            if (!emailToShow && members) {
              const match = members.find((m) => m.username === session.username || (m.id && m.id === session.user_id))
              if (match?.email) emailToShow = match.email
            }
            setProfileUsername(session.username)
            setProfileEmail(emailToShow)
            setNewPassword('')
            setConfirmPassword('')
            setShowProfileModal(true)
            if (session?.token) {
              try {
                const me = await api.me(session.token)
                if (me?.email) {
                  session.email = me.email
                  setProfileEmail(me.email)
                }
              } catch {}
            }
          }}
          title="My Profile & Password"
          style={{ gap: 7, height: 32, padding: '0 10px', marginRight: 4 }}
        >
          <div className="avatar sm" style={{ width: 22, height: 22, fontSize: 11, background: '#1e3a8a', color: '#fff' }}>
            {(session?.username?.[0] || 'U').toUpperCase()}
          </div>
          <span style={{ fontSize: 13, fontWeight: 600 }}>{session.username || 'User'}</span>
        </button>

        {/* Organisation Switcher Dropdown */}
        <div className="org-menu">
          <button
            className="org-btn"
            onClick={() => {
              setOrgMenu((v) => !v)
              if (!orgMenu) loadMembers()
            }}
          >
            {Icon.building}
            <span className="org-name">{formatOrgDisplayName(org.name)}</span>
            <span className="org-role-tag">{isFloorOperator ? 'PRODUCTION' : org.role}</span>
            {Icon.chevron}
          </button>
          {orgMenu && (
            <>
              <div className="menu-backdrop" onClick={() => setOrgMenu(false)} />
              <div className="menu card">
                <div className="menu-sec">
                  <span className="label">Account</span>
                  <button
                    className="menu-item"
                    onClick={async () => {
                      let emailToShow = session?.email || ''
                      if (!emailToShow && members) {
                        const match = members.find((m) => m.username === session?.username || (m.id && m.id === session?.user_id))
                        if (match?.email) emailToShow = match.email
                      }
                      setProfileUsername(session?.username || '')
                      setProfileEmail(emailToShow)
                      setNewPassword('')
                      setConfirmPassword('')
                      setShowProfileModal(true)
                      setOrgMenu(false)
                      if (session?.token) {
                        try {
                          const me = await api.me(session.token)
                          if (me?.email) {
                            session.email = me.email
                            setProfileEmail(me.email)
                          }
                        } catch {}
                      }
                    }}
                    style={{ width: '100%', textAlign: 'left', display: 'flex', alignItems: 'center', gap: 10 }}
                  >
                    <div className="avatar sm">{(session?.username?.[0] || 'U').toUpperCase()}</div>
                    <div style={{ display: 'flex', flexDirection: 'column' }}>
                      <span style={{ fontWeight: 700 }}>{session.username || 'User'}</span>
                      <span className="tiny text-blue" style={{ fontSize: 11 }}>Edit Profile &amp; Password</span>
                    </div>
                  </button>
                  <button
                    className="menu-item danger"
                    onClick={async () => {
                      if (activeLockProjectIdRef.current) {
                        const toRelease = activeLockProjectIdRef.current
                        activeLockProjectIdRef.current = null
                        await api.projectReleaseLock(session.token, toRelease)
                      }
                      onLogout()
                    }}
                  >
                    {Icon.logout} Sign out
                  </button>
                </div>
              </div>
            </>
          )}
        </div>
      </header>

      {/* ---------------------------------------------------- App Workspace Body */}
      <div className="body">
        {/* Navigation Sidebar */}
        <div className={`sidebar-container ${navOpen ? 'open' : ''} ${sidebarCollapsedDesktop ? 'collapsed-desktop' : ''}`}>
          <Navigation
            currentTab={tab}
            onSelectTab={handleTabSwitch}
            org={org}
            currentProjectName={currentProject ? currentProject.name : null}
            currentCadName={currentCadName}
            projectCount={isAdminOrOwner ? myVisibleProjects.length : myCreatedProjects.length}
            cadCount={
              isAdminOrOwner
                ? (() => {
                    void cadRefreshSeq
                    return getMergedCadDrawings(org.id, projects, savedClients, remoteCadDrawings).length
                  })()
                : undefined
            }
            cadDirty={cadDirty}
            sharedCount={mySharedProjects.length}
            clientCount={savedClients.length}
            activeOrdersCount={
              isFloorOperator
                ? projects.filter(
                    (p) =>
                      !p.is_archived &&
                      !isSpecialDiscountProject(p) &&
                      (p.status === 'manufacturing' || p.status === 'ready'),
                  ).length
                : isOffice
                  ? projects.filter(
                      (p) =>
                        !p.is_archived &&
                        !isSpecialDiscountProject(p) &&
                        (p.status === 'manufacturing' || p.status === 'ready' || p.status === 'on_hold'),
                    ).length
                  : canAccessOrderPipeline
                  ? projects.filter(
                      (p) =>
                        !p.is_archived &&
                        (p.status === 'pending_order' ||
                          p.status === 'manufacturing' ||
                          p.status === 'ready' ||
                          p.status === 'on_hold' ||
                          p.status === 'won' ||
                          p.status === 'approved') &&
                        (isAdminOrOwner || isOffice || canStaffSeeOrder(p, savedClients, session.username, session.user_id)),
                    ).length
                  : 0
            }
            hasUnsavedChanges={hasUnsavedChanges || calculatorDirty}
            pendingApprovalsCount={totalPendingApprovals}
            onOpenCreateModal={openCreateModal}
          />
        </div>

        {/* Mobile Scrim */}
        {navOpen && <div className="scrim" onClick={() => setNavOpen(false)} />}

        {/* Main Content Area */}
        <main
          className="main-content"
          ref={mainRef}
          style={tab === 'cad_studio' ? { padding: '12px 14px 18px' } : undefined}
        >
          <Suspense
            fallback={
              <div style={{ padding: '40px 24px', display: 'flex', alignItems: 'center', gap: '10px', color: '#64748b' }}>
                <Spinner /> Loading view…
              </div>
            }
          >
          {tab === 'dashboard' && !isRestrictedPortalRole && (
            <Dashboard
              session={session}
              org={org}
              initialProjects={projects}
              onOpenProject={handleOpenProject}
              onNewProject={openCreateModal}
              onNavigate={(t) => handleTabSwitch(t as NavTab)}
            />
          )}

          {(tab === 'projects' || tab === 'shared_projects') && !isRestrictedPortalRole && (
            <ProjectsPage
              session={session}
              org={org}
              currentProjectId={currentProject?.id ?? null}
              initialProjects={projects}
              onOpenProject={handleOpenProject}
              onOpenCadStudio={isAdminOrOwner ? (pid) => handleOpenInCadStudio(pid) : undefined}
              onNewProject={openCreateModal}
              onProjectsChanged={() => loadProjects()}
              initialScope={tab === 'shared_projects' ? 'shared' : 'all'}
              onSessionChange={onSessionChange}
            />
          )}

          {tab === 'calendar' && (
            <CalendarPage
              session={session}
              org={org}
              projects={projects}
              onOpenProject={handleOpenProject}
              onRefreshProjects={() => loadProjects()}
            />
          )}

          {tab === 'clients' && (
            <ClientsPage
              session={session}
              org={org}
              initialProjects={projects}
              onOpenProject={handleOpenProject}
              onClientsChanged={() => {
                invalidateProjectListCache(org.id)
                loadProjects()
              }}
              onCreateQuotationWithClient={(client) => {
                setSelectedClientForNewProj(client.id)
                setSelectedClientObjForNewProj(client)
                setClientSearchTermForNewProj(client.name)
                setClientDropdownOpen(false)
                setNewProjectName('QTN NO ')
                setShowCreateModal(true)
              }}
              onNavigate={(t) => setTab(t as NavTab)}
            />
          )}

          {tab === 'client_relations' && (
            <ClientRelationsPage
              session={session}
              org={org}
              onOpenProject={handleOpenProject}
              onCreateQuotationWithClient={(client) => {
                setSelectedClientForNewProj(client.id)
                setSelectedClientObjForNewProj(client)
                setClientSearchTermForNewProj(client.name)
                setClientDropdownOpen(false)
                setNewProjectName('QTN NO ')
                setShowCreateModal(true)
              }}
              onNavigate={(t) => setTab(t as NavTab)}
            />
          )}

          {tab === 'calculator' && (
            currentProject ? (
              hasFullProjectPayload(currentProject) ? (
              <CalculatorPage
                key={`${currentProject.id}-${worksheetsLoaded ? 'full' : 'basic'}`}
                session={session}
                org={org}
                project={currentProject}
                savedProjectBaseline={savedProjectBaseline || currentProject}
                workspaceUnsaved={hasUnsavedChanges}
                wb={baseWb}
                c2cWb={c2cWb}
                isNewlyCreated={justCreatedProjectId === currentProject.id}
                onProjectUpdated={async (p) => {
                  lastLocalProjectSaveAtRef.current = Date.now()
                  try {
                    const cloned = JSON.parse(JSON.stringify(p))
                    lastSavedProjectSnapshotRef.current = cloned
                    setSavedProjectBaseline(cloned)
                  } catch {
                    lastSavedProjectSnapshotRef.current = p
                    setSavedProjectBaseline(p)
                  }
                  setHasUnsavedChanges(false)
                  setCalculatorDirty(false)
                  setCurrentProject(p)
                  setProjects((prev) => {
                    const idx = prev.findIndex((item) => item.id === p.id)
                    if (idx === -1) return [p, ...prev]
                    const next = [...prev]
                    next[idx] = { ...next[idx], ...p }
                    return next
                  })
                }}
                onSaveAsCopy={handleSaveAsCopy}
                onNavigateToSheets={(sysIdx) => {
                  if (typeof sysIdx === 'number') {
                    setDetailsSystemIdx(sysIdx)
                  }
                  handleTabSwitch('details')
                }}
                onSystemChange={(idx) => setDetailsSystemIdx(idx)}
                onDirtyChange={(d) => setCalculatorDirty(d)}
                saveTriggerRef={calculatorSaveRef}
                projectChangeCount={currentProjectNotifs.length}
                projectUnreadChangeCount={currentProjectUnreadCount}
                onOpenProjectChanges={() => {
                  setNotifFocusProjectId(currentProject.id)
                  setShowNotificationsModal(true)
                  void loadNotifications(true)
                }}
                onOpenCadStudio={isAdminOrOwner ? () => handleOpenInCadStudio(currentProject.id) : undefined}
              />
              ) : (
                <div style={{ padding: '40px 24px', display: 'flex', alignItems: 'center', gap: '10px', color: '#64748b' }}>
                  <Spinner /> Loading quotation…
                </div>
              )
            ) : (
              <div style={{ padding: '60px 20px', display: 'flex', justifyContent: 'center' }}>
                <div
                  className="card"
                  style={{
                    maxWidth: '460px',
                    width: '100%',
                    padding: '36px 28px',
                    textAlign: 'center',
                    display: 'flex',
                    flexDirection: 'column',
                    alignItems: 'center',
                    gap: '12px',
                    background: '#ffffff',
                    borderRadius: '8px',
                    boxShadow: '0 1px 3px rgba(0,0,0,0.1)',
                  }}
                >
                  <div
                    style={{
                      width: '56px',
                      height: '56px',
                      borderRadius: '50%',
                      background: '#f1f5f9',
                      display: 'flex',
                      alignItems: 'center',
                      justifyContent: 'center',
                      color: '#475569',
                      fontSize: '24px',
                    }}
                  >
                    {Icon.calc}
                  </div>
                  <h3 style={{ margin: 0, fontSize: '18px', fontWeight: 700, color: '#0f172a' }}>
                    No Quotation Project Selected
                  </h3>
                  <p style={{ margin: 0, fontSize: '13px', color: '#64748b', lineHeight: 1.5 }}>
                    You haven't created or opened any quotation projects yet. Click below to create your project and start calculating.
                  </p>
                  <button
                    type="button"
                    className="btn primary"
                    style={{ marginTop: '8px', padding: '10px 20px', fontSize: '13px', fontWeight: 600, display: 'inline-flex', alignItems: 'center', gap: '8px' }}
                    onClick={openCreateModal}
                  >
                    {Icon.plus} Create a Project
                  </button>
                </div>
              </div>
            )
          )}

          {tab === 'business' && isAdminOrOwner && (
            <BusinessProfilePage
              session={session}
              org={org}
            />
          )}

          {tab === 'staff_analytics' && isAdminOrOwner && (
            <StaffPerformancePage
              session={session}
              org={org}
              onOpenProject={handleOpenProject}
              onNavigate={(t) => handleTabSwitch(t as NavTab)}
            />
          )}

          {tab === 'order_analytics' && isAdminOrOwner && (
            <OrderProfitAnalyticsPage
              session={session}
              org={org}
              wb={baseWb}
              c2cWb={c2cWb}
              worksheetsLoaded={worksheetsLoaded}
              onOpenProject={handleOpenProject}
            />
          )}

          {tab === 'cad_drawings' && isAdminOrOwner && (
            <CadDrawingsPage
              session={session}
              orgId={org.id}
              wb={baseWb}
              projects={projects}
              savedClients={savedClients}
              remoteDrawings={remoteCadDrawings}
              refreshSeq={cadRefreshSeq}
              onOpenDrawing={(cadId, qtnId) => handleOpenInCadStudio(qtnId, cadId)}
              onOpenProject={handleOpenProject}
              onOpenNewBlankEditor={() => {
                setCadLaunchTarget({ isBlank: true, seq: Date.now() })
                handleTabSwitch('cad_studio')
              }}
              onDrawingsChanged={() => setCadRefreshSeq((v) => v + 1)}
              onRefreshRemoteDrawings={loadRemoteCadDrawings}
            />
          )}

          {tab === 'cad_studio' && isAdminOrOwner && (
            <CadLayoutPage
              session={session}
              orgId={org.id}
              wb={baseWb}
              projects={projects}
              currentProject={currentProject}
              savedClients={savedClients}
              templates={availableTemplates}
              remoteDrawings={remoteCadDrawings}
              launchTarget={cadLaunchTarget}
              onOpenProject={handleOpenProject}
              onCreateQuotationFromCad={handleCreateQuotationFromCad}
              onNavigateDrawings={() => handleTabSwitch('cad_drawings')}
              onActiveCadChange={setCurrentCadName}
              onDirtyChange={(dirty, diffs) => {
                setCadDirty(dirty)
                setCadUnsavedDiffs(diffs)
              }}
              cadSaveRef={cadSaveRef}
              cadDiscardRef={cadDiscardRef}
              onDrawingsChanged={() => setCadRefreshSeq((v) => v + 1)}
              onProjectsChanged={() => loadProjects(undefined, { silent: true })}
              sidebarHidden={sidebarCollapsedDesktop}
              onToggleSidebar={() => {
                if (window.innerWidth <= 960) setNavOpen((v) => !v)
                else setSidebarCollapsedDesktop((v) => !v)
              }}
            />
          )}

          {tab === 'order_pipeline' && canAccessOrderPipeline && (
            <OrderPipelinePage
              session={session}
              org={org}
              wb={baseWb}
              c2cWb={c2cWb}
              onOpenProject={handleOpenProject}
              onProjectsChanged={() => loadProjects()}
            />
          )}

          {tab === 'details' && isAdminOrOwner && (
            currentProject ? (
              !hasFullProjectPayload(currentProject) ? (
                <div style={{ padding: '40px 24px', display: 'flex', alignItems: 'center', gap: '10px', color: '#64748b' }}>
                  <Spinner /> Loading calculation sheets…
                </div>
              ) : (() => {
              const detailSystems = currentProject.summary?.systems
              const safeDetailIdx = Array.isArray(detailSystems) && detailSystems.length > 0
                ? Math.min(Math.max(0, detailsSystemIdx), detailSystems.length - 1)
                : 0
              const activeDetailSys = Array.isArray(detailSystems) ? detailSystems[safeDetailIdx] : undefined
              const sharedGlobalOv: Overrides = {}
              for (const k of ['Total cal!N24', 'Total cal!N25', 'Total cal!B49', '__profit_pct', '__discount_pct', '__include_installation']) {
                if (currentProject.inputs?.[k] !== undefined) sharedGlobalOv[k] = currentProject.inputs[k]
              }
              const detailOverrides = activeDetailSys
                ? (safeDetailIdx === 0
                    ? { ...(activeDetailSys.overrides || {}), ...(currentProject.inputs || {}) }
                    : { ...sharedGlobalOv, ...(activeDetailSys.overrides || {}) })
                : (currentProject.inputs || {})
              const detailFormulaOverrides = activeDetailSys
                ? (safeDetailIdx === 0
                    ? { ...(activeDetailSys.formulaOverrides || {}), ...(currentProject.formula_overrides || {}) }
                    : (activeDetailSys.formulaOverrides || {}))
                : (currentProject.formula_overrides || {})
              const detailC2COverrides = activeDetailSys
                ? (safeDetailIdx === 0
                    ? { ...(activeDetailSys.c2c_overrides || {}), ...(currentProject.summary?.c2c_overrides || {}) }
                    : (activeDetailSys.c2c_overrides || {}))
                : (currentProject.summary?.c2c_overrides || {})
              const detailC2CFormulaOverrides = activeDetailSys
                ? (safeDetailIdx === 0
                    ? { ...(activeDetailSys.c2c_formula_overrides || {}), ...(currentProject.summary?.c2c_formula_overrides || {}) }
                    : (activeDetailSys.c2c_formula_overrides || {}))
                : (currentProject.summary?.c2c_formula_overrides || {})
              const tplFormulaMap = currentProject.template_snapshot?.definition
                ? extractTemplateFormulaOverrides(currentProject.template_snapshot.definition)
                : undefined
              const detailsUnsavedDiffs = (hasUnsavedChanges && savedProjectBaseline)
                ? detectMultiSystemChanges(
                    savedProjectBaseline,
                    {
                      name: currentProject.name,
                      status: currentProject.status,
                      profitPct: currentProject.summary?.profit_pct ?? currentProject.inputs?.['__profit_pct'],
                      discountPct: currentProject.summary?.discount_pct ?? currentProject.inputs?.['__discount_pct'],
                      includeInstallation: currentProject.summary?.include_installation,
                      extraAmount: currentProject.summary?.extra_amount,
                      total: currentProject.total,
                      inputs: currentProject.inputs,
                      formulaOverrides: currentProject.formula_overrides,
                      c2cOverrides: currentProject.summary?.c2c_overrides,
                      c2cFormulaOverrides: currentProject.summary?.c2c_formula_overrides,
                      systems: detailSystems,
                    },
                    baseWb,
                  )
                : []
              return (
                <CalculationDetails
                  wb={baseWb}
                  c2cWb={c2cWb}
                  systems={detailSystems}
                  activeSystemIndex={safeDetailIdx}
                  onSelectSystem={(idx) => setDetailsSystemIdx(idx)}
                  overrides={detailOverrides}
                  formulaOverrides={detailFormulaOverrides}
                  templateFormulaOverrides={tplFormulaMap}
                  c2cOverrides={detailC2COverrides}
                  c2cFormulaOverrides={detailC2CFormulaOverrides}
                  setInput={handleSetInput}
                  setFormulaOverride={handleSetFormulaOverride}
                  onSystemInput={handleSetSystemInput}
                  onSystemFormulaOverride={handleSetSystemFormulaOverride}
                  isAdminOrOwner={isAdminOrOwner}
                  session={session}
                  org={org}
                  projectId={currentProject.id}
                  projectName={currentProject.name}
                  clientName={currentProjectClientName}
                  onSave={() => saveProjectToServer(currentProject, true)}
                  hasUnsavedChanges={hasUnsavedChanges || calculatorDirty}
                  unsavedDiffs={detailsUnsavedDiffs}
                  isSavingProject={isSavingProject}
                />
              )
            })() ) : (
              <div style={{ padding: '40px 20px', textAlign: 'center', color: '#64748b' }}>
                Please select or create a project first to view calculation sheets.
              </div>
            )
          )}

          {tab === 'approvals' && isAdminOrOwner && (
            <ApprovalsPage
              session={session}
              org={org}
              projects={projects}
              wb={baseWb}
              onOpenProject={handleOpenProject}
              onProjectsChanged={() => loadProjects()}
              onOrgUpdated={() => onOrgsChanged()}
            />
          )}

          {tab === 'settings' && isAdminOrOwner && (
            <OrganisationSettings
              session={session}
              org={org}
              onOrgUpdated={async () => {
                onOrgsChanged()
                try {
                  const list = await api.templateList(session.token, org.id)
                  setAvailableTemplates(list)
                } catch {}
                await loadProjects()
                if (currentProject?.id) {
                  try {
                    const fresh = await api.projectGet(session.token, currentProject.id)
                    setCurrentProject(fresh)
                  } catch {}
                }
              }}
            />
          )}

          {tab === 'members' && isAdminOrOwner && (
            <MembersPage
              session={session}
              org={org}
              onOrgLeave={() => onOrgsChanged()}
            />
          )}

          {tab === 'activity' && isAdminOrOwner && (
            <ActivityPage
              session={session}
              org={org}
              onOpenProject={handleOpenProject}
            />
          )}
          </Suspense>
        </main>
      </div>

      {/* ---------------------------------------------------- Create Project Modal */}
      {showCreateModal && (
        <div className="overlay" onMouseDown={() => setShowCreateModal(false)}>
          <div
            className="dialog"
            role="dialog"
            aria-label="Create New Project"
            onMouseDown={(e) => e.stopPropagation()}
            style={{ overflow: 'visible', maxWidth: 460 }}
          >
            <div className="dialog-header" style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 10 }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
                {Icon.plus}
                <h3 style={{ margin: 0 }}>Create New Project</h3>
              </div>
              <button
                type="button"
                className="btn ghost sm"
                onClick={() => setShowCreateModal(false)}
                aria-label="Close create project modal"
              >
                ✕
              </button>
            </div>
            <div className="form mt-3" style={{ overflow: 'visible' }}>
              <label>
                <span>Project Name</span>
                <input
                  type="text"
                  autoFocus
                  placeholder="e.g. QTN NO 102"
                  value={newProjectName}
                  onChange={(e) => setNewProjectName(e.target.value)}
                  onKeyDown={(e) => e.key === 'Enter' && handleCreateProject()}
                />
              </label>

              <div style={{ position: 'relative' }}>
                <label style={{ display: 'block', marginBottom: '4px' }}>
                  <span>Client / Buyer (Optional)</span>
                </label>
                <div style={{ position: 'relative', display: 'flex', alignItems: 'center' }}>
                  <input
                    type="text"
                    placeholder="Click or press ↓ to choose client..."
                    value={clientSearchTermForNewProj}
                    onClick={() => {
                      if (!clientDropdownOpen) {
                        setShowAllClients(true)
                        setClientDropdownOpen(true)
                        setHighlightedClientIndex(0)
                      }
                    }}
                    onFocus={() => {
                      if (!clientDropdownOpen) {
                        setShowAllClients(true)
                        setClientDropdownOpen(true)
                        setHighlightedClientIndex(0)
                      }
                    }}
                    onKeyDown={handleClientInputKeyDown}
                    onChange={(e) => {
                      const val = e.target.value
                      setClientSearchTermForNewProj(val)
                      setShowAllClients(false)
                      setClientDropdownOpen(true)
                      setHighlightedClientIndex(0)
                      const cleaned = cleanCopiedText(val)
                      const matched = cleaned
                        ? savedClients.find((c) => fuzzyTextMatch(c.name, cleaned))
                        : undefined
                      setSelectedClientForNewProj(matched ? matched.id : '')
                      setSelectedClientObjForNewProj(matched || null)
                    }}
                    style={{
                      width: '100%',
                      height: '38px',
                      padding: clientSearchTermForNewProj ? '0 54px 0 10px' : '0 36px 0 10px',
                      border: '1px solid #cbd5e1',
                      borderRadius: '6px',
                      background: '#ffffff',
                      fontSize: '13px',
                      fontWeight: 500,
                    }}
                  />
                  {clientSearchTermForNewProj && (
                    <button
                      type="button"
                      tabIndex={-1}
                      onClick={(e) => {
                        e.stopPropagation()
                        handleSelectClient(null)
                      }}
                      style={{
                        position: 'absolute',
                        right: '30px',
                        background: 'transparent',
                        border: 'none',
                        cursor: 'pointer',
                        padding: '4px 6px',
                        color: '#94a3b8',
                        display: 'flex',
                        alignItems: 'center',
                        justifyContent: 'center',
                        fontSize: '12px',
                        fontWeight: 700,
                      }}
                      title="Clear client selection"
                    >
                      ✕
                    </button>
                  )}
                  <button
                    type="button"
                    tabIndex={-1}
                    onClick={handleToggleClientDropdown}
                    style={{
                      position: 'absolute',
                      right: '8px',
                      background: 'transparent',
                      border: 'none',
                      cursor: 'pointer',
                      padding: '4px 6px',
                      color: '#64748b',
                      display: 'flex',
                      alignItems: 'center',
                      justifyContent: 'center',
                    }}
                    title="Toggle client list"
                  >
                    <span style={{ fontSize: '10px' }}>{clientDropdownOpen ? '▲' : '▼'}</span>
                  </button>
                </div>

                {/* Dropdown list that opens on focus or click or typing or pressing ArrowDown */}
                {clientDropdownOpen && (
                  <>
                    <div
                      style={{ position: 'fixed', inset: 0, zIndex: 110 }}
                      onClick={() => {
                        setClientDropdownOpen(false)
                        setShowAllClients(false)
                        setHighlightedClientIndex(-1)
                      }}
                    />
                    <div
                      ref={clientDropdownListRef}
                      style={{
                        position: 'absolute',
                        top: '100%',
                        left: 0,
                        right: 0,
                        zIndex: 120,
                        background: '#ffffff',
                        border: '1px solid #cbd5e1',
                        borderRadius: '6px',
                        boxShadow: '0 8px 24px rgba(15,23,42,0.16)',
                        maxHeight: '220px',
                        overflowY: 'auto',
                        marginTop: '4px',
                      }}
                    >
                      <div
                        onMouseDown={(e) => {
                          e.preventDefault()
                          handleSelectClient(null)
                        }}
                        onClick={() => handleSelectClient(null)}
                        style={{
                          padding: '8px 12px',
                          fontSize: '12px',
                          cursor: 'pointer',
                          borderBottom: '1px solid #f1f5f9',
                          color: '#64748b',
                          fontStyle: 'italic',
                        }}
                        onMouseEnter={(e) => (e.currentTarget.style.background = '#f8fafc')}
                        onMouseLeave={(e) => (e.currentTarget.style.background = 'transparent')}
                      >
                        -- None (Leave empty / enter later) --
                      </div>
                      {filteredClientsForNewProj.length === 0 ? (
                        <div style={{ padding: '10px 12px', fontSize: '12px', color: '#94a3b8' }}>
                          No clients found matching &quot;{clientSearchTermForNewProj}&quot;
                        </div>
                      ) : (
                        filteredClientsForNewProj.map((c, idx) => {
                          const isSelected = c.id === selectedClientForNewProj
                          const isHighlighted = idx === highlightedClientIndex
                          return (
                            <div
                              key={c.id}
                              onMouseDown={(e) => {
                                e.preventDefault()
                                handleSelectClient(c)
                              }}
                              onClick={() => handleSelectClient(c)}
                              onMouseEnter={() => setHighlightedClientIndex(idx)}
                              style={{
                                padding: '8px 12px',
                                cursor: 'pointer',
                                borderBottom: '1px solid #f8fafc',
                                background: isHighlighted ? '#e0e7ff' : (isSelected ? '#f1f5f9' : 'transparent'),
                                transition: 'background 0.1s ease',
                              }}
                            >
                              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                                <div style={{ fontWeight: 600, fontSize: '13px', color: isHighlighted ? '#1e1b4b' : '#0f172a' }}>{c.name}</div>
                                {isAdminOrOwner && c.profit_margin_pct !== undefined && (
                                  <span style={{ fontSize: '10px', background: '#f0fdf4', color: '#166534', border: '1px solid #bbf7d0', padding: '1px 5px', borderRadius: '3px', fontWeight: 700 }}>
                                    {c.profit_margin_pct}% Margin
                                  </span>
                                )}
                              </div>
                              {(c.gst || c.kind_att || c.contact) && (
                                <div style={{ fontSize: '11px', color: isHighlighted ? '#4338ca' : '#64748b', marginTop: '2px' }}>
                                  {c.gst ? `GST: ${c.gst}` : ''}
                                  {c.gst && (c.kind_att || c.contact) ? ' · ' : ''}
                                  {c.kind_att ? `Att: ${c.kind_att}` : ''}
                                  {c.contact ? ` (${c.contact})` : ''}
                                </div>
                              )}
                            </div>
                          )
                        })
                      )}
                    </div>
                  </>
                )}
                {(() => {
                  const previewClient = selectedClientObjForNewProj || (selectedClientForNewProj ? savedClients.find((c) => c.id === selectedClientForNewProj) : undefined)
                  if (!previewClient) return null
                  const instYes = previewClient.default_include_installation !== false
                  return (
                    <div
                      style={{
                        marginTop: '6px',
                        fontSize: '11px',
                        color: '#475569',
                        display: 'flex',
                        alignItems: 'center',
                        gap: '8px',
                        flexWrap: 'wrap',
                      }}
                    >
                      <span>Auto defaults:</span>
                      <span
                        style={{
                          padding: '1px 7px',
                          borderRadius: '999px',
                          fontWeight: 700,
                          background: instYes ? '#f0f9ff' : '#fef2f2',
                          color: instYes ? '#0369a1' : '#b91c1c',
                          border: instYes ? '1px solid #bae6fd' : '1px solid #fecaca',
                        }}
                      >
                        Installation: {instYes ? 'Yes' : 'No'}
                      </span>
                      <span style={{ color: '#64748b' }}>
                        PDF: {previewClient.default_quotation_mode === 'unit_wise' ? 'Individual' : 'System-Wise'}
                      </span>
                    </div>
                  )
                })()}
              </div>
            </div>
            <div className="dialog-actions mt-4" style={{ flexDirection: 'column', alignItems: 'stretch', gap: 6 }}>
              <div style={{ display: 'flex', justifyContent: 'flex-end', gap: 8 }}>
                <button className="btn ghost" onClick={() => setShowCreateModal(false)}>
                  Cancel
                </button>
                <button
                  className="btn primary"
                  disabled={creating || !newProjectName.trim()}
                  onClick={handleCreateProject}
                  title={
                    creating
                      ? 'Creating project…'
                      : !newProjectName.trim()
                        ? 'Disabled: Enter a Quotation / Project Name first'
                        : 'Create new quotation project'
                  }
                >
                  {creating ? <Spinner size={16} /> : 'Create Project'}
                </button>
              </div>
              {!newProjectName.trim() && (
                <div className="disabled-hint" style={{ justifyContent: 'flex-end' }}>
                  Enter a Project Name above to enable Create Project
                </div>
              )}
            </div>
          </div>
        </div>
      )}

      {/* ---------------------------------------------------- My Profile Modal */}
      {showProfileModal && (
        <div className="overlay" onMouseDown={() => { if (!session.must_change_password) setShowProfileModal(false) }}>
          <div className="dialog" role="dialog" onMouseDown={(e) => e.stopPropagation()} style={{ maxWidth: 460 }}>
            <div className="dialog-header">
              <div className="avatar md" style={{ background: '#1e3a8a', color: '#fff', fontWeight: 800 }}>
                {(session?.username?.[0] || 'U').toUpperCase()}
              </div>
              <div style={{ marginLeft: 6 }}>
                <h3 style={{ margin: 0 }}>{session.must_change_password ? 'Security: Set Permanent Password' : 'My Profile & Security'}</h3>
              </div>
            </div>

            {session.must_change_password && (
              <div style={{ padding: '10px 12px', background: '#fef2f2', border: '1px solid #fecaca', borderRadius: 6, marginTop: 12 }}>
                <div className="font-bold text-sm" style={{ color: '#b91c1c' }}>Temporary Password Detected</div>
                <div className="tiny" style={{ color: '#991b1b', marginTop: 2 }}>
                  For account security, you must set a permanent password (minimum 10 characters) before continuing.
                </div>
              </div>
            )}

            <form onSubmit={handleUpdateProfile} className="form mt-3">
              <label>
                <span>Username</span>
                <input
                  type="text"
                  value={profileUsername}
                  onChange={(e) => setProfileUsername(e.target.value)}
                  placeholder="Enter your username"
                  autoFocus={!session.must_change_password}
                  required
                />
              </label>

              <label>
                <span>Email Address</span>
                <input
                  type="email"
                  value={profileEmail}
                  onChange={(e) => setProfileEmail(e.target.value)}
                  placeholder="e.g. user@myriadstoragesystem.com"
                />
                <span className="tiny muted block mt-1" style={{ fontSize: 11 }}>
                  Your email address for quotation communication and notifications.
                </span>
              </label>

              {newPassword.length > 0 && !session.must_change_password && (
                <label>
                  <span>Current Password <strong style={{ color: '#dc2626' }}>*</strong></span>
                  <input
                    type="password"
                    value={currentPassword}
                    onChange={(e) => setCurrentPassword(e.target.value)}
                    placeholder="Enter current password to verify"
                    autoComplete="current-password"
                    required
                  />
                </label>
              )}

              <label>
                <span>{session.must_change_password ? 'New Permanent Password (min. 10 mixed characters)' : 'New Password (min. 10 characters, mixed upper/lower & numbers)'}</span>
                <input
                  type="password"
                  value={newPassword}
                  onChange={(e) => setNewPassword(e.target.value)}
                  placeholder={session.must_change_password ? 'Enter min. 10 mixed characters' : 'Leave empty to keep existing password'}
                  autoComplete="new-password"
                  autoFocus={Boolean(session.must_change_password)}
                  required={Boolean(session.must_change_password)}
                />
              </label>

              {newPassword.length > 0 && (
                <label>
                  <span>Confirm New Password</span>
                  <input
                    type="password"
                    value={confirmPassword}
                    onChange={(e) => setConfirmPassword(e.target.value)}
                    placeholder="Re-type new password"
                    autoComplete="new-password"
                    required
                  />
                </label>
              )}

              <div className="dialog-actions mt-3">
                {!session.must_change_password && (
                  <button type="button" className="btn ghost" onClick={() => setShowProfileModal(false)}>
                    Cancel
                  </button>
                )}
                <button type="submit" className="btn primary" disabled={updatingProfile} style={session.must_change_password ? { width: '100%' } : undefined}>
                  {updatingProfile ? <Spinner size={16} /> : (session.must_change_password ? 'Set Password & Enter' : 'Save Profile')}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
      {/* Quotation Reminders & Alarms Modal */}
      {showDueReminderModal && (() => {
        const showingTeamTab = isAdminOrOwner && reminderModalTab === 'team'
        const modalReminders = showingTeamTab ? teamOtherRemindersList : dueReminders
        return (
        <div className="overlay" onMouseDown={() => setShowDueReminderModal(false)}>
          <div className="dialog" role="dialog" onMouseDown={(e) => e.stopPropagation()} style={{ maxWidth: 580 }}>
            <div className="dialog-header" style={{ justifyContent: 'space-between', alignItems: 'center', gap: 12 }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
                <div className="avatar md" style={{ background: '#fef3c7', color: '#b45309', fontWeight: 800 }}>🔔</div>
                <div>
                  <h3 style={{ margin: 0, fontSize: 16 }}>Quotation Follow-up Reminders &amp; Alarms</h3>
                  <p className="tiny muted" style={{ margin: 0 }}>
                    {showingTeamTab
                      ? `${teamOtherRemindersList.length} active reminder(s) set by other team members (no popup on your screen)`
                      : dueReminders.length > 0
                        ? `You have ${dueReminders.length} personal follow-up reminder(s)`
                        : 'No active personal quotation reminders'}
                  </p>
                </div>
              </div>
              <button
                type="button"
                className="btn ghost sm"
                style={{ fontSize: 11.5, borderRadius: 8 }}
                onClick={() => {
                  setShowDueReminderModal(false)
                  setTab('calendar')
                }}
              >
                Open Calendar
              </button>
            </div>
            {isAdminOrOwner && (
              <div style={{ display: 'flex', gap: 6, padding: '8px 18px', background: '#f8fafc', borderBottom: '1px solid #e2e8f0' }}>
                <button
                  type="button"
                  className={`status-tab ${reminderModalTab === 'mine' ? 'active' : ''}`}
                  onClick={() => setReminderModalTab('mine')}
                  style={{ borderRadius: 8, padding: '4px 10px', fontSize: 12 }}
                >
                  My Reminders ({dueReminders.length})
                </button>
                <button
                  type="button"
                  className={`status-tab ${reminderModalTab === 'team' ? 'active' : ''}`}
                  onClick={() => setReminderModalTab('team')}
                  style={{ borderRadius: 8, padding: '4px 10px', fontSize: 12 }}
                >
                  Team Reminders ({teamOtherRemindersList.length})
                </button>
              </div>
            )}
            <div className="dialog-body" style={{ maxHeight: '380px', overflowY: 'auto', padding: '14px 18px', display: 'flex', flexDirection: 'column', gap: 10 }}>
              {modalReminders.length === 0 ? (
                <div style={{ padding: '30px 20px', textAlign: 'center', color: '#64748b', fontSize: '13px' }}>
                  {showingTeamTab
                    ? 'No active reminders created by other team members.'
                    : 'No active personal reminders. Set a reminder from any quotation using the 🔔 Reminder button!'}
                </div>
              ) : modalReminders.map((p) => {
                  const clientName = p.summary?.client_info?.buyer_name || ''
                  const qtnNo = p.summary?.client_info?.qtn_no || ''
                  const rem = p.summary?.reminder
                  const creator = getReminderCreator(p)
                  const isOverdue = rem && new Date(rem.date).getTime() < Date.now()

                  return (
                    <div
                      key={p.id}
                      style={{
                        background: '#f8fafc',
                        border: '1px solid #e2e8f0',
                        borderRadius: 10,
                        padding: '10px 14px',
                        display: 'flex',
                        flexDirection: 'column',
                        gap: 6,
                      }}
                    >
                      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start' }}>
                        <div>
                          <strong style={{ fontSize: '13px', color: '#0f172a' }}>{p.name}</strong>
                          {qtnNo && <span className="tiny font-mono text-muted" style={{ marginLeft: 6, fontSize: '10.5px' }}>({qtnNo})</span>}
                          {creator.username && (
                            <span
                              className="chip sm"
                              style={{
                                marginLeft: 6,
                                background: '#eef2ff',
                                color: '#3730a3',
                                fontSize: '10px',
                                fontWeight: 700,
                                borderRadius: 6,
                              }}
                            >
                              @{creator.username}
                            </span>
                          )}
                          {clientName && (
                            <div style={{ fontSize: '11.5px', color: '#475569', marginTop: 1 }}>
                              🏢 {clientName}
                            </div>
                          )}
                          {rem?.date && (
                            <div style={{ fontSize: '11.5px', color: isOverdue ? '#b91c1c' : '#b45309', fontWeight: 700, marginTop: 3 }}>
                              ⏰ Alarm: {new Date(rem.date).toLocaleDateString('en-IN', { month: 'short', day: 'numeric', year: 'numeric' })} at {new Date(rem.date).toLocaleTimeString('en-IN', { hour: '2-digit', minute: '2-digit' })}
                            </div>
                          )}
                        </div>
                        <span
                          className="chip sm"
                          style={{
                            background: isOverdue ? '#fee2e2' : '#fef3c7',
                            color: isOverdue ? '#b91c1c' : '#92400e',
                            fontWeight: 700,
                            fontSize: '10px',
                          }}
                        >
                          {isOverdue ? 'Overdue' : 'Scheduled'}
                        </span>
                      </div>

                    {rem?.note && (
                      <div style={{ fontSize: '12px', color: '#334155', background: '#ffffff', padding: '5px 8px', borderRadius: 4, border: '1px solid #f1f5f9' }}>
                        📌 <em>{rem.note}</em>
                      </div>
                    )}

                    {reschedulingProjectId === p.id ? (
                      <div
                        style={{
                          marginTop: 8,
                          padding: '10px 12px',
                          background: '#ffffff',
                          border: '1.5px solid #f59e0b',
                          borderRadius: 6,
                          display: 'flex',
                          flexDirection: 'column',
                          gap: 8,
                          boxShadow: '0 2px 6px rgba(245, 158, 11, 0.12)',
                        }}
                      >
                        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                          <span style={{ fontSize: '11px', fontWeight: 800, color: '#92400e' }}>
                            📅 Set Custom Date &amp; Time for Alarm:
                          </span>
                        </div>

                        {/* Quick Presets */}
                        <div style={{ display: 'flex', gap: 4, flexWrap: 'wrap' }}>
                          {[
                            { label: 'Tomorrow 10 AM', days: 1, hour: 10, min: 0 },
                            { label: 'Tomorrow 3 PM', days: 1, hour: 15, min: 0 },
                            { label: 'In 2 Days', days: 2, hour: 10, min: 0 },
                            { label: 'Next Week', days: 7, hour: 10, min: 0 },
                            { label: 'In 3 Hours', hoursOffset: 3 },
                          ].map((preset) => (
                            <button
                              key={preset.label}
                              type="button"
                              className="btn ghost xs"
                              style={{ fontSize: '10px', padding: '2px 6px', fontWeight: 600, borderColor: '#cbd5e1' }}
                              onClick={() => {
                                const d = new Date()
                                if (preset.hoursOffset) {
                                  d.setHours(d.getHours() + preset.hoursOffset)
                                } else {
                                  d.setDate(d.getDate() + (preset.days || 1))
                                  d.setHours(preset.hour ?? 10, preset.min ?? 0, 0, 0)
                                }
                                setRescheduleDateTimeInput(formatDateTimeForInput(d))
                              }}
                            >
                              ⏰ {preset.label}
                            </button>
                          ))}
                        </div>

                        {/* Exact Date & Time Picker */}
                        <div style={{ display: 'grid', gridTemplateColumns: '1fr', gap: 6 }}>
                          <div>
                            <label className="tiny text-muted font-bold" style={{ display: 'block', marginBottom: 2 }}>
                              Date &amp; Time (Alarm)
                            </label>
                            <input
                              type="datetime-local"
                              value={rescheduleDateTimeInput}
                              onChange={(e) => setRescheduleDateTimeInput(e.target.value)}
                              style={{
                                width: '100%',
                                padding: '6px 8px',
                                fontSize: '12px',
                                border: '1px solid #cbd5e1',
                                borderRadius: 4,
                                fontWeight: 700,
                                color: '#0f172a',
                              }}
                            />
                          </div>
                          <div>
                            <label className="tiny text-muted font-bold" style={{ display: 'block', marginBottom: 2 }}>
                              Note / Action Item
                            </label>
                            <input
                              type="text"
                              value={rescheduleNoteInput}
                              onChange={(e) => setRescheduleNoteInput(e.target.value)}
                              placeholder="e.g. Call client regarding quotation PO"
                              style={{
                                width: '100%',
                                padding: '6px 8px',
                                fontSize: '11.5px',
                                border: '1px solid #cbd5e1',
                                borderRadius: 4,
                              }}
                            />
                          </div>
                        </div>

                        <div style={{ display: 'flex', justifyContent: 'flex-end', gap: 6, marginTop: 2 }}>
                          <button
                            type="button"
                            className="btn ghost sm"
                            style={{ fontSize: '11px', padding: '3px 8px' }}
                            onClick={() => setReschedulingProjectId(null)}
                          >
                            Cancel
                          </button>
                          <button
                            type="button"
                            className="btn primary sm"
                            style={{ fontSize: '11px', padding: '3px 12px', fontWeight: 700 }}
                            onClick={() => handleRescheduleReminder(p, rescheduleDateTimeInput, rescheduleNoteInput)}
                          >
                            ✓ Save &amp; Extend Alarm
                          </button>
                        </div>
                      </div>
                    ) : (
                      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 6, marginTop: 4 }}>
                        <div style={{ display: 'flex', gap: 4 }}>
                          <button
                            type="button"
                            className="btn ghost sm"
                            style={{
                              fontSize: '11px',
                              padding: '3px 8px',
                              color: '#92400e',
                              borderColor: '#fcd34d',
                              background: '#fffbeb',
                              fontWeight: 700,
                            }}
                            onClick={() => {
                              setReschedulingProjectId(p.id)
                              const curr = p.summary?.reminder?.date ? new Date(p.summary.reminder.date) : new Date()
                              const initial = curr.getTime() < Date.now() ? new Date(Date.now() + 86400000) : curr
                              setRescheduleDateTimeInput(formatDateTimeForInput(initial))
                              setRescheduleNoteInput(p.summary?.reminder?.note || '')
                            }}
                            title="Extend with custom date and time as you wish"
                          >
                            📅 Extend Date &amp; Time
                          </button>
                          <button
                            type="button"
                            className="btn ghost sm"
                            style={{ fontSize: '11px', padding: '3px 8px' }}
                            onClick={() => handleSnoozeReminder(p, 1)}
                            title="Quick snooze 1 day"
                          >
                            +1d
                          </button>
                        </div>
                        <div style={{ display: 'flex', gap: 6 }}>
                          <button
                            type="button"
                            className="btn ghost sm"
                            style={{ fontSize: '11px', padding: '3px 8px', color: '#64748b' }}
                            onClick={() => handleDismissReminder(p)}
                            title="Mark reminder as completed/dismissed"
                          >
                            Dismiss
                          </button>
                          <button
                            type="button"
                            className="btn primary sm"
                            style={{ fontSize: '11px', padding: '3px 10px' }}
                            onClick={() => {
                              setShowDueReminderModal(false)
                              handleOpenProject(p.id)
                            }}
                          >
                            Open Quotation →
                          </button>
                        </div>
                      </div>
                    )}
                  </div>
                )
              })}
            </div>
            <div className="dialog-footer" style={{ display: 'flex', justifyContent: 'flex-end', padding: '10px 18px', background: '#f8fafc', borderTop: '1px solid #e2e8f0' }}>
              <button
                type="button"
                className="btn ghost sm"
                onClick={() => setShowDueReminderModal(false)}
              >
                Close
              </button>
            </div>
          </div>
        </div>
        )
      })()}

          {showWorkspaceUnsavedModal && (
        <div className="overlay" onMouseDown={() => setShowWorkspaceUnsavedModal(false)}>
          <div className="dialog" role="dialog" onMouseDown={(e) => e.stopPropagation()} style={{ maxWidth: 420 }}>
            <div className="dialog-header" style={{ background: '#ffffff', borderBottom: '1px solid #e2e8f0' }}>
              <div>
                <h3 style={{ margin: 0, fontSize: 15, color: '#0f172a' }}>Unsaved Changes</h3>
                <p className="tiny muted" style={{ margin: '2px 0 0 0' }}>Save changes before leaving?</p>
              </div>
              <button type="button" className="btn ghost xs" onClick={() => { setShowWorkspaceUnsavedModal(false); setPendingTab(null) }}>✕</button>
            </div>
            <div className="dialog-body" style={{ padding: '14px 18px', color: '#475569', fontSize: 13, lineHeight: 1.5 }}>
              {tab === 'cad_studio'
                ? 'You have unsaved changes in this CAD drawing. Leaving without saving will discard those unsaved edits.'
                : 'You have unsaved edits in this calculation. Leaving without saving will discard those edits.'}
              {tab === 'cad_studio' && cadUnsavedDiffs.length > 0 && (
                <div style={{ marginTop: 10, maxHeight: 150, overflowY: 'auto', border: '1px solid #e2e8f0', borderRadius: 6, background: '#f8fafc', padding: '6px 10px', fontSize: 11.5 }}>
                  {cadUnsavedDiffs.map((d) => (
                    <div key={d.key} style={{ padding: '2px 0', borderBottom: '1px solid #eef2f7' }}>
                      <strong>{d.label}:</strong> <span className="muted">{String(d.oldVal)}</span> → <strong>{String(d.newVal)}</strong>
                    </div>
                  ))}
                </div>
              )}
            </div>
            <div className="dialog-footer" style={{ display: 'flex', justifyContent: 'flex-end', gap: 8, padding: '12px 18px', background: '#ffffff', borderTop: '1px solid #e2e8f0' }}>
              <button
                type="button"
                className="btn ghost sm"
                onClick={() => {
                  setShowWorkspaceUnsavedModal(false)
                  setPendingTab(null)
                }}
              >
                Cancel
              </button>
              <button
                type="button"
                className="btn ghost sm"
                style={{ border: '1px solid #cbd5e1', color: '#334155' }}
                onClick={() => {
                  if (tab === 'cad_studio') {
                    cadDiscardRef.current?.()
                    setCadDirty(false)
                    setCadUnsavedDiffs([])
                  } else if (tab === 'details' && lastSavedProjectSnapshotRef.current) {
                    const reverted = JSON.parse(JSON.stringify(lastSavedProjectSnapshotRef.current))
                    setCurrentProject(reverted)
                    baseWb.setOverrides(reverted.inputs || {})
                    baseWb.setFormulaOverrides(reverted.formula_overrides || {})
                    setHasUnsavedChanges(false)
                  }
                  setCalculatorDirty(false)
                  setShowWorkspaceUnsavedModal(false)
                  if (pendingTab) {
                    setTab(pendingTab)
                    setPendingTab(null)
                    setNavOpen(false)
                  }
                }}
              >
                Leave Without Saving
              </button>
              <button
                type="button"
                className="btn primary sm"
                onClick={async () => {
                  if (tab === 'cad_studio' && cadSaveRef.current) {
                    const ok = await cadSaveRef.current()
                    if (ok) {
                      setCadDirty(false)
                      setShowWorkspaceUnsavedModal(false)
                      if (pendingTab) {
                        setTab(pendingTab)
                        setPendingTab(null)
                        setNavOpen(false)
                      }
                    }
                  } else if (tab === 'details' && currentProject) {
                    const ok = await saveProjectToServer(currentProject, true)
                    if (ok) {
                      setShowWorkspaceUnsavedModal(false)
                      if (pendingTab) {
                        setTab(pendingTab)
                        setPendingTab(null)
                        setNavOpen(false)
                      }
                    }
                  } else if (calculatorSaveRef.current) {
                    const ok = await calculatorSaveRef.current()
                    if (ok) {
                      setCalculatorDirty(false)
                      setShowWorkspaceUnsavedModal(false)
                      if (pendingTab) {
                        setTab(pendingTab)
                        setPendingTab(null)
                        setNavOpen(false)
                      }
                    }
                  } else {
                    setCalculatorDirty(false)
                    setShowWorkspaceUnsavedModal(false)
                    if (pendingTab) {
                      setTab(pendingTab)
                      setPendingTab(null)
                      setNavOpen(false)
                    }
                  }
                }}
              >
                💾 Save & Leave
              </button>
            </div>
          </div>
        </div>
      )}

      <NotificationsModal
        open={showNotificationsModal}
        loading={notifLoading}
        items={notifications}
        seenAt={notifSeenAt}
        dismissedIds={notifDismissedIds}
        isFloorOperator={isFloorOperator}
        userRole={org.role}
        focusProjectId={notifFocusProjectId}
        focusProjectName={currentProject?.id === notifFocusProjectId ? currentProject?.name : undefined}
        onClearFocusProject={() => setNotifFocusProjectId(null)}
        onRefresh={() => loadNotifications(true)}
        onMarkAllRead={handleMarkAllNotificationsRead}
        onMarkOneRead={handleMarkOneNotificationRead}
        onDeleteOne={handleDeleteOneNotification}
        onDeleteAll={handleDeleteAllNotifications}
        onSelectNotification={handleSelectNotification}
        onClose={() => {
          setShowNotificationsModal(false)
          setNotifFocusProjectId(null)
        }}
      />

      {/* ---------------------------------------------------- Active Quotation Lock Block Modal */}
      {openLockBlockModal && (
        <div className="overlay" style={{ zIndex: 10000 }} onMouseDown={() => setOpenLockBlockModal(null)}>
          <div className="dialog" role="dialog" onMouseDown={(e) => e.stopPropagation()} style={{ maxWidth: 440, width: '92vw' }}>
            <div className="dialog-header">
              <span style={{ fontSize: 18 }}>🔒</span>
              <h3 style={{ margin: 0 }}>Quotation Currently Open</h3>
            </div>
            <div style={{ fontSize: 13.5, color: '#334155', lineHeight: 1.55, marginTop: 10 }}>
              <strong>{openLockBlockModal.projectName}</strong> is currently open by{' '}
              <span
                style={{
                  display: 'inline-block',
                  fontWeight: 700,
                  color: '#991b1b',
                  background: '#fef2f2',
                  border: '1px solid #fecaca',
                  padding: '1px 7px',
                  borderRadius: 4,
                }}
              >
                @{openLockBlockModal.lockedBy}
              </span>
              .
              <div style={{ marginTop: 8, color: '#475569', fontSize: 12.5 }}>
                Nobody else can open, edit, archive, or delete this quotation until they close or leave it.
              </div>
            </div>
            <div className="dialog-footer" style={{ marginTop: 16 }}>
              <button
                type="button"
                className="btn primary sm"
                onClick={() => setOpenLockBlockModal(null)}
              >
                Got it
              </button>
            </div>
          </div>
        </div>
      )}
</div>
  )
}
