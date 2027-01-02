import { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import { ActivityItem, api, Project, Session, Template } from '../../lib/api'
import { SavedClient } from '../../lib/clientDirectory'
import { MYRIAD_EMBLEM_DATA_URL } from '../../assets/companyAssets'
import {
  cadDrawingTitle,
  cadSetCount,
  cadSetSummary,
  cadScheduleRows,
  cadWatermarkRect,
  ACI_DARK,
  ACI_LIGHT,
  AisleGapMode,
  autoOptimizeBestMaxFiles,
  buildCompactorDxfString,
  buildMultiSystemCompactorDxfString,
  buildSharedRoomCompactorDxfString,
  buildQtnSystemOverridesFromCad,
  CadSketchEntity,
  CadSheetBorderRect,
  CadTableOverrides,
  CadViewOffsets,
  checkSharedRoomSystemOverlaps,
  CompactorCadParams,
  CompactorCadResult,
  computePillarZonePresets,
  DoorSpec,
  DoorSwing,
  DoorWall,
  EndUnitPref,
  extractQtnSpecsForCad,
  findBestBayScenarios,
  findLargestRemainingRoomRect,
  solveBaysForCountAndWidth,
  getDefaultTechSpecLines,
  getDoorClearDepth,
  getDoorSwingZone,
  resolveDxfTextFontStyle,
  getDxfRoomOrigin,
  OrientationPref,
  parseDxfEntities,
  PillarSpec,
  placeCompactorInDraggedArea,
  RoomZoneRect,
  SidePref,
  solveCompactorCadLayouts,
} from '../../lib/cadLayoutEngine'
import {
  applyOrthoConstraint,
  AreaAnchorSide,
  CadHitPart,
  CadViewKey,
  collectSnapPoints,
  findNearestSnap,
  getCadSheetLayoutCoords,
  hitTestCadPart,
  hitTestCadSheetBorderEdge,
  hitTestCadViewBox,
  hitTestSketchEntity,
  moveSketchEntity,
  parseRoomAndAreaCommand,
  pointAlongDirection,
  SheetBorderDragMode,
  SnapPoint,
} from '../../lib/cadSketchHelpers'
import { extractRoomLayoutWithGemini, loadCadGeminiKey, saveCadGeminiKey } from '../../lib/cadAiExtractor'
import { downloadCadPdf, formatPlanLayoutFileBase } from '../../lib/cadPdfExport'
import {
  ActiveCadSessionState,
  buildCadFingerprint,
  buildCopiedCadSnapshot,
  buildRevisedCadSnapshot,
  CadComparableState,
  CadSystemState,
  clearActiveCadSession,
  detectCadUnsavedDiffs,
  findLocalCadForProject,
  getLastConsumedCadLaunchSeq,
  loadActiveCadSession,
  loadLocalSavedCad,
  markCadLaunchSeqConsumed,
  rotateCadSystemState,
  saveActiveCadSession,
  saveLocalSavedCad,
  SavedCadSnapshot,
  subscribeCadLocalChanges,
  upsertLocalSavedCad,
} from '../../lib/cadStorage'
import { useOrgSync } from '../../lib/orgSync'
import { buildOfficialQtnNo, parseRevision, type ValueChange } from '../../lib/revision'
import { Overrides, Workbook } from '../../lib/engine'
import { timeAgo } from '../../lib/format'
import { useUI } from '../ui'

interface Props {
  session: Session
  orgId?: string
  wb?: Workbook | null
  projects: Project[]
  currentProject: Project | null
  savedClients?: SavedClient[]
  templates?: Template[]
  remoteDrawings?: SavedCadSnapshot[]
  launchTarget?: { projectId?: string; cadId?: string; isBlank?: boolean; seq: number } | null
  onOpenProject?: (projectId: string) => void
  onNavigateDrawings?: () => void
  onActiveCadChange?: (name: string | null) => void
  onDirtyChange?: (dirty: boolean, diffs: ValueChange[]) => void
  cadSaveRef?: { current: (() => Promise<boolean>) | null }
  cadDiscardRef?: { current: (() => void) | null }
  onDrawingsChanged?: () => void
  onProjectsChanged?: () => void | Promise<void>
  onCreateQuotationFromCad?: (payload: {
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
  }) => Promise<Project | null>
  sidebarHidden?: boolean
  onToggleSidebar?: () => void
}

type CamMode = 'full' | 'plan' | 'elev' | 'iso' | 'table'

const parseNum = (val: string, fallback: number): number => {
  const trimmed = String(val ?? '').trim()
  if (trimmed === '') return fallback
  const n = Number(trimmed)
  return Number.isFinite(n) ? n : fallback
}

const parseNonNeg = (val: string, fallback: number): number => Math.max(0, parseNum(val, fallback))

function createDefaultSystemState(index = 0, name?: string): CadSystemState {
  return {
    systemName: name || `System ${String.fromCharCode(65 + index)}`,
    roomX: '',
    roomY: '',
    roomH: '',
    systemHeightMm: '2200',
    topClearMm: '40',
    baseTrackMm: '160',
    totalWidthInput: '2745',
    doors: [],
    pillars: [],
    autoBays: false,
    allowedBays: [1170, 915, 750],
    manualBayWidths: ['915', '915', '915'],
    autoUnits: false,
    includeStartSffu: true,
    orientationPref: 'horizontal',
    aisleSidePref: 'start',
    aisleGapMode: 'auto',
    splitParts: '1',
    splitAtPillarAsDffu: false,
    usePostPillarSpace: false,
    maxBaysPref: '6',
    handleSidePref: 'auto',
    handleDepthMm: '200',
    handleGapMm: '600',
    backGapMm: '100',
    sffuDepth: '330',
    dfmuDepth: '610',
    sfmuDepth: '475',
    endUnitPref: 'sfmu',
    manualDfmuQty: '3',
    compartmentsPref: '5',
    walkingMm: '900',
    trackCount: '2',
    trackSideOffset: '400',
    selectedRankIdx: 0,
  }
}

function buildParamsForSystem(
  sys: CadSystemState,
  clientName: string,
  dwgNo: string,
  drawingName = '',
): CompactorCadParams {
  const doors: DoorSpec[] = (sys.doors || []).map((d) => ({
    wall: d.wall,
    swing: d.swing,
    hingeSide: d.hingeSide,
    offset: parseNonNeg(d.offset, 0),
    width: Math.max(300, parseNum(d.width, 900)),
    gap: parseNonNeg(d.gap, 0),
  }))

  const pillars: PillarSpec[] = (sys.pillars || []).map((p, idx) => ({
    x: parseNonNeg(p.x, 0),
    y: parseNonNeg(p.y, 0),
    w: Math.max(50, parseNum(p.w, 300)),
    h: Math.max(50, parseNum(p.h, 300)),
    label: (p.label || `P${idx + 1}`).trim(),
  }))

  const bayWidths = (sys.manualBayWidths.length > 0 ? sys.manualBayWidths : ['915'])
    .map((b) => Math.max(300, Math.round(parseNum(b, 915))))

  const compRaw = sys.compartmentsPref.trim().toLowerCase()
  const compartmentsPref: 'auto' | number =
    compRaw === '' || compRaw === 'auto'
      ? 'auto'
      : Math.max(1, Math.min(20, Math.round(parseNum(compRaw, 5))))

  const directSysH = parseNonNeg(sys.systemHeightMm, 0)
  const rawRoomH = parseNonNeg(sys.roomH, 0)

  return {
    roomX: parseNonNeg(sys.roomX, 0),
    roomY: parseNonNeg(sys.roomY, 0),
    roomH: rawRoomH > 0 ? rawRoomH : (directSysH > 0 ? 0 : 2240),
    roomPolygon: sys.roomPolygon,
    zoneRect: sys.zoneRect,
    zoneUnplaced: Boolean(sys.zoneUnplaced),
    systemHeightMm: directSysH > 0 ? directSysH : undefined,
    topClearMm: parseNonNeg(sys.topClearMm, 40),
    baseTrackMm: parseNonNeg(sys.baseTrackMm, 160),
    systemLabel: sys.systemName?.trim() || '',
    setCount: cadSetCount(sys.setCount),
    doors,
    pillars,
    allowedBays: sys.allowedBays.length > 0 ? sys.allowedBays : [1170, 915, 750],
    autoBays: sys.autoBays,
    manualBayWidths: bayWidths,
    autoUnits: sys.autoUnits,
    includeStartSffu: sys.includeStartSffu,
    orientationPref: sys.orientationPref,
    aisleSidePref: sys.aisleSidePref,
    aisleGapMode: sys.aisleGapMode || 'auto',
    splitParts: Math.max(1, Math.min(8, Math.round(parseNum(sys.splitParts || '1', 1)))),
    splitAtPillarAsDffu: Boolean(sys.splitAtPillarAsDffu),
    usePostPillarSpace: Boolean(sys.usePostPillarSpace),
    maxBaysPref: Math.max(1, Math.min(16, Math.round(parseNum(sys.maxBaysPref || '6', 6)))),
    handleSidePref: sys.handleSidePref,
    handleDepthMm: Math.max(0, parseNum(sys.handleDepthMm, 200)),
    handleAfterMm: Math.max(0, parseNum(sys.handleGapMm, 600)),
    handleGapMm: Math.max(0, parseNum(sys.handleDepthMm, 200)) + Math.max(0, parseNum(sys.handleGapMm, 600)),
    backGapMm: Math.max(0, parseNum(sys.backGapMm, 100)),
    sffuDepth: Math.max(150, parseNum(sys.sffuDepth, 330)),
    dfmuDepth: Math.max(200, parseNum(sys.dfmuDepth, 610)),
    sfmuDepth: Math.max(150, parseNum(sys.sfmuDepth, 475)),
    unitFaceDepths: sys.unitFaceDepths,
    unitTextSizes: sys.unitTextSizes,
    planLabelSizeMm: sys.planLabelSizeMm && Number(sys.planLabelSizeMm) >= 30 ? Math.min(260, Math.round(Number(sys.planLabelSizeMm))) : undefined,
    endUnitPref: sys.endUnitPref,
    manualDfmuQty: Math.max(0, Math.round(parseNum(sys.manualDfmuQty, 3))),
    compartmentsPref,
    walkingMm: Math.max(300, parseNum(sys.walkingMm, 900)),
    trackCount: Math.max(1, Math.min(10, Math.round(parseNum(sys.trackCount, 2)))),
    trackSideOffset: Math.max(50, parseNum(sys.trackSideOffset, 400)),
    trackBarWidthMm: Math.max(10, Math.min(120, Math.round(parseNum(sys.trackBarWidthMm || '28', 28)))),
    trackLengthExtraMm: Math.max(-2000, Math.min(5000, Math.round(parseNum(sys.trackLengthExtraMm || '0', 0)))),
    dashedElevation: sys.dashedElevation,
    clientName: clientName.trim(),
    dwgNo: dwgNo.trim(),
    drawingName: drawingName.trim(),
    sketchEntities: sys.sketchEntities,
    extraNotes: sys.extraNotes,
    viewOffsets: sys.viewOffsets,
    tableOverrides: sys.tableOverrides,
  }
}

export function CadLayoutPage({
  session,
  orgId,
  wb,
  projects,
  currentProject,
  savedClients = [],
  templates = [],
  remoteDrawings = [],
  launchTarget = null,
  onOpenProject,
  onNavigateDrawings,
  onActiveCadChange,
  onDirtyChange,
  cadSaveRef,
  cadDiscardRef,
  onDrawingsChanged,
  onProjectsChanged,
  onCreateQuotationFromCad,
  sidebarHidden = false,
  onToggleSidebar,
}: Props) {
  const { toast, confirm } = useUI()
  const resolvedOrgId = orgId || currentProject?.org_id || projects[0]?.org_id || 'default'
  const [controlsHidden, setControlsHidden] = useState(false)
  const [fullViewOnly, setFullViewOnly] = useState(false)

  const initialRestoredSession: ActiveCadSessionState | null = useMemo(() => {
    // Only restore previous tab-session draft immediately when no fresh launchTarget overrides it
    if (launchTarget?.seq && launchTarget.seq !== getLastConsumedCadLaunchSeq(resolvedOrgId)) {
      return null
    }
    return loadActiveCadSession(resolvedOrgId)
  }, []) // eslint-disable-line react-hooks/exhaustive-deps

  const [clientName, setClientName] = useState(() => initialRestoredSession?.clientName || '')
  const [dwgNo, setDwgNo] = useState(() => initialRestoredSession?.dwgNo || '')
  const [drawingName, setDrawingName] = useState(() => initialRestoredSession?.drawingName || '')
  const [activeSavedId, setActiveSavedId] = useState<string | null>(() => initialRestoredSession?.activeSavedId ?? null)
  const [isFinalLocked, setIsFinalLocked] = useState(() => Boolean(initialRestoredSession?.isFinalLocked))
  const [systems, setSystems] = useState<CadSystemState[]>(() =>
    initialRestoredSession?.systems?.length ? initialRestoredSession.systems : [createDefaultSystemState(0, 'System A')],
  )
  const [activeSysIdx, setActiveSysIdx] = useState(() =>
    initialRestoredSession ? Math.max(0, Math.min(initialRestoredSession.activeSysIdx || 0, Math.max(0, initialRestoredSession.systems.length - 1))) : 0,
  )

  const [downloadChoiceModal, setDownloadChoiceModal] = useState<'pdf' | 'dxf' | null>(null)
  const [showLoadQtnModal, setShowLoadQtnModal] = useState(false)
  const [showCreateQtnModal, setShowCreateQtnModal] = useState(false)
  const [qtnNameInput, setQtnNameInput] = useState('')
  const [qtnClientIdInput, setQtnClientIdInput] = useState('')
  const [qtnClientNameInput, setQtnClientNameInput] = useState('')
  const [qtnTemplateIdInput, setQtnTemplateIdInput] = useState('')
  const [creatingQtn, setCreatingQtn] = useState(false)

  // New CAD Drawing / Revise / Copy / Unsaved Guard Modals inside Studio
  const [showNewCadModal, setShowNewCadModal] = useState(false)
  const [newCadName, setNewCadName] = useState('')
  const [newCadNo, setNewCadNo] = useState('')
  const [newCadNoTouched, setNewCadNoTouched] = useState(false)
  const [newCadClientSearch, setNewCadClientSearch] = useState('')
  const [newCadClientId, setNewCadClientId] = useState('')
  const [newCadClientOpen, setNewCadClientOpen] = useState(false)

  const [showReviseModal, setShowReviseModal] = useState(false)
  const [revNameInput, setRevNameInput] = useState('')
  const [revDwgNoInput, setRevDwgNoInput] = useState('')

  const [showCopyModal, setShowCopyModal] = useState(false)
  const [copyNameInput, setCopyNameInput] = useState('')
  const [copyDwgNoInput, setCopyDwgNoInput] = useState('')
  const [copyClientSearchInput, setCopyClientSearchInput] = useState('')
  const [copyClientIdInput, setCopyClientIdInput] = useState('')
  const [copyClientOpen, setCopyClientOpen] = useState(false)

  const [cadLeaveGuard, setCadLeaveGuard] = useState<{ label: string; action: () => void } | null>(null)
  const [savingLeaveGuard, setSavingLeaveGuard] = useState(false)

  const [darkCad, setDarkCad] = useState(() => (initialRestoredSession?.darkCad !== undefined ? Boolean(initialRestoredSession.darkCad) : false))
  const [activeCamMode, setActiveCamMode] = useState<CamMode>('plan')
  const [hiddenLayers, setHiddenLayers] = useState<Set<string>>(new Set())
  const [importedDxfStr, setImportedDxfStr] = useState<string | null>(null)
  const [importedFileName, setImportedFileName] = useState<string | null>(null)

  const [importQtnId, setImportQtnId] = useState<string>(() => initialRestoredSession?.importQtnId ?? currentProject?.id ?? '')
  const [loadingQtn, setLoadingQtn] = useState(false)
  const [savingLayout, setSavingLayout] = useState(false)
  const [savedLayouts, setSavedLayouts] = useState<SavedCadSnapshot[]>(() => loadLocalSavedCad(resolvedOrgId))
  const [showActivityModal, setShowActivityModal] = useState(false)
  const [activityItems, setActivityItems] = useState<ActivityItem[]>([])
  const [activityLoading, setActivityLoading] = useState(false)
  const [showAllOrgActivity, setShowAllOrgActivity] = useState(false)

  const [geminiKeyInput, setGeminiKeyInput] = useState<string>(() => loadCadGeminiKey(resolvedOrgId))
  const [editingGeminiKey, setEditingGeminiKey] = useState<boolean>(() => !loadCadGeminiKey(resolvedOrgId))
  const [showGeminiKey, setShowGeminiKey] = useState(false)
  const [aiExtracting, setAiExtracting] = useState(false)
  const [aiSummaryNote, setAiSummaryNote] = useState<string | null>(null)
  const [areaCommandInput, setAreaCommandInput] = useState<string>('')
  const [areaAnchorPref, setAreaAnchorPref] = useState<AreaAnchorSide>('auto')
  const [inspectorTab, setInspectorTab] = useState<'room' | 'layout' | 'layers'>('room')
  const [showFaceDepthEditor, setShowFaceDepthEditor] = useState<boolean>(false)
  const [sameRoomMode, setSameRoomMode] = useState<boolean>(() => Boolean(initialRestoredSession?.sameRoomMode))
  const [dragSelectZoneMode, setDragSelectZoneMode] = useState<boolean>(false)
  const [showZoneNumbers, setShowZoneNumbers] = useState<boolean>(false)
  const [bayCountDraft, setBayCountDraft] = useState<string | null>(null)
  const [zoneFieldDraft, setZoneFieldDraft] = useState<{ field: keyof RoomZoneRect | 'endX' | 'endY'; val: string } | null>(null)
  const [acadServerUrl, setAcadServerUrl] = useState<string>(() => {
    try {
      return localStorage.getItem('myriad_cad_dwg_server_url') || ((import.meta as any).env?.VITE_ACAD_BRIDGE_URL as string) || ''
    } catch {
      return ''
    }
  })
  const [acadActiveBase, setAcadActiveBase] = useState<string | null>(null)
  const [acadBridgeOnline, setAcadBridgeOnline] = useState<boolean>(false)
  const [acadConverting, setAcadConverting] = useState<'dwg' | 'pdf' | null>(null)
  const [showDrawTools, setShowDrawTools] = useState<boolean>(false)
  const [showPolygonEditor, setShowPolygonEditor] = useState<boolean>(false)
  const [sketchTool, setSketchTool] = useState<'pan' | 'select' | 'line' | 'rect' | 'circle' | 'text' | 'dim' | 'move_dp' | 'move_views'>('pan')
  const [sketchColor, setSketchColor] = useState<number>(3)
  const [sketchDashed, setSketchDashed] = useState<boolean>(false)
  const [orthoMode, setOrthoMode] = useState<boolean>(true)
  const [snapMode, setSnapMode] = useState<boolean>(true)
  const [selectedSketchId, setSelectedSketchId] = useState<string | null>(null)
  const [selectedCadPart, setSelectedCadPart] = useState<CadHitPart | null>(null)
  const [showTableSpecsModal, setShowTableSpecsModal] = useState<boolean>(false)
  const [tableSpecsDraft, setTableSpecsDraft] = useState<CadTableOverrides>({})
  const [typedLenBuf, setTypedLenBuf] = useState<string>('')
  const [pendingTextPrompt, setPendingTextPrompt] = useState<{ x: number; y: number; sx: number; sy: number; value: string } | null>(null)
  const [extraNoteDraft, setExtraNoteDraft] = useState<string>('')
  const [, setSketchHistoryTick] = useState<number>(0)
  const aiFileInputRef = useRef<HTMLInputElement | null>(null)
  const zoneMarqueeRef = useRef<{ active: boolean; x1: number; y1: number; x2: number; y2: number } | null>(null)
  const clickCheckRef = useRef<{ x: number; y: number } | null>(null)
  const userPannedZoomedRef = useRef<boolean>(false)
  const camInitializedRef = useRef<boolean>(false)
  const prevCamSysIdxRef = useRef<number>(-1)
  const sketchDraftStartRef = useRef<{ x: number; y: number } | null>(null)
  const hoverDxfRef = useRef<{ x: number; y: number; rawX: number; rawY: number; snap: SnapPoint | null } | null>(null)
  const dragSketchRef = useRef<{ active: boolean; id: string; lastX: number; lastY: number; startSnapshot: CadSketchEntity[]; moved: boolean } | null>(null)
  const dragDpRef = useRef<{
    active: boolean
    kind: 'door' | 'pillar'
    index: number
    startDxfX: number
    startDxfY: number
    origX: number
    origY: number
    origOffset: number
  } | null>(null)
  const dragViewRef = useRef<{
    active: boolean
    viewKey: CadViewKey
    startDxfX: number
    startDxfY: number
    origDx: number
    origDy: number
    openTableModalOnClick?: boolean
    moved?: boolean
  } | null>(null)
  const dragSheetRef = useRef<{
    active: boolean
    edge: SheetBorderDragMode
    startDxfX: number
    startDxfY: number
    origBox: CadSheetBorderRect
  } | null>(null)
  const sketchUndoRef = useRef<CadSketchEntity[][]>([])
  const sketchRedoRef = useRef<CadSketchEntity[][]>([])
  const drawCanvasRef = useRef<() => void>(() => {})

  // Unified keyboard handler (F, Mini-AutoCAD shortcuts, Ortho F8, Snap F3, Undo/Redo, Typed mm length, Escape) handled below after drawCanvas.

  const checkAcadBridge = useCallback(async (overrideUrl?: string): Promise<string | null> => {
    const custom = (overrideUrl ?? acadServerUrl).trim().replace(/\/+$/, '')
    const candidates = [
      ...(custom ? [custom] : []),
      'http://127.0.0.1:4242',
      'http://localhost:4242',
    ]
    for (const base of candidates) {
      try {
        const res = await fetch(`${base}/health`, {
          mode: 'cors',
          signal: AbortSignal.timeout(4500),
        })
        if (!res.ok) continue
        const data = await res.json().catch(() => null)
        if (data?.autocad || data?.ok) {
          setAcadActiveBase(base)
          setAcadBridgeOnline(true)
          return base
        }
      } catch {
        // Try next endpoint candidate
      }
    }
    setAcadActiveBase(null)
    setAcadBridgeOnline(false)
    return null
  }, [acadServerUrl])

  useEffect(() => {
    void checkAcadBridge()
  }, [checkAcadBridge])

  useEffect(() => {
    if (!dragSelectZoneMode) return
    const onKey = (ev: KeyboardEvent) => {
      if (ev.key === 'Escape') {
        zoneMarqueeRef.current = null
        setDragSelectZoneMode(false)
      }
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [dragSelectZoneMode])

  useEffect(() => {
    const k = loadCadGeminiKey(resolvedOrgId)
    setGeminiKeyInput(k)
    setEditingGeminiKey(!k)
  }, [resolvedOrgId])

  useEffect(() => {
    setSavedLayouts(loadLocalSavedCad(resolvedOrgId))
    return subscribeCadLocalChanges(resolvedOrgId, () => {
      setSavedLayouts(loadLocalSavedCad(resolvedOrgId))
    })
  }, [resolvedOrgId])

  useOrgSync(resolvedOrgId, ['cad_drawings', 'projects'], () => {
    setSavedLayouts(loadLocalSavedCad(resolvedOrgId))
  })

  // Unsaved-changes baseline tracking & instant visibility of newly created drawings
  const makeSnapshotClone = (
    cName: string,
    dNo: string,
    dName: string,
    sRoom: boolean,
    sysList: CadSystemState[],
  ): CadComparableState => ({
    clientName: cName,
    dwgNo: dNo,
    drawingName: dName,
    sameRoomMode: Boolean(sRoom),
    systems: JSON.parse(JSON.stringify(sysList)),
  })

  const initialDefaultStateRef = useRef<CadComparableState>(
    makeSnapshotClone('', '', '', false, [createDefaultSystemState(0, 'System A')]),
  )
  const savedBaselineRef = useRef<CadComparableState>(
    (() => {
      if (initialRestoredSession?.activeSavedId) {
        const match =
          loadLocalSavedCad(resolvedOrgId).find((s) => s.id === initialRestoredSession.activeSavedId) ||
          remoteDrawings.find((s) => s.id === initialRestoredSession.activeSavedId)
        if (match) {
          return makeSnapshotClone(
            match.clientName || '',
            match.dwgNo || '',
            match.drawingName || match.title || '',
            Boolean(match.sameRoomMode),
            match.systems || [createDefaultSystemState(0, 'System A')],
          )
        }
      }
      return makeSnapshotClone(
        initialRestoredSession?.clientName || '',
        initialRestoredSession?.dwgNo || '',
        initialRestoredSession?.drawingName || '',
        Boolean(initialRestoredSession?.sameRoomMode),
        initialRestoredSession?.systems?.length
          ? initialRestoredSession.systems
          : [createDefaultSystemState(0, 'System A')],
      )
    })(),
  )
  const [baselineTick, setBaselineTick] = useState(0)
  const markSavedBaseline = useCallback(
    (cName: string, dNo: string, dName: string, sRoom: boolean, sysList: CadSystemState[]) => {
      savedBaselineRef.current = makeSnapshotClone(cName, dNo, dName, sRoom, sysList)
      setBaselineTick((t) => t + 1)
    },
    [],
  )

  const currentComparableState = useMemo<CadComparableState>(
    () => ({
      clientName,
      dwgNo,
      drawingName,
      sameRoomMode,
      systems,
    }),
    [clientName, dwgNo, drawingName, sameRoomMode, systems],
  )

  const cadUnsavedDiffs = useMemo(() => {
    void baselineTick
    if (isFinalLocked) return []
    return detectCadUnsavedDiffs(savedBaselineRef.current, currentComparableState)
  }, [baselineTick, isFinalLocked, currentComparableState])

  const cadDirty = useMemo(() => {
    void baselineTick
    if (isFinalLocked) return false
    return buildCadFingerprint(savedBaselineRef.current) !== buildCadFingerprint(currentComparableState)
  }, [baselineTick, isFinalLocked, currentComparableState])

  useEffect(() => {
    onDirtyChange?.(cadDirty, cadUnsavedDiffs)
  }, [cadDirty, cadUnsavedDiffs, onDirtyChange])

  useEffect(() => {
    if (!cadDirty) return
    const onBeforeUnload = (e: BeforeUnloadEvent) => {
      e.preventDefault()
      e.returnValue = ''
    }
    window.addEventListener('beforeunload', onBeforeUnload)
    return () => window.removeEventListener('beforeunload', onBeforeUnload)
  }, [cadDirty])

  useEffect(() => {
    const label = drawingName.trim() || dwgNo.trim() || clientName.trim() || null
    onActiveCadChange?.(label)
  }, [drawingName, dwgNo, clientName, onActiveCadChange])

  // Continuously persist active CAD Studio draft AND auto-register brand-new drawings in CAD Drawings
  // so newly created/started drawings show up immediately across views even before explicit Save.
  useEffect(() => {
    saveActiveCadSession(resolvedOrgId, {
      clientName,
      dwgNo,
      drawingName,
      activeSavedId,
      importQtnId,
      isFinalLocked,
      systems,
      activeSysIdx,
      sameRoomMode,
      darkCad,
      updatedAt: new Date().toISOString(),
    })

    if (!isFinalLocked && !activeSavedId && !importQtnId) {
      const hasIdentity = Boolean(drawingName.trim() || clientName.trim() || dwgNo.trim())
      const hasEditedLayout =
        buildCadFingerprint(currentComparableState) !== buildCadFingerprint(initialDefaultStateRef.current)
      if (hasIdentity || hasEditedLayout) {
        const autoId = `cad_${Date.now()}`
        const title =
          drawingName.trim() ||
          dwgNo.trim() ||
          (clientName.trim() ? `${clientName.trim()} CAD` : `CAD Layout ${new Date().toLocaleDateString('en-IN')}`)
        const nowIso = new Date().toISOString()
        const autoSnap: SavedCadSnapshot = {
          id: autoId,
          orgId: resolvedOrgId,
          title,
          drawingName: drawingName.trim() || title,
          revision: parseRevision(drawingName.trim() || title).currentRev,
          clientName: clientName.trim(),
          dwgNo: dwgNo.trim() || title,
          systemCount: systems.length,
          totalBodies: 0,
          systems: JSON.parse(JSON.stringify(systems)),
          sameRoomMode,
          isFinal: false,
          savedAt: nowIso,
          savedBy: session.username,
        }
        setActiveSavedId(autoId)
        upsertLocalSavedCad(resolvedOrgId, autoSnap)
        setSavedLayouts(loadLocalSavedCad(resolvedOrgId))
        onDrawingsChanged?.()
        if (resolvedOrgId !== 'default') {
          void api.cadDrawingUpsert(session.token, resolvedOrgId, autoSnap).catch(() => {})
        }
      }
    }
  }, [resolvedOrgId, clientName, dwgNo, drawingName, activeSavedId, importQtnId, isFinalLocked, systems, activeSysIdx, sameRoomMode, darkCad, currentComparableState, session.token, session.username, onDrawingsChanged])

  const watermarkRef = useRef<HTMLImageElement | null>(null)
  const canvasRef = useRef<HTMLCanvasElement | null>(null)
  const fileInputRef = useRef<HTMLInputElement | null>(null)
  const camRef = useRef<{ scale: number; ox: number; oy: number }>({ scale: 0.08, ox: 40, oy: 590 })
  const dragRef = useRef<{ active: boolean; lastX: number; lastY: number }>({ active: false, lastX: 0, lastY: 0 })

  const safeSysIdx = Math.min(activeSysIdx, Math.max(0, systems.length - 1))
  const activeSys = systems[safeSysIdx] || systems[0]
  const isMultiSystem = systems.length > 1

  const updateActiveSys = useCallback(
    (patch: Partial<CadSystemState> | ((prev: CadSystemState) => CadSystemState)) => {
      if (isFinalLocked) return
      setSystems((prev) => {
        const cur = prev[safeSysIdx]
        if (!cur) return prev
        const nextCur = typeof patch === 'function' ? patch(cur) : { ...cur, ...patch }
        const masterChanged =
          sameRoomMode &&
          prev.length > 1 &&
          (nextCur.roomX !== cur.roomX ||
            nextCur.roomY !== cur.roomY ||
            nextCur.roomH !== cur.roomH ||
            nextCur.roomPolygon !== cur.roomPolygon ||
            nextCur.doors !== cur.doors ||
            nextCur.pillars !== cur.pillars)
        return prev.map((s, idx) => {
          if (idx === safeSysIdx) return nextCur
          if (masterChanged) {
            return {
              ...s,
              roomX: nextCur.roomX,
              roomY: nextCur.roomY,
              roomH: nextCur.roomH,
              roomPolygon: nextCur.roomPolygon,
              doors: nextCur.doors,
              pillars: nextCur.pillars,
            }
          }
          return s
        })
      })
    },
    [safeSysIdx, isFinalLocked, sameRoomMode],
  )

  const optimizeSystemToMaxFiles = useCallback(
    (
      targetSys: CadSystemState,
      locks: { lockBays?: boolean; lockUnits?: boolean; lockDepths?: boolean } = {},
      cName?: string,
      dNo?: string,
      dName?: string,
    ) => {
      const preparedSys: CadSystemState = {
        ...targetSys,
        autoBays: locks.lockBays ? targetSys.autoBays : true,
        autoUnits: locks.lockUnits ? targetSys.autoUnits : true,
        orientationPref: 'auto',
        aisleSidePref: 'auto',
        handleSidePref: 'auto',
        endUnitPref: locks.lockUnits ? targetSys.endUnitPref : 'auto',
      }
      const rawBaseParams = buildParamsForSystem(
        preparedSys,
        cName ?? clientName,
        dNo ?? dwgNo,
        dName ?? drawingName,
      )
      const baseParams: CompactorCadParams = {
        ...rawBaseParams,
        usePostPillarSpace: targetSys.splitAtPillarAsDffu ? false : undefined,
        splitAtPillarAsDffu: targetSys.splitAtPillarAsDffu ? true : undefined,
      }
      const bestCandidates = autoOptimizeBestMaxFiles(baseParams, locks)
      const best = bestCandidates[0]
      if (!best) return { nextSys: preparedSys, best: null as CompactorCadResult | null }
      const bestDfmuDepth = best.units.find((u) => u.type.startsWith('DFMU'))?.depth
      const nextSys: CadSystemState = {
        ...preparedSys,
        zoneRect: best.zoneRect ?? preparedSys.zoneRect,
        zoneUnplaced: false,
        autoBays: locks.lockBays ? preparedSys.autoBays : false,
        manualBayWidths: locks.lockBays ? preparedSys.manualBayWidths : best.bayWidths.map(String),
        autoUnits: locks.lockUnits ? preparedSys.autoUnits : false,
        manualDfmuQty: locks.lockUnits ? preparedSys.manualDfmuQty : String(best.dfmuCount),
        dfmuDepth: locks.lockDepths ? preparedSys.dfmuDepth : String(bestDfmuDepth || preparedSys.dfmuDepth || '610'),
        unitFaceDepths: locks.lockDepths ? preparedSys.unitFaceDepths : undefined,
        orientationPref: best.orientation,
        aisleSidePref: best.aisleSide,
        aisleGapMode: preparedSys.aisleGapMode || best.aisleGapMode,
        splitParts: String(best.splitParts || 1),
        splitAtPillarAsDffu: best.splitAtPillarAsDffu,
        usePostPillarSpace: best.usePostPillarSpace,
        maxBaysPref: preparedSys.maxBaysPref || '6',
        handleSidePref: best.handleSide,
        endUnitPref: best.endTypeMode,
        selectedRankIdx: 0,
      }
      return { nextSys, best }
    },
    [clientName, dwgNo, isMultiSystem, drawingName],
  )

  const applyBestMaxCapacityLayout = useCallback(
    (
      overrideSys?: CadSystemState,
      locks: { lockBays?: boolean; lockUnits?: boolean; lockDepths?: boolean } = {},
      cName?: string,
      dNo?: string,
      dName?: string,
    ) => {
      const { nextSys, best } = optimizeSystemToMaxFiles(overrideSys || activeSys, locks, cName, dNo, dName)
      updateActiveSys(nextSys)
      if (best) {
        toast(
          `★ Best Max-Files Layout: ${best.approxFiles} Files (${best.bayWidths.join('+')} mm, ${best.bodies} Body, Zero-Clash ${best.clashes.length === 0 ? '✓' : '⚠'})`,
        )
      }
    },
    [activeSys, optimizeSystemToMaxFiles, updateActiveSys, toast],
  )

  const otherPeerBoxesRef = useRef<PillarSpec[]>([])

  const applyAreaToSystem = useCallback(
    (baseSys: CadSystemState, rawRoomW: number, rawRoomL: number, rawZone: RoomZoneRect, cName?: string, dNo?: string, dName?: string) => {
      const preparedSys: CadSystemState = {
        ...baseSys,
        roomX: String(rawRoomW),
        roomY: String(rawRoomL),
        zoneUnplaced: false,
        zoneRect: rawZone,
        selectedRankIdx: 0,
      }
      const otherPeerBoxes: PillarSpec[] = otherPeerBoxesRef.current
      const rawParams = buildParamsForSystem(preparedSys, cName ?? clientName, dNo ?? dwgNo, dName ?? drawingName)
      const placed = placeCompactorInDraggedArea(rawZone, { ...rawParams, otherSystemBoxes: otherPeerBoxes }, { lockDepths: true })
      if (placed.ok && placed.best && placed.zoneRect) {
        const best = placed.best
        const finalZr = placed.zoneRect
        const bestDfmuDepth = best.units.find((u) => u.type.startsWith('DFMU'))?.depth
        updateActiveSys({
          ...preparedSys,
          zoneRect: finalZr,
          autoBays: false,
          manualBayWidths: best.bayWidths.map(String),
          autoUnits: false,
          manualDfmuQty: String(best.dfmuCount),
          dfmuDepth: String(bestDfmuDepth || preparedSys.dfmuDepth || '610'),
          orientationPref: best.orientation,
          aisleSidePref: best.aisleSide,
          splitParts: String(best.splitParts || 1),
          splitAtPillarAsDffu: best.splitAtPillarAsDffu,
          usePostPillarSpace: best.usePostPillarSpace,
          handleSidePref: best.handleSide,
          endUnitPref: best.endTypeMode,
          selectedRankIdx: 0,
        })
        toast(`✓ Generated ${best.bodies} Body (${best.approxFiles} Files) inside ${finalZr.w}×${finalZr.h} mm of ${rawRoomW}×${rawRoomL} mm room.`)
        return true
      }
      const { nextSys, best } = optimizeSystemToMaxFiles(preparedSys, { lockDepths: true }, cName ?? clientName, dNo ?? dwgNo, dName ?? drawingName)
      updateActiveSys(nextSys)
      if (best) toast(`✓ Placed ${best.bodies} Body inside ${rawZone.w}×${rawZone.h} mm area.`)
      else toast(placed.reason || `Area ${rawZone.w}×${rawZone.h} mm set — adjust depth or clearance if needed.`, 'err')
      return false
    },
    [clientName, dwgNo, isMultiSystem, drawingName, optimizeSystemToMaxFiles, updateActiveSys, toast],
  )

  const handleApplyAreaCommand = useCallback(
    (overrideText?: string, overrideAnchor?: AreaAnchorSide) => {
      const txt = (overrideText ?? areaCommandInput).trim()
      const anchor = overrideAnchor ?? areaAnchorPref
      const curW = parseNonNeg(activeSys.roomX, 0)
      const curL = parseNonNeg(activeSys.roomY, 0)
      const parsedCmd = parseRoomAndAreaCommand(txt, curW, curL, anchor)
      if (!parsedCmd.ok) {
        toast(parsedCmd.reason || 'Enter size like "5ft*12ft left" or "room 9ft*12ft only 5ft*12ft".', 'err')
        return
      }
      const rW = parsedCmd.roomW ?? curW
      const rL = parsedCmd.roomL ?? curL
      if (parsedCmd.zoneRect && rW > 0 && rL > 0) {
        applyAreaToSystem(activeSys, rW, rL, parsedCmd.zoneRect)
      } else if (rW > 0 && rL > 0) {
        const nextSys: CadSystemState = {
          ...activeSys,
          roomX: String(rW),
          roomY: String(rL),
          zoneUnplaced: false,
          zoneRect: undefined,
          selectedRankIdx: 0,
        }
        applyBestMaxCapacityLayout(nextSys, {})
      }
    },
    [areaCommandInput, areaAnchorPref, activeSys, applyAreaToSystem, applyBestMaxCapacityLayout, toast],
  )

  const handleAiFloorPlanUpload = async (file: File) => {
    const key = geminiKeyInput.trim()
    if (!key) {
      toast('Enter your Gemini API key above first.', 'err')
      return
    }
    saveCadGeminiKey(resolvedOrgId, key)
    setAiExtracting(true)
    setAiSummaryNote(null)
    try {
      const extracted = await extractRoomLayoutWithGemini(file, key, undefined, areaCommandInput.trim() || undefined)
      const nextClient = extracted.clientName && !clientName.trim() ? extracted.clientName : clientName
      const nextDwgName = extracted.drawingName && !drawingName.trim() ? extracted.drawingName : drawingName
      if (extracted.clientName && !clientName.trim()) setClientName(extracted.clientName)
      if (extracted.drawingName && !drawingName.trim()) setDrawingName(extracted.drawingName)

      const plans = extracted.plans && extracted.plans.length > 0 ? extracted.plans : [extracted]
      if (plans.length > 1) {
        const solvedSystems: CadSystemState[] = []
        const planNotes: string[] = []
        plans.forEach((pl, idx) => {
          const baseTemplate = createDefaultSystemState(idx, (pl as any).planName || `System ${String.fromCharCode(65 + idx)}`)
          const seeded: CadSystemState = {
            ...baseTemplate,
            systemHeightMm: activeSys.systemHeightMm || '2200',
            topClearMm: activeSys.topClearMm || '40',
            baseTrackMm: activeSys.baseTrackMm || '160',
            roomX: pl.roomX > 0 ? String(pl.roomX) : '',
            roomY: pl.roomY > 0 ? String(pl.roomY) : '',
            roomH: pl.roomH > 0 ? String(pl.roomH) : '',
            roomPolygon: pl.roomPolygon,
            sketchEntities: undefined,
            zoneRect: undefined,
            zoneUnplaced: false,
            doors: pl.doors.map((d) => ({
              wall: d.wall,
              swing: d.swing,
              offset: String(d.offset),
              width: String(d.width),
              gap: String(d.gap),
            })),
            pillars: pl.pillars.map((p, pIdx) => ({
              x: String(p.x),
              y: String(p.y),
              w: String(p.w),
              h: String(p.h),
              label: p.label || `P${pIdx + 1}`,
            })),
            totalWidthInput: '',
            autoBays: true,
            autoUnits: true,
          }
          const { nextSys, best } = optimizeSystemToMaxFiles(seeded, {}, nextClient, dwgNo, nextDwgName)
          solvedSystems.push(nextSys)
          planNotes.push(
            `${nextSys.systemName}: ${pl.roomX}×${pl.roomY}${pl.roomH ? `×${pl.roomH}` : ''}mm (${pl.doors.length}D, ${pl.pillars.length}P${best ? `, ${best.approxFiles} Files` : ''})`,
          )
        })
        setSystems(solvedSystems)
        setActiveSysIdx(0)
        setAiSummaryNote(`${plans.length} Plans Extracted → ${planNotes.join(' | ')}`)
        toast(`✨ Extracted ${plans.length} Plans & auto-solved Max Files for each!`)
        return
      }

      const nextSys: CadSystemState = {
        ...activeSys,
        roomX: extracted.roomX > 0 ? String(extracted.roomX) : activeSys.roomX,
        roomY: extracted.roomY > 0 ? String(extracted.roomY) : activeSys.roomY,
        roomH: extracted.roomH > 0 ? String(extracted.roomH) : activeSys.roomH,
        roomPolygon: extracted.roomPolygon,
        sketchEntities: undefined,
        zoneRect: undefined,
        zoneUnplaced: false,
        doors: extracted.doors.map((d) => ({
          wall: d.wall,
          swing: d.swing,
          offset: String(d.offset),
          width: String(d.width),
          gap: String(d.gap),
        })),
        pillars: extracted.pillars.map((p, idx) => ({
          x: String(p.x),
          y: String(p.y),
          w: String(p.w),
          h: String(p.h),
          label: p.label || `P${idx + 1}`,
        })),
        totalWidthInput: '',
        autoBays: true,
        autoUnits: true,
      }
      const cmdArea = areaCommandInput.trim() && extracted.roomX > 0 && extracted.roomY > 0
        ? parseRoomAndAreaCommand(areaCommandInput.trim(), extracted.roomX, extracted.roomY, areaAnchorPref).zoneRect
        : undefined
      const effectiveZone = extracted.targetArea || cmdArea
      setAiSummaryNote(
        `Room ${extracted.roomX}×${extracted.roomY}${extracted.roomH ? `×${extracted.roomH}` : ''} mm${extracted.roomPolygon ? ` (Sloped/Cutout ${extracted.roomPolygon.length} pts)` : ''}${effectiveZone ? ` → Area ${effectiveZone.w}×${effectiveZone.h} mm` : ''} · ${extracted.doors.length} door(s) · ${extracted.pillars.length} pillar(s)${extracted.notes ? ` — ${extracted.notes}` : ''}`,
      )
      if (effectiveZone && extracted.roomX > 0 && extracted.roomY > 0) {
        applyAreaToSystem(nextSys, extracted.roomX, extracted.roomY, effectiveZone, nextClient, dwgNo, nextDwgName)
      } else {
        applyBestMaxCapacityLayout(nextSys, {}, nextClient, dwgNo, nextDwgName)
      }
    } catch (err) {
      toast(`AI floor-plan read failed: ${(err as Error).message}`, 'err')
    } finally {
      setAiExtracting(false)
      if (aiFileInputRef.current) aiFileInputRef.current.value = ''
    }
  }

  const clientById = useMemo(() => {
    const m = new Map<string, SavedClient>()
    for (const c of savedClients) m.set(c.id, c)
    return m
  }, [savedClients])

  const resolveProjectClientName = useCallback(
    (proj?: Partial<Project> | null): string => {
      if (!proj) return ''
      const sum = proj.summary || {}
      const direct = String(
        sum.client_info?.buyer_name ||
          sum.client_info?.name ||
          sum.client_info?.company_name ||
          sum.client_info?.client_name ||
          sum.client_name ||
          sum.buyer_name ||
          (proj.inputs as any)?.buyer_name ||
          (proj.inputs as any)?.client_name ||
          '',
      ).trim()
      if (direct) return direct

      if (sum.client_id && clientById.has(sum.client_id)) {
        const dirName = String(clientById.get(sum.client_id)?.name || '').trim()
        if (dirName) return dirName
      }

      if (Array.isArray(proj.revisions)) {
        for (const rev of proj.revisions) {
          const rName = String(rev?.summary?.client_info?.buyer_name || rev?.summary?.client_name || '').trim()
          if (rName) return rName
        }
      }
      const qtnKey = String(sum.client_info?.qtn_no || proj.name || '').trim().toLowerCase()
      if (qtnKey) {
        const sibling = projects.find(
          (p) =>
            p.id !== proj.id &&
            String(p.summary?.client_info?.qtn_no || p.name || '').trim().toLowerCase() === qtnKey &&
            (p.summary?.client_info?.buyer_name || p.summary?.client_name || p.summary?.client_id),
        )
        if (sibling) {
          const sibDirect = String(sibling.summary?.client_info?.buyer_name || sibling.summary?.client_name || '').trim()
          if (sibDirect) return sibDirect
          if (sibling.summary?.client_id && clientById.has(sibling.summary.client_id)) {
            return String(clientById.get(sibling.summary.client_id)?.name || '').trim()
          }
        }
      }
      return ''
    },
    [clientById, projects],
  )

  const allSystemLayouts = useMemo(() => {
    const bundles: Array<{ sys: CadSystemState; ranked: CompactorCadResult[]; chosen: CompactorCadResult }> = []
    const priorBoxes: PillarSpec[] = []
    const sharedPolyFallback = sameRoomMode && systems[0]?.roomPolygon?.length ? systems[0].roomPolygon : undefined
    for (let sIdx = 0; sIdx < systems.length; sIdx++) {
      const sys = systems[sIdx]
      const rawP = buildParamsForSystem(sys, clientName, dwgNo, drawingName)
      const baseP = sharedPolyFallback && !rawP.roomPolygon ? { ...rawP, roomPolygon: sharedPolyFallback } : rawP
      const p: CompactorCadParams = sameRoomMode && isMultiSystem && priorBoxes.length > 0
        ? { ...baseP, otherSystemBoxes: [...priorBoxes] }
        : baseP
      const ranked = solveCompactorCadLayouts(p)
      const chosenRes = ranked[Math.min(sys.selectedRankIdx, Math.max(0, ranked.length - 1))] || ranked[0]
      bundles.push({ sys, ranked, chosen: chosenRes })
      if (sameRoomMode && !sys.zoneUnplaced && chosenRes && chosenRes.positionedUnits.length > 0) {
        const x1 = Math.min(...chosenRes.positionedUnits.map((u) => u.x1))
        const y1 = Math.min(...chosenRes.positionedUnits.map((u) => u.y1))
        const x2 = Math.max(...chosenRes.positionedUnits.map((u) => u.x2))
        const y2 = Math.max(...chosenRes.positionedUnits.map((u) => u.y2))
        priorBoxes.push({ x: x1, y: y1, w: Math.max(50, x2 - x1), h: Math.max(50, y2 - y1), label: sys.systemName })
      }
    }
    if (sameRoomMode && bundles.length > 1) {
      const overlaps = checkSharedRoomSystemOverlaps(bundles.map((b) => ({ label: b.sys.systemName, result: b.chosen })))
      for (let i = 0; i < bundles.length; i++) {
        const ovMsgs = overlaps[i]
        if (ovMsgs && ovMsgs.length > 0 && bundles[i].chosen) {
          const cur = bundles[i].chosen
          const hasOvVal = cur.validations.some((v) => v.key === 'system_overlap')
          bundles[i].chosen = {
            ...cur,
            clashes: Array.from(new Set([...cur.clashes, ...ovMsgs])),
            validations: hasOvVal
              ? cur.validations.map((v) => (v.key === 'system_overlap' ? { ...v, status: 'error', message: ovMsgs[0] } : v))
              : [...cur.validations, { key: 'system_overlap', label: 'System Spacing', status: 'error', message: ovMsgs[0] }],
          }
        }
      }
    }
    return bundles
  }, [systems, clientName, dwgNo, isMultiSystem, sameRoomMode, drawingName])

  const pairwiseSystemOverlaps = useMemo(
    () =>
      sameRoomMode && isMultiSystem
        ? checkSharedRoomSystemOverlaps(allSystemLayouts.map((b) => ({ label: b.sys.systemName, result: b.chosen })))
        : ({} as Record<number, string[]>),
    [sameRoomMode, isMultiSystem, allSystemLayouts],
  )

  const activeBundle = allSystemLayouts[safeSysIdx] || allSystemLayouts[0]
  const rankedLayouts = activeBundle?.ranked || []
  const chosen = activeBundle?.chosen
  const scheduleSystems = (sameRoomMode && isMultiSystem ? allSystemLayouts.map(b => b.chosen) : [chosen])
    .filter((r): r is CompactorCadResult => Boolean(r && !r.zoneUnplaced && r.positionedUnits.length))
  const schedule = cadSetSummary(scheduleSystems)
  const drawingBodies = allSystemLayouts.reduce((n, item) =>
    n + (item.chosen?.bodies || 0) * cadSetCount(item.sys.setCount), 0)
  otherPeerBoxesRef.current = sameRoomMode
    ? allSystemLayouts
        .filter((_, oIdx) => oIdx !== safeSysIdx && !allSystemLayouts[oIdx]?.sys.zoneUnplaced)
        .map((b): PillarSpec | null => {
          const us = b.chosen?.positionedUnits || []
          if (us.length > 0) {
            const ux1 = Math.min(...us.map((u) => u.x1))
            const uy1 = Math.min(...us.map((u) => u.y1))
            return {
              x: ux1,
              y: uy1,
              w: Math.max(...us.map((u) => u.x2)) - ux1,
              h: Math.max(...us.map((u) => u.y2)) - uy1,
              label: b.sys.systemName,
            }
          }
          return b.sys.zoneRect ? { ...b.sys.zoneRect, label: b.sys.systemName } : null
        })
        .filter((z): z is PillarSpec => Boolean(z))
    : []

  const hasRoom = parseNonNeg(activeSys.roomX, 0) > 0 && parseNonNeg(activeSys.roomY, 0) > 0

  const topProductivityOptions = useMemo(() => {
    if (!hasRoom || activeSys.zoneUnplaced) return [] as Array<{ tag: string; result: CompactorCadResult }>
    const base = buildParamsForSystem(activeSys, clientName, dwgNo, drawingName)
    const explored = autoOptimizeBestMaxFiles(
      {
        ...base,
        orientationPref: 'auto',
        aisleSidePref: 'auto',
        handleSidePref: 'auto',
        endUnitPref: 'auto',
        autoBays: true,
        autoUnits: true,
        usePostPillarSpace: undefined,
        splitAtPillarAsDffu: undefined,
      },
      { lockDepths: true },
    ).filter((r) => r.clashes.length === 0 && r.validations.every((v) => v.status !== 'error'))

    const picks: Array<{ tag: string; result: CompactorCadResult }> = []
    const usedSig = new Set<string>()
    const addPick = (tag: string, item?: CompactorCadResult) => {
      if (!item) return
      const sig = `${item.orientation}|${item.handleSide}|${item.splitAtPillarAsDffu}|${item.usePostPillarSpace}|${item.bodies}|${item.bayWidths.join('+')}`
      if (usedSig.has(sig)) return
      usedSig.add(sig)
      picks.push({ tag, result: item })
    }

    addPick('Best Max', explored[0])
    addPick('Full-Run Hdl-R', explored.find((r) => r.orientation === 'horizontal' && r.handleSide === 'end' && !r.usePostPillarSpace && !r.splitAtPillarAsDffu))
    addPick('Pillar DFFU', explored.find((r) => r.splitAtPillarAsDffu && r.handleSide === 'end') || explored.find((r) => r.splitAtPillarAsDffu))
    addPick('2-Zone Full', explored.find((r) => r.usePostPillarSpace && !r.splitAtPillarAsDffu))
    addPick('Hdl Right', explored.find((r) => r.orientation === 'horizontal' && r.handleSide === 'end'))
    return picks.slice(0, 4)
  }, [hasRoom, activeSys, clientName, dwgNo, isMultiSystem, drawingName])

  const applyProductivityOption = useCallback(
    (opt: CompactorCadResult) => {
      if (isFinalLocked) return
      updateActiveSys((prev) => ({
        ...prev,
        autoBays: false,
        manualBayWidths: opt.bayWidths.map(String),
        autoUnits: false,
        manualDfmuQty: String(opt.dfmuCount),
        orientationPref: opt.orientation,
        aisleSidePref: opt.aisleSide,
        aisleGapMode: prev.aisleGapMode && prev.aisleGapMode !== 'auto' ? prev.aisleGapMode : opt.aisleGapMode,
        handleSidePref: opt.handleSide,
        endUnitPref: opt.endTypeMode,
        splitParts: String(opt.splitParts || 1),
        splitAtPillarAsDffu: opt.splitAtPillarAsDffu,
        usePostPillarSpace: opt.usePostPillarSpace,
        selectedRankIdx: 0,
      }))
    },
    [isFinalLocked, updateActiveSys],
  )

  const bayLimitMm = useMemo(() => {
    const targetW = parseNonNeg(activeSys.totalWidthInput, 0)
    const roomMaxW = hasRoom && chosen?.maxAvailableBaySpanMm ? chosen.maxAvailableBaySpanMm : 0
    if (targetW > 0 && roomMaxW > 0) return Math.min(targetW, roomMaxW)
    if (targetW > 0) return targetW
    return roomMaxW
  }, [activeSys.totalWidthInput, hasRoom, chosen?.maxAvailableBaySpanMm])

  const expandZoneForBaysCandidate = useMemo((): RoomZoneRect | null => {
    if (!hasRoom || !activeSys.zoneRect || !chosen) return null
    const z = activeSys.zoneRect
    const rw = parseNonNeg(activeSys.roomX, 0)
    const rh = parseNonNeg(activeSys.roomY, 0)
    if (rw <= 0 || rh <= 0) return null
    const activeBays = activeSys.manualBayWidths
    const neededSpan = activeBays.reduce((s, v) => s + parseNonNeg(v, 0), 0)
    const backFloor = parseNonNeg(activeSys.backGapMm, 100)
    const hdlD = Math.max(0, parseNonNeg(activeSys.handleDepthMm, 200))
    const hdlAfter = Math.max(0, parseNonNeg(activeSys.handleGapMm, 600))
    const requiredAxisLen = neededSpan + backFloor + hdlD + hdlAfter
    const otherObs: RoomZoneRect[] = sameRoomMode && isMultiSystem
      ? allSystemLayouts
          .filter((_, idx) => idx !== safeSysIdx && !allSystemLayouts[idx]?.sys.zoneUnplaced)
          .map((b) => {
            const u = b.chosen?.positionedUnits || []
            if (u.length) {
              const x1 = Math.min(...u.map((item) => item.x1))
              const y1 = Math.min(...u.map((item) => item.y1))
              return { x: x1, y: y1, w: Math.max(...u.map((item) => item.x2)) - x1, h: Math.max(...u.map((item) => item.y2)) - y1 }
            }
            return b.sys.zoneRect || null
          })
          .filter((item): item is RoomZoneRect => Boolean(item && item.w > 0 && item.h > 0))
      : []

    if (chosen.orientation === 'vertical') {
      if (z.h >= requiredAxisLen) return null
      // Grow downward or upward clear of obstacles overlapping z.x..z.x+z.w
      let maxTop = rh
      let minBot = 0
      for (const p of [...(chosen.pillars || []), ...otherObs]) {
        if (p.x + p.w <= z.x + 5 || p.x >= z.x + z.w - 5) continue
        if (p.y >= z.y + z.h - 20) maxTop = Math.min(maxTop, p.y)
        if (p.y + p.h <= z.y + 20) minBot = Math.max(minBot, p.y + p.h)
      }
      const nextY = z.y <= 150 ? z.y : Math.max(minBot, maxTop - requiredAxisLen)
      const nextH = Math.min(maxTop - nextY, Math.max(z.h, requiredAxisLen))
      return nextH > z.h && nextH >= neededSpan + backFloor + 100 ? { x: z.x, y: nextY, w: z.w, h: Math.round(nextH) } : null
    }
    if (z.w >= requiredAxisLen) return null
    let maxRight = rw
    let minLeft = 0
    for (const p of [...(chosen.pillars || []), ...otherObs]) {
      if (p.y + p.h <= z.y + 5 || p.y >= z.y + z.h - 5) continue
      if (p.x >= z.x + z.w - 20) maxRight = Math.min(maxRight, p.x)
      if (p.x + p.w <= z.x + 20) minLeft = Math.max(minLeft, p.x + p.w)
    }
    const nextX = z.x <= 150 ? z.x : Math.max(minLeft, maxRight - requiredAxisLen)
    const nextW = Math.min(maxRight - nextX, Math.max(z.w, requiredAxisLen))
    return nextW > z.w && nextW >= neededSpan + backFloor + 100 ? { x: nextX, y: z.y, w: Math.round(nextW), h: z.h } : null
  }, [hasRoom, activeSys, chosen, sameRoomMode, isMultiSystem, allSystemLayouts, safeSysIdx])

  const bayFitStatus = useMemo(() => {
    if (activeSys.autoBays) return { error: null as string | null, canAutoRefit: false, refitWidths: [] as number[], expandZone: null as RoomZoneRect | null }
    const activeBays = activeSys.manualBayWidths
    const activeCount = activeBays.length
    const actualSpan = activeBays.reduce((sum, v) => sum + parseNonNeg(v, 0), 0)
    const allowed = activeSys.allowedBays.length > 0 ? activeSys.allowedBays : [1170, 915, 750]
    const targetW = parseNonNeg(activeSys.totalWidthInput, 0)
    const roomMaxW = hasRoom && chosen?.maxAvailableBaySpanMm ? chosen.maxAvailableBaySpanMm : 0

    if (bayLimitMm <= 0) {
      return { error: null as string | null, canAutoRefit: false, refitWidths: [] as number[], expandZone: null as RoomZoneRect | null }
    }

    const maxBaysCap = Math.max(1, Math.min(16, Math.round(parseNum(activeSys.maxBaysPref || '6', 6))))
    if (hasRoom && activeCount > maxBaysCap) {
      return {
        error: `${activeCount} bays exceeds standard ${maxBaysCap}-bay limit — switch Bay Direction or reduce bays to ≤${maxBaysCap}.`,
        canAutoRefit: false,
        refitWidths: [] as number[],
        expandZone: null as RoomZoneRect | null,
      }
    }

    const fitCheck = solveBaysForCountAndWidth(activeCount, bayLimitMm, allowed)
    if (!fitCheck.ok) {
      const limitLabel =
        targetW > 0 && roomMaxW > 0 && roomMaxW < targetW
          ? `room available bay width ${roomMaxW} mm`
          : targetW > 0
            ? `width ${targetW} mm`
            : activeSys.zoneRect
              ? `selected zone bay width ${roomMaxW} mm`
              : `room bay width ${roomMaxW} mm`
      const minBay = Math.min(...allowed)
      return {
        error: `${activeCount} bays require at least ${activeCount * minBay} mm (${activeCount} × ${minBay} mm), which exceeds ${limitLabel} (max ${fitCheck.maxFittingBays} ${fitCheck.maxFittingBays === 1 ? 'bay fits' : 'bays fit'}).`,
        canAutoRefit: false,
        refitWidths: [] as number[],
        expandZone: expandZoneForBaysCandidate,
      }
    }

    if (actualSpan > bayLimitMm) {
      const limitLabel =
        targetW > 0 && roomMaxW > 0 && roomMaxW < targetW
          ? `room available bay width (${roomMaxW} mm)`
          : targetW > 0
            ? `width (${targetW} mm)`
            : activeSys.zoneRect
              ? `selected zone (${activeSys.zoneRect.w}×${activeSys.zoneRect.h} mm -> max ${roomMaxW} mm bays)`
              : `room available bay width (${roomMaxW} mm)`
      return {
        error: `Current ${activeCount} bays total ${actualSpan} mm — exceeds ${limitLabel} by ${actualSpan - bayLimitMm} mm.`,
        canAutoRefit: true,
        refitWidths: fitCheck.bayWidths,
        expandZone: expandZoneForBaysCandidate,
      }
    }

    return { error: null as string | null, canAutoRefit: false, refitWidths: [] as number[], expandZone: null as RoomZoneRect | null }
  }, [activeSys.autoBays, activeSys.manualBayWidths, activeSys.allowedBays, activeSys.totalWidthInput, activeSys.zoneRect, activeSys.maxBaysPref, hasRoom, chosen?.maxAvailableBaySpanMm, bayLimitMm, expandZoneForBaysCandidate])

  const widthScenarios = useMemo(() => {
    const w = parseNonNeg(activeSys.totalWidthInput, 0)
    if (w < 750) return []
    const baysCount = activeSys.manualBayWidths.length > 0 ? activeSys.manualBayWidths.length : undefined
    return findBestBayScenarios(w, activeSys.allowedBays.length > 0 ? activeSys.allowedBays : [1170, 915, 750], baysCount)
  }, [activeSys.totalWidthInput, activeSys.allowedBays, activeSys.manualBayWidths.length])

  const generatedDxfStr = useMemo(() => {
    if (sameRoomMode && isMultiSystem) {
      const results = allSystemLayouts.map((b) => b.chosen).filter((r): r is CompactorCadResult => Boolean(r))
      if (results.length > 0) {
        return buildSharedRoomCompactorDxfString(results, {
          activeIdx: safeSysIdx,
          sketchEntities: activeSys.sketchEntities,
          extraNotes: activeSys.extraNotes,
          viewOffsets: activeSys.viewOffsets,
          tableOverrides: activeSys.tableOverrides,
        })
      }
    }
    return chosen ? buildCompactorDxfString(chosen) : ''
  }, [chosen, sameRoomMode, isMultiSystem, allSystemLayouts, safeSysIdx, activeSys.sketchEntities, activeSys.extraNotes, activeSys.viewOffsets, activeSys.tableOverrides])
  const activeDxfStr = importedDxfStr ?? generatedDxfStr
  const parsed = useMemo(() => parseDxfEntities(activeDxfStr), [activeDxfStr])

  const snapPoints = useMemo(() => {
    const ro = chosen && chosen.hasRoom ? getDxfRoomOrigin(chosen.roomWidthX, chosen.roomLengthY, activeSys.viewOffsets) : { rx1: 1850, ry1: 4200 }
    return collectSnapPoints(chosen, ro, activeSys.sketchEntities)
  }, [chosen, activeSys.sketchEntities, activeSys.viewOffsets])

  const commitSketchEntities = useCallback(
    (nextList: CadSketchEntity[]) => {
      sketchUndoRef.current = [...sketchUndoRef.current.slice(-39), activeSys.sketchEntities || []]
      sketchRedoRef.current = []
      setSketchHistoryTick((t) => t + 1)
      updateActiveSys({ sketchEntities: nextList })
    },
    [activeSys.sketchEntities, updateActiveSys],
  )

  const handleSketchUndo = useCallback(() => {
    if (sketchUndoRef.current.length === 0) return
    const prevList = sketchUndoRef.current[sketchUndoRef.current.length - 1]
    sketchUndoRef.current = sketchUndoRef.current.slice(0, -1)
    sketchRedoRef.current = [...sketchRedoRef.current.slice(-39), activeSys.sketchEntities || []]
    setSelectedSketchId(null)
    setSketchHistoryTick((t) => t + 1)
    updateActiveSys({ sketchEntities: prevList })
  }, [activeSys.sketchEntities, updateActiveSys])

  const handleSketchRedo = useCallback(() => {
    if (sketchRedoRef.current.length === 0) return
    const nextList = sketchRedoRef.current[sketchRedoRef.current.length - 1]
    sketchRedoRef.current = sketchRedoRef.current.slice(0, -1)
    sketchUndoRef.current = [...sketchUndoRef.current.slice(-39), activeSys.sketchEntities || []]
    setSelectedSketchId(null)
    setSketchHistoryTick((t) => t + 1)
    updateActiveSys({ sketchEntities: nextList })
  }, [activeSys.sketchEntities, updateActiveSys])

  const handleDeleteSelectedSketch = useCallback(() => {
    if (!selectedSketchId || isFinalLocked) return
    const cur = activeSys.sketchEntities || []
    if (!cur.some((s) => s.id === selectedSketchId)) return
    commitSketchEntities(cur.filter((s) => s.id !== selectedSketchId))
    setSelectedSketchId(null)
  }, [selectedSketchId, isFinalLocked, activeSys.sketchEntities, commitSketchEntities])

  const commitPendingTextPrompt = useCallback(() => {
    if (!pendingTextPrompt) return
    const txt = pendingTextPrompt.value.trim()
    const { x, y } = pendingTextPrompt
    setPendingTextPrompt(null)
    if (!txt || isFinalLocked) return
    const ent: CadSketchEntity = {
      id: `sk_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
      kind: 'text',
      color: sketchColor,
      x,
      y,
      text: txt,
      height: 150,
    }
    commitSketchEntities([...(activeSys.sketchEntities || []), ent])
  }, [pendingTextPrompt, isFinalLocked, sketchColor, activeSys.sketchEntities, commitSketchEntities])

  const drawCanvas = useCallback(() => {
    const canvas = canvasRef.current
    if (!canvas) return
    const ctx = canvas.getContext('2d')
    if (!ctx) return
    const cw = canvas.clientWidth
    const ch = canvas.clientHeight
    if (cw <= 0 || ch <= 0) return

    const dpr = window.devicePixelRatio || 1
    if (canvas.width !== Math.round(cw * dpr) || canvas.height !== Math.round(ch * dpr)) {
      canvas.width = Math.round(cw * dpr)
      canvas.height = Math.round(ch * dpr)
    }
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0)
    ctx.fillStyle = darkCad ? '#000000' : '#ffffff'
    ctx.fillRect(0, 0, cw, ch)

    const pal = darkCad ? ACI_DARK : ACI_LIGHT
    const cam = camRef.current
    const tx = (x: number) => x * cam.scale + cam.ox
    const ty = (y: number) => cam.oy - y * cam.scale

    if (!darkCad) {
      const wm = cadWatermarkRect(parsed.entities)
      if (wm && !watermarkRef.current) {
        const img = new Image()
        img.onload = () => drawCanvasRef.current?.()
        watermarkRef.current = img
        img.src = MYRIAD_EMBLEM_DATA_URL
      }
      const img = watermarkRef.current
      if (wm && img?.complete && img.naturalWidth) {
        ctx.save()
        ctx.globalAlpha = wm.opacity
        ctx.drawImage(img, tx(wm.left), ty(wm.top), wm.width * cam.scale, wm.height * cam.scale)
        ctx.restore()
      }
    }

    // Locate MYRIAD_LOGO_VEC placeholder box for stamping exact Myriad emblem image on Canvas
    let logoMinX = Infinity, logoMaxX = -Infinity, logoMinY = Infinity, logoMaxY = -Infinity
    for (const e of parsed.entities) {
      if (e.layer === 'MYRIAD_LOGO_VEC') {
        for (const [lx, ly] of [[e.x1, e.y1], [e.x2, e.y2], [e.x3, e.y3]]) {
          if (lx !== undefined && ly !== undefined) {
            logoMinX = Math.min(logoMinX, lx)
            logoMaxX = Math.max(logoMaxX, lx)
            logoMinY = Math.min(logoMinY, ly)
            logoMaxY = Math.max(logoMaxY, ly)
          }
        }
      }
    }

    for (const e of parsed.entities) {
      if (hiddenLayers.has(e.layer) || e.layer === 'MYRIAD_LOGO_VEC') continue
      ctx.lineWidth = e.isometric ? 0.85 : e.layer === 'TABLE' || e.layer === 'TITLE_BLOCK' || e.layer === 'BORDER' ? 1.8 : 1.35
      const col = pal[e.color] || pal[7]
      ctx.strokeStyle = col
      ctx.fillStyle = col
      if (e.type === 'LINE' && e.x1 !== undefined && e.y1 !== undefined && e.x2 !== undefined && e.y2 !== undefined) {
        if (e.ltype === 'DASHED') ctx.setLineDash(e.isometric ? [Math.max(1, cam.scale * 14), Math.max(1.5, cam.scale * 18)] : [4, 3])
        ctx.beginPath()
        ctx.moveTo(tx(e.x1), ty(e.y1))
        ctx.lineTo(tx(e.x2), ty(e.y2))
        ctx.stroke()
        if (e.ltype === 'DASHED') ctx.setLineDash([])
      } else if (e.type === 'POLYLINE' && e.pts.length >= 2) {
        ctx.beginPath()
        ctx.moveTo(tx(e.pts[0][0]), ty(e.pts[0][1]))
        for (let k = 1; k < e.pts.length; k++) ctx.lineTo(tx(e.pts[k][0]), ty(e.pts[k][1]))
        if (e.closed) ctx.closePath()
        ctx.stroke()
      } else if (e.type === 'CIRCLE' && e.x1 !== undefined && e.y1 !== undefined && e.h !== undefined) {
        ctx.beginPath()
        ctx.arc(tx(e.x1), ty(e.y1), Math.max(1.5, e.h * cam.scale), 0, Math.PI * 2)
        ctx.stroke()
      } else if (e.type === 'ARC' && e.x1 !== undefined && e.y1 !== undefined && e.h !== undefined && e.a1 !== undefined && e.a2 !== undefined) {
        ctx.beginPath()
        ctx.arc(tx(e.x1), ty(e.y1), Math.max(1, e.h * cam.scale), -(e.a2 * Math.PI) / 180, -(e.a1 * Math.PI) / 180)
        ctx.stroke()
      } else if (
        e.type === 'SOLID' &&
        e.x1 !== undefined &&
        e.y1 !== undefined &&
        e.x2 !== undefined &&
        e.y2 !== undefined &&
        e.x3 !== undefined &&
        e.y3 !== undefined
      ) {
        ctx.beginPath()
        ctx.moveTo(tx(e.x1), ty(e.y1))
        ctx.lineTo(tx(e.x2), ty(e.y2))
        ctx.lineTo(tx(e.x3), ty(e.y3))
        ctx.closePath()
        ctx.fill()
      } else if (e.type === 'TEXT' && e.str && e.h !== undefined) {
        const pxSize = e.h * cam.scale
        if (pxSize < 1.8) continue
        ctx.save()
        const rawX = e.hAlign ? (e.x2 ?? e.x1 ?? 0) : (e.x1 ?? 0)
        const rawY = e.hAlign ? (e.y2 ?? e.y1 ?? 0) : (e.y1 ?? 0)
        ctx.translate(tx(rawX), ty(rawY))
        if (e.a1) ctx.rotate((-e.a1 * Math.PI) / 180)
        const fontStyle = resolveDxfTextFontStyle(e.str, e.layer)
        const fontFamily = fontStyle.family === 'serif' ? 'Georgia, "Times New Roman", serif' : 'Arial, Helvetica, sans-serif'
        ctx.font = `${fontStyle.bold ? 'bold ' : ''}${pxSize}px ${fontFamily}`
        ctx.textAlign = e.hAlign === 1 ? 'center' : e.hAlign === 2 ? 'right' : 'left'
        ctx.textBaseline = 'middle'
        const displayStr = e.str.replace(/%%p/gi, '±').replace(/%%d/gi, '°').replace(/%%c/gi, 'Ø')
        ctx.fillText(displayStr, 0, 0)
        ctx.restore()
      }
    }

    // Stamp exact crisp Myriad M+Globe emblem PNG inside MYRIAD company brand box on Canvas
    if (isFinite(logoMinX) && isFinite(logoMinY) && !hiddenLayers.has('TITLE_BLOCK')) {
      const boxCx = (logoMinX + logoMaxX) * 0.5
      const boxCy = (logoMinY + logoMaxY) * 0.5
      const embDxfH = 510
      const embDxfW = embDxfH * (256 / 273)
      const imgW = embDxfW * cam.scale
      const imgH = embDxfH * cam.scale
      if (imgW > 4 && imgH > 4) {
        if (typeof window !== 'undefined' && typeof Image !== 'undefined') {
          const wAny = window as any
          if (!wAny.__myriadCadEmblemImg) {
            const img = new Image()
            img.onload = () => drawCanvasRef.current?.()
            img.src = MYRIAD_EMBLEM_DATA_URL
            wAny.__myriadCadEmblemImg = img
          }
          const embImg = wAny.__myriadCadEmblemImg as HTMLImageElement
          if (embImg.complete && embImg.naturalWidth > 0) {
            ctx.drawImage(embImg, tx(boxCx) - imgW * 0.5, ty(boxCy) - imgH * 0.5, imgW, imgH)
            ctx.save()
            ctx.fillStyle = darkCad ? '#94a3b8' : '#4b4b4b'
            ctx.font = `${Math.max(5, imgH * 0.2)}px Arial, sans-serif`
            ctx.fillText('®', tx(boxCx) + imgW * 0.44, ty(boxCy) - imgH * 0.36)
            ctx.restore()
          }
        }
      }
    }

    // Highlight system zone outlines ONLY while dragging/editing zones or when systems overlap — keep clean AutoCAD sheet otherwise
    const hasZoneOverlapAlert = Object.keys(pairwiseSystemOverlaps).length > 0
    if (chosen && chosen.hasRoom) {
      const { rx1, ry1 } = getDxfRoomOrigin(chosen.roomWidthX, chosen.roomLengthY, activeSys.viewOffsets)
      if ((dragSelectZoneMode || showZoneNumbers || hasZoneOverlapAlert) && (sameRoomMode || activeSys.zoneRect) && allSystemLayouts.some((b) => !b.sys.zoneUnplaced)) {
        allSystemLayouts.forEach((b, sIdx) => {
          if (b.sys.zoneUnplaced) return
          if (!sameRoomMode && sIdx !== safeSysIdx) return
          const z = b.sys.zoneRect
          const res = b.chosen
          let bx1 = 0
          let by1 = 0
          let bx2 = 0
          let by2 = 0
          if (z && z.w > 0 && z.h > 0) {
            bx1 = z.x
            by1 = z.y
            bx2 = z.x + z.w
            by2 = z.y + z.h
          } else if (res && res.positionedUnits.length > 0 && sameRoomMode && isMultiSystem) {
            bx1 = Math.min(...res.positionedUnits.map((u) => u.x1))
            by1 = Math.min(...res.positionedUnits.map((u) => u.y1))
            bx2 = Math.max(...res.positionedUnits.map((u) => u.x2))
            by2 = Math.max(...res.positionedUnits.map((u) => u.y2))
          } else return

          const sx = tx(rx1 + bx1)
          const sy = ty(ry1 + by2)
          const sw = Math.max(4, tx(rx1 + bx2) - sx)
          const sh = Math.max(4, ty(ry1 + by1) - sy)
          const hasOv = Boolean(pairwiseSystemOverlaps[sIdx]?.length)
          ctx.save()
          ctx.setLineDash(sIdx === safeSysIdx ? [6, 4] : [3, 4])
          ctx.lineWidth = hasOv ? 2.5 : sIdx === safeSysIdx ? 2 : 1.25
          ctx.strokeStyle = hasOv ? '#ef4444' : sIdx === safeSysIdx ? '#38bdf8' : 'rgba(52, 211, 153, 0.7)'
          ctx.strokeRect(sx, sy, sw, sh)
          if (hasOv) {
            ctx.fillStyle = 'rgba(239, 68, 68, 0.10)'
            ctx.fillRect(sx, sy, sw, sh)
          } else if (sIdx === safeSysIdx) {
            ctx.fillStyle = 'rgba(56, 189, 248, 0.06)'
            ctx.fillRect(sx, sy, sw, sh)
          }
          const badge = `${hasOv ? '⚠ OVERLAP · ' : ''}${b.sys.systemName}: ${Math.round(bx2 - bx1)}×${Math.round(by2 - by1)}`
          ctx.font = 'bold 10px sans-serif'
          const bw = ctx.measureText(badge).width + 10
          ctx.fillStyle = hasOv ? '#dc2626' : sIdx === safeSysIdx ? '#0284c7' : '#334155'
          ctx.fillRect(sx, Math.max(4, sy - 16), bw, 15)
          ctx.fillStyle = '#ffffff'
          ctx.textAlign = 'left'
          ctx.textBaseline = 'middle'
          ctx.fillText(badge, sx + 5, Math.max(4, sy - 16) + 8)
          ctx.restore()
        })
      }

      if (dragSelectZoneMode && !zoneMarqueeRef.current?.active) {
        ctx.save()
        ctx.fillStyle = 'rgba(2, 132, 199, 0.9)'
        const msg = `Click & drag a box inside the room for ${activeSys.systemName} (Esc to cancel)`
        ctx.font = 'bold 12px sans-serif'
        const mw = ctx.measureText(msg).width + 20
        ctx.fillRect(Math.max(10, (cw - mw) / 2), 10, mw, 26)
        ctx.fillStyle = '#ffffff'
        ctx.textAlign = 'center'
        ctx.textBaseline = 'middle'
        ctx.fillText(msg, cw / 2, 23)
        ctx.restore()
      }

      if (zoneMarqueeRef.current?.active) {
        const m = zoneMarqueeRef.current
        const mx1 = Math.max(0, Math.min(chosen.roomWidthX, Math.min(m.x1, m.x2)))
        const my1 = Math.max(0, Math.min(chosen.roomLengthY, Math.min(m.y1, m.y2)))
        const mx2 = Math.max(0, Math.min(chosen.roomWidthX, Math.max(m.x1, m.x2)))
        const my2 = Math.max(0, Math.min(chosen.roomLengthY, Math.max(m.y1, m.y2)))
        const mwMm = Math.round(mx2 - mx1)
        const mhMm = Math.round(my2 - my1)
        const hitsDoor = (chosen.doors || []).some((d) => {
          const z = getDoorSwingZone(d, chosen.roomWidthX, chosen.roomLengthY)
          return mx1 < z.x2 - 5 && mx2 > z.x1 + 5 && my1 < z.y2 - 5 && my2 > z.y1 + 5
        })
        const hitsPillar = (chosen.pillars || []).some(
          (p) => mx1 < p.x + p.w - 5 && mx2 > p.x + 5 && my1 < p.y + p.h - 5 && my2 > p.y + 5,
        )
        const tooSmall = mwMm < 950 || mhMm < 950
        const sx = tx(rx1 + mx1)
        const sy = ty(ry1 + my2)
        const sw = tx(rx1 + mx2) - sx
        const sh = ty(ry1 + my1) - sy
        ctx.save()
        ctx.fillStyle = tooSmall ? 'rgba(239, 68, 68, 0.20)' : (hitsDoor || hitsPillar ? 'rgba(245, 158, 11, 0.22)' : 'rgba(37, 99, 235, 0.20)')
        ctx.fillRect(sx, sy, sw, sh)
        ctx.strokeStyle = tooSmall ? '#ef4444' : (hitsDoor || hitsPillar ? '#f59e0b' : '#38bdf8')
        ctx.lineWidth = 2.5
        ctx.setLineDash([5, 3])
        ctx.strokeRect(sx, sy, sw, sh)
        ctx.fillStyle = '#ffffff'
        ctx.font = 'bold 12px monospace'
        const statusTag = tooSmall ? ' · Too Small' : (hitsDoor && hitsPillar ? ' · Door & Pillar!' : hitsDoor ? ' · Door Area!' : hitsPillar ? ' · Pillar!' : '')
        ctx.fillText(`${mwMm} × ${mhMm} mm${statusTag}`, sx + 8, sy + 18)
        ctx.restore()
      }

      // Direct Move Door / Pillar visual handles when move_dp tool is active
      if (sketchTool === 'move_dp' && !isFinalLocked) {
        ctx.save()
        ctx.setLineDash([4, 3])
        ctx.lineWidth = 1.6
        ;(chosen.pillars || []).forEach((p, idx) => {
          const px1 = tx(rx1 + p.x)
          const py1 = ty(ry1 + p.y + p.h)
          const pw = Math.max(12, tx(rx1 + p.x + p.w) - px1)
          const ph = Math.max(12, ty(ry1 + p.y) - py1)
          ctx.strokeStyle = '#f59e0b'
          ctx.fillStyle = 'rgba(245, 158, 11, 0.16)'
          ctx.fillRect(px1, py1, pw, ph)
          ctx.strokeRect(px1, py1, pw, ph)
          ctx.fillStyle = '#fbbf24'
          ctx.font = 'bold 10px sans-serif'
          ctx.fillText(`✋ ${p.label || `P${idx + 1}`}`, px1 + 3, py1 - 4)
        })
        ;(chosen.doors || []).forEach((d, idx) => {
          const z = getDoorSwingZone(d, chosen.roomWidthX, chosen.roomLengthY)
          const dx1 = tx(rx1 + z.x1)
          const dy1 = ty(ry1 + z.y2)
          const dw = Math.max(14, tx(rx1 + z.x2) - dx1)
          const dh = Math.max(14, ty(ry1 + z.y1) - dy1)
          ctx.strokeStyle = '#22c55e'
          ctx.fillStyle = 'rgba(34, 197, 94, 0.15)'
          ctx.fillRect(dx1, dy1, dw, dh)
          ctx.strokeRect(dx1, dy1, dw, dh)
          ctx.fillStyle = '#4ade80'
          ctx.font = 'bold 10px sans-serif'
          ctx.fillText(`✋ D${idx + 1}`, dx1 + 3, dy1 - 4)
        })
        ctx.restore()
      }
    }

    // Move Views dashed grab frames & Sheet Border resize handles when move_views tool is active
    if (sketchTool === 'move_views' && chosen && !isFinalLocked) {
      const { viewBoxes, sheetBox } = getCadSheetLayoutCoords(chosen)
      ctx.save()
      const bx1 = tx(sheetBox.x1)
      const bx2 = tx(sheetBox.x2)
      const by1 = ty(sheetBox.y2)
      const by2 = ty(sheetBox.y1)
      ctx.strokeStyle = '#f59e0b'
      ctx.lineWidth = 2
      ctx.setLineDash([8, 5])
      ctx.strokeRect(bx1, by1, Math.max(20, bx2 - bx1), Math.max(20, by2 - by1))
      ctx.setLineDash([])
      ctx.fillStyle = '#f59e0b'
      for (const [hx, hy] of [
        [bx1, by1],
        [bx2, by1],
        [bx1, by2],
        [bx2, by2],
        [(bx1 + bx2) * 0.5, by1],
        [(bx1 + bx2) * 0.5, by2],
        [bx1, (by1 + by2) * 0.5],
        [bx2, (by1 + by2) * 0.5],
      ]) {
        ctx.fillRect(hx - 5, hy - 5, 10, 10)
      }
      ctx.font = 'bold 11px sans-serif'
      const sbLbl = `✥ Resize SHEET BORDER (${Math.round(sheetBox.x2 - sheetBox.x1)}×${Math.round(sheetBox.y2 - sheetBox.y1)})`
      ctx.fillStyle = 'rgba(15, 23, 42, 0.92)'
      ctx.fillRect(bx1 + 6, by2 - 24, ctx.measureText(sbLbl).width + 14, 19)
      ctx.fillStyle = '#fcd34d'
      ctx.fillText(sbLbl, bx1 + 12, by2 - 11)

      ctx.setLineDash([7, 4])
      ctx.lineWidth = 2
      ;(Object.keys(viewBoxes) as CadViewKey[]).forEach((vk) => {
        const vb = viewBoxes[vk]
        const vx1 = tx(vb.x1)
        const vy1 = ty(vb.y2)
        const vw = Math.max(30, tx(vb.x2) - vx1)
        const vh = Math.max(30, ty(vb.y1) - vy1)
        ctx.strokeStyle = '#06b6d4'
        ctx.fillStyle = 'rgba(6, 182, 212, 0.08)'
        ctx.fillRect(vx1, vy1, vw, vh)
        ctx.strokeRect(vx1, vy1, vw, vh)
        ctx.font = 'bold 11px sans-serif'
        ctx.fillStyle = 'rgba(15, 23, 42, 0.9)'
        ctx.fillRect(vx1 + 4, vy1 + 4, ctx.measureText(`✥ Drag ${vb.label}`).width + 14, 19)
        ctx.fillStyle = '#67e8f9'
        ctx.fillText(`✥ Drag ${vb.label}`, vx1 + 9, vy1 + 17)
      })
      ctx.restore()
    }

    // Selected Sketch highlight + Live Mini-AutoCAD preview + OSNAP indicator
    if (selectedSketchId) {
      const sel = (activeSys.sketchEntities || []).find((s) => s.id === selectedSketchId)
      if (sel) {
        ctx.save()
        ctx.strokeStyle = '#38bdf8'
        ctx.lineWidth = 2
        ctx.setLineDash([4, 3])
        if (sel.kind === 'circle') {
          ctx.beginPath()
          ctx.arc(tx(sel.cx), ty(sel.cy), Math.max(4, sel.r * cam.scale + 4), 0, Math.PI * 2)
          ctx.stroke()
        } else if (sel.kind === 'text') {
          const wEst = Math.max(40, sel.text.length * sel.height * 0.65)
          const sx = tx(sel.x) - 4
          const sy = ty(sel.y + sel.height * 0.7) - 4
          ctx.strokeRect(sx, sy, wEst * cam.scale + 8, Math.max(16, sel.height * cam.scale + 8))
        } else {
          const x1 = Math.min(sel.x1, sel.x2)
          const y1 = Math.min(sel.y1, sel.y2)
          const x2 = Math.max(sel.x1, sel.x2)
          const y2 = Math.max(sel.y1, sel.y2)
          const sx = tx(x1) - 4
          const sy = ty(y2) - 4
          ctx.strokeRect(sx, sy, Math.max(10, tx(x2) - tx(x1) + 8), Math.max(10, ty(y1) - ty(y2) + 8))
        }
        ctx.restore()
      }
    }

    if (selectedCadPart) {
      const b = selectedCadPart.box
      const sx1 = tx(b.x1) - 4
      const sy1 = ty(b.y2) - 4
      const sw = Math.max(12, tx(b.x2) - tx(b.x1) + 8)
      const sh = Math.max(12, ty(b.y1) - ty(b.y2) + 8)
      ctx.save()
      ctx.strokeStyle = '#f59e0b'
      ctx.fillStyle = 'rgba(245, 158, 11, 0.12)'
      ctx.lineWidth = 2.2
      ctx.setLineDash([6, 3])
      ctx.fillRect(sx1, sy1, sw, sh)
      ctx.strokeRect(sx1, sy1, sw, sh)
      ctx.setLineDash([])
      const pill = `✎ ${selectedCadPart.label}`
      ctx.font = 'bold 11px monospace'
      const pw = ctx.measureText(pill).width + 12
      ctx.fillStyle = 'rgba(15, 23, 42, 0.92)'
      ctx.fillRect(sx1, sy1 - 22, pw, 19)
      ctx.strokeStyle = '#f59e0b'
      ctx.lineWidth = 1
      ctx.strokeRect(sx1, sy1 - 22, pw, 19)
      ctx.fillStyle = '#fef3c7'
      ctx.fillText(pill, sx1 + 6, sy1 - 9)
      ctx.restore()
    }

    const hov = hoverDxfRef.current
    const draftP1 = sketchDraftStartRef.current
    if (draftP1 && hov && !isFinalLocked) {
      const useOrtho = orthoMode && (sketchTool === 'line' || sketchTool === 'dim')
      const constrained = useOrtho ? applyOrthoConstraint(draftP1.x, draftP1.y, hov.x, hov.y) : { x: hov.x, y: hov.y }
      const typedVal = Number(typedLenBuf)
      const endPt =
        Number.isFinite(typedVal) && typedVal > 0 && (sketchTool === 'line' || sketchTool === 'circle' || sketchTool === 'dim')
          ? pointAlongDirection(draftP1.x, draftP1.y, constrained.x, constrained.y, typedVal)
          : constrained

      const col = pal[sketchColor] || pal[7]
      ctx.save()
      ctx.strokeStyle = col
      ctx.fillStyle = col
      ctx.lineWidth = 1.8
      if (sketchDashed) ctx.setLineDash([5, 4])

      let hudLabel = ''
      if (sketchTool === 'line') {
        ctx.beginPath()
        ctx.moveTo(tx(draftP1.x), ty(draftP1.y))
        ctx.lineTo(tx(endPt.x), ty(endPt.y))
        ctx.stroke()
        const len = Math.round(Math.hypot(endPt.x - draftP1.x, endPt.y - draftP1.y))
        hudLabel = `${len} mm${orthoMode ? ' [ORTHO]' : ''}`
      } else if (sketchTool === 'rect') {
        const x1 = Math.min(draftP1.x, endPt.x)
        const y1 = Math.min(draftP1.y, endPt.y)
        const x2 = Math.max(draftP1.x, endPt.x)
        const y2 = Math.max(draftP1.y, endPt.y)
        ctx.strokeRect(tx(x1), ty(y2), tx(x2) - tx(x1), ty(y1) - ty(y2))
        hudLabel = `${Math.round(x2 - x1)} × ${Math.round(y2 - y1)} mm`
      } else if (sketchTool === 'circle') {
        const rad = Math.max(10, Math.round(Math.hypot(endPt.x - draftP1.x, endPt.y - draftP1.y)))
        ctx.beginPath()
        ctx.arc(tx(draftP1.x), ty(draftP1.y), Math.max(2, rad * cam.scale), 0, Math.PI * 2)
        ctx.stroke()
        hudLabel = `R = ${rad} mm`
      } else if (sketchTool === 'dim') {
        ctx.beginPath()
        ctx.moveTo(tx(draftP1.x), ty(draftP1.y))
        ctx.lineTo(tx(endPt.x), ty(endPt.y))
        ctx.stroke()
        const dist = Math.round(Math.hypot(endPt.x - draftP1.x, endPt.y - draftP1.y))
        hudLabel = `DIM ${dist} mm`
      }
      ctx.setLineDash([])
      if (typedLenBuf) hudLabel = `Type Length: ${typedLenBuf} mm (Enter)`
      if (hudLabel) {
        const hx = tx(endPt.x) + 12
        const hy = ty(endPt.y) - 18
        ctx.font = 'bold 11px monospace'
        const tw = ctx.measureText(hudLabel).width + 12
        ctx.fillStyle = 'rgba(15, 23, 42, 0.9)'
        ctx.fillRect(hx, hy - 12, tw, 20)
        ctx.strokeStyle = '#38bdf8'
        ctx.lineWidth = 1
        ctx.strokeRect(hx, hy - 12, tw, 20)
        ctx.fillStyle = '#f8fafc'
        ctx.fillText(hudLabel, hx + 6, hy + 2)
      }
      ctx.restore()
    }

    if (snapMode && hov?.snap && (showDrawTools || sketchTool !== 'pan') && sketchTool !== 'pan' && sketchTool !== 'select' && sketchTool !== 'move_dp' && !isFinalLocked) {
      const sp = hov.snap
      const sx = tx(sp.x)
      const sy = ty(sp.y)
      ctx.save()
      ctx.strokeStyle = sp.kind === 'center' ? '#06b6d4' : '#22c55e'
      ctx.lineWidth = 2
      if (sp.kind === 'mid') {
        ctx.beginPath()
        ctx.moveTo(sx, sy - 6)
        ctx.lineTo(sx - 5.5, sy + 5)
        ctx.lineTo(sx + 5.5, sy + 5)
        ctx.closePath()
        ctx.stroke()
      } else if (sp.kind === 'center') {
        ctx.beginPath()
        ctx.arc(sx, sy, 5.5, 0, Math.PI * 2)
        ctx.stroke()
      } else {
        ctx.strokeRect(sx - 5, sy - 5, 10, 10)
      }
      ctx.restore()
    }
  }, [darkCad, hiddenLayers, parsed.entities, chosen, sameRoomMode, isMultiSystem, allSystemLayouts, safeSysIdx, activeSys.zoneRect, activeSys.systemName, activeSys.sketchEntities, activeSys.viewOffsets, dragSelectZoneMode, showZoneNumbers, pairwiseSystemOverlaps, sketchTool, sketchColor, sketchDashed, orthoMode, snapMode, showDrawTools, selectedSketchId, selectedCadPart, typedLenBuf, isFinalLocked])

  const applyCameraPreset = useCallback(
    (mode: CamMode) => {
      setActiveCamMode(mode)
      userPannedZoomedRef.current = false
      const canvas = canvasRef.current
      if (!canvas) return
      const cw = canvas.clientWidth
      const ch = canvas.clientHeight
      if (cw <= 0 || ch <= 0) return

      const layerFilter =
        mode === 'plan'
          ? new Set(['WALLS', 'DOORS', 'COMPACTOR_UNITS', 'AISLE'])
          : mode === 'elev'
            ? new Set(['ELEVATION'])
            : mode === 'iso'
              ? new Set(['ISOMETRIC'])
              : mode === 'table'
                ? new Set(['TABLE', 'TITLE_BLOCK'])
                : null

      let minX = Infinity
      let minY = Infinity
      let maxX = -Infinity
      let maxY = -Infinity
      const touch = (x?: number, y?: number) => {
        if (x === undefined || y === undefined || !Number.isFinite(x) || !Number.isFinite(y)) return
        if (x < minX) minX = x
        if (y < minY) minY = y
        if (x > maxX) maxX = x
        if (y > maxY) maxY = y
      }

      for (const e of parsed.entities) {
        if (layerFilter && !layerFilter.has(e.layer)) continue
        if (e.type === 'POLYLINE') {
          for (const [px, py] of e.pts) touch(px, py)
        } else if (e.type === 'CIRCLE' || e.type === 'ARC') {
          const r = e.h || 0
          if (e.x1 !== undefined && e.y1 !== undefined) {
            touch(e.x1 - r, e.y1 - r)
            touch(e.x1 + r, e.y1 + r)
          }
        } else {
          touch(e.x1, e.y1)
          touch(e.x2, e.y2)
          touch(e.x3, e.y3)
        }
      }

      if (!Number.isFinite(minX)) {
        minX = 0
        minY = 0
        maxX = 18500
        maxY = 12800
      } else {
        const padL = mode === 'plan' ? 1250 : mode === 'elev' ? 900 : mode === 'iso' ? 650 : mode === 'table' ? 260 : 220
        const padR = mode === 'plan' ? 950 : mode === 'elev' ? 950 : mode === 'iso' ? 1050 : mode === 'table' ? 260 : 220
        const padB = mode === 'plan' ? 1350 : mode === 'elev' ? 800 : mode === 'iso' ? 850 : mode === 'table' ? 260 : 220
        const padT = mode === 'plan' ? 950 : mode === 'elev' ? 950 : mode === 'iso' ? 500 : mode === 'table' ? 260 : 220
        minX -= padL
        minY -= padB
        maxX += padR
        maxY += padT
      }

      const scale = Math.min((cw - 32) / Math.max(1, maxX - minX), (ch - 32) / Math.max(1, maxY - minY))
      camRef.current = {
        scale,
        ox: (cw - (maxX - minX) * scale) / 2 - minX * scale,
        oy: ch - (ch - (maxY - minY) * scale) / 2 + minY * scale,
      }
      drawCanvas()
    },
    [parsed.entities, drawCanvas],
  )

  useEffect(() => {
    setImportedDxfStr(null)
    setImportedFileName(null)
    const sysChanged = prevCamSysIdxRef.current !== safeSysIdx
    prevCamSysIdxRef.current = safeSysIdx
    // Never shift/jump the user's current view while editing fields! Only auto-frame on initial load or system switch.
    if (!camInitializedRef.current || sysChanged) {
      camInitializedRef.current = true
      applyCameraPreset(activeCamMode)
    }
  }, [generatedDxfStr, safeSysIdx]) // eslint-disable-line react-hooks/exhaustive-deps

  useEffect(() => {
    const t = setTimeout(() => {
      if (!userPannedZoomedRef.current) applyCameraPreset(activeCamMode)
    }, 180)
    return () => clearTimeout(t)
  }, [controlsHidden, sidebarHidden, fullViewOnly]) // eslint-disable-line react-hooks/exhaustive-deps

  useEffect(() => {
    drawCanvas()
    drawCanvasRef.current = drawCanvas
  }, [drawCanvas])

  useEffect(() => {
    const canvas = canvasRef.current
    if (!canvas) return
    const handleWheel = (e: WheelEvent) => {
      e.preventDefault()
      e.stopPropagation()
      userPannedZoomedRef.current = true
      const rect = canvas.getBoundingClientRect()
      const mx = e.clientX - rect.left
      const my = e.clientY - rect.top
      const factor = e.deltaY < 0 ? 1.15 : 0.87
      camRef.current.ox = mx - (mx - camRef.current.ox) * factor
      camRef.current.oy = my - (my - camRef.current.oy) * factor
      camRef.current.scale *= factor
      drawCanvasRef.current()
    }
    canvas.addEventListener('wheel', handleWheel, { passive: false })
    return () => canvas.removeEventListener('wheel', handleWheel)
  }, [])

  useEffect(() => {
    sketchDraftStartRef.current = null
    setTypedLenBuf('')
    setSelectedSketchId(null)
    setSelectedCadPart(null)
    setPendingTextPrompt(null)
  }, [safeSysIdx, isFinalLocked])

  const screenToDxf = useCallback(
    (clientX: number, clientY: number, allowSnap = true) => {
      const canvas = canvasRef.current
      if (!canvas) return { x: 0, y: 0, rawX: 0, rawY: 0, snap: null as SnapPoint | null }
      const rect = canvas.getBoundingClientRect()
      const mx = clientX - rect.left
      const my = clientY - rect.top
      const cam = camRef.current
      const rawX = (mx - cam.ox) / cam.scale
      const rawY = (cam.oy - my) / cam.scale
      const tolMm = Math.max(25, 14 / Math.max(0.001, cam.scale))
      const sp = allowSnap && snapMode ? findNearestSnap(rawX, rawY, snapPoints, tolMm) : null
      return sp
        ? { x: sp.x, y: sp.y, rawX, rawY, snap: sp }
        : { x: Math.round(rawX), y: Math.round(rawY), rawX, rawY, snap: null as SnapPoint | null }
    },
    [snapMode, snapPoints],
  )

  const commitTwoPointSketch = useCallback(
    (
      toolKind: 'line' | 'rect' | 'circle' | 'dim',
      p1: { x: number; y: number },
      p2: { x: number; y: number },
      typedOverrideMm?: number,
    ) => {
      if (isFinalLocked) return
      const useOrtho = orthoMode && (toolKind === 'line' || toolKind === 'dim')
      const constrained = useOrtho ? applyOrthoConstraint(p1.x, p1.y, p2.x, p2.y) : p2
      const finalPt =
        typedOverrideMm && typedOverrideMm > 0 && (toolKind === 'line' || toolKind === 'circle' || toolKind === 'dim')
          ? pointAlongDirection(p1.x, p1.y, constrained.x, constrained.y, typedOverrideMm)
          : constrained
      const id = `sk_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`
      let nextEnt: CadSketchEntity | null = null
      if (toolKind === 'line') {
        if (Math.hypot(finalPt.x - p1.x, finalPt.y - p1.y) < 5) return
        nextEnt = {
          id,
          kind: 'line',
          color: sketchColor,
          dashed: sketchDashed || undefined,
          x1: Math.round(p1.x),
          y1: Math.round(p1.y),
          x2: Math.round(finalPt.x),
          y2: Math.round(finalPt.y),
        }
      } else if (toolKind === 'rect') {
        const x1 = Math.round(Math.min(p1.x, finalPt.x))
        const y1 = Math.round(Math.min(p1.y, finalPt.y))
        const x2 = Math.round(Math.max(p1.x, finalPt.x))
        const y2 = Math.round(Math.max(p1.y, finalPt.y))
        if (x2 - x1 < 5 || y2 - y1 < 5) return
        nextEnt = { id, kind: 'rect', color: sketchColor, dashed: sketchDashed || undefined, x1, y1, x2, y2 }
      } else if (toolKind === 'circle') {
        const r = Math.round(Math.hypot(finalPt.x - p1.x, finalPt.y - p1.y))
        if (r < 5) return
        nextEnt = { id, kind: 'circle', color: sketchColor, dashed: sketchDashed || undefined, cx: Math.round(p1.x), cy: Math.round(p1.y), r }
      } else if (toolKind === 'dim') {
        if (Math.hypot(finalPt.x - p1.x, finalPt.y - p1.y) < 10) return
        nextEnt = {
          id,
          kind: 'dim',
          color: sketchColor || 1,
          x1: Math.round(p1.x),
          y1: Math.round(p1.y),
          x2: Math.round(finalPt.x),
          y2: Math.round(finalPt.y),
        }
      }
      if (nextEnt) {
        commitSketchEntities([...(activeSys.sketchEntities || []), nextEnt])
      }
    },
    [isFinalLocked, orthoMode, sketchColor, sketchDashed, activeSys.sketchEntities, commitSketchEntities],
  )

  useEffect(() => {
    const onKey = (ev: KeyboardEvent) => {
      const tag = (ev.target as HTMLElement | null)?.tagName
      if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT') return

      if ((ev.ctrlKey || ev.metaKey) && !ev.altKey) {
        const k = ev.key.toLowerCase()
        if (k === 'z' && !ev.shiftKey) {
          ev.preventDefault()
          handleSketchUndo()
          return
        }
        if (k === 'y' || (k === 'z' && ev.shiftKey)) {
          ev.preventDefault()
          handleSketchRedo()
          return
        }
      }

      if (ev.key === 'F8') {
        ev.preventDefault()
        setOrthoMode((v) => !v)
        return
      }
      if (ev.key === 'F3') {
        ev.preventDefault()
        setSnapMode((v) => !v)
        return
      }

      if (sketchDraftStartRef.current && !isFinalLocked && (sketchTool === 'line' || sketchTool === 'circle' || sketchTool === 'dim')) {
        if (/^[0-9.]$/.test(ev.key) && !ev.ctrlKey && !ev.metaKey && !ev.altKey) {
          ev.preventDefault()
          setTypedLenBuf((b) => (b.length < 7 ? b + ev.key : b))
          return
        }
        if (ev.key === 'Backspace') {
          ev.preventDefault()
          setTypedLenBuf((b) => b.slice(0, -1))
          return
        }
        if (ev.key === 'Enter') {
          const val = Number(typedLenBuf)
          if (Number.isFinite(val) && val > 0) {
            ev.preventDefault()
            const p1 = sketchDraftStartRef.current
            const hov = hoverDxfRef.current || { x: p1.x + 1000, y: p1.y }
            commitTwoPointSketch(sketchTool, p1, hov, val)
            sketchDraftStartRef.current = null
            setTypedLenBuf('')
            drawCanvasRef.current()
            return
          }
        }
      }

      if ((ev.key === 'Delete' || ev.key === 'Backspace') && selectedSketchId && !isFinalLocked) {
        ev.preventDefault()
        handleDeleteSelectedSketch()
        return
      }

      if (ev.key === 'Escape') {
        if (pendingTextPrompt) {
          setPendingTextPrompt(null)
          return
        }
        if (sketchDraftStartRef.current) {
          sketchDraftStartRef.current = null
          setTypedLenBuf('')
          drawCanvasRef.current()
          return
        }
        if (dragSelectZoneMode) {
          zoneMarqueeRef.current = null
          setDragSelectZoneMode(false)
          return
        }
        if (sketchTool !== 'pan') {
          setSketchTool('pan')
          setSelectedSketchId(null)
          return
        }
        if (fullViewOnly) {
          setFullViewOnly(false)
        }
        return
      }

      if (ev.ctrlKey || ev.metaKey || ev.altKey) return
      const low = ev.key.toLowerCase()
      if (low === 'f') {
        ev.preventDefault()
        setFullViewOnly((v) => !v)
      } else if (!isFinalLocked) {
        if (low === 'l') {
          ev.preventDefault()
          setShowDrawTools(true)
          setSketchTool('line')
          sketchDraftStartRef.current = null
          setTypedLenBuf('')
        } else if (low === 'r') {
          ev.preventDefault()
          setShowDrawTools(true)
          setSketchTool('rect')
          sketchDraftStartRef.current = null
          setTypedLenBuf('')
        } else if (low === 'c') {
          ev.preventDefault()
          setShowDrawTools(true)
          setSketchTool('circle')
          sketchDraftStartRef.current = null
          setTypedLenBuf('')
        } else if (low === 't') {
          ev.preventDefault()
          setShowDrawTools(true)
          setSketchTool('text')
          sketchDraftStartRef.current = null
          setTypedLenBuf('')
        } else if (low === 'd') {
          ev.preventDefault()
          setShowDrawTools(true)
          setSketchTool('dim')
          sketchDraftStartRef.current = null
          setTypedLenBuf('')
        } else if (low === 'v') {
          ev.preventDefault()
          setShowDrawTools(true)
          setSketchTool('select')
          sketchDraftStartRef.current = null
          setTypedLenBuf('')
        }
      }
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [
    fullViewOnly,
    isFinalLocked,
    sketchTool,
    typedLenBuf,
    selectedSketchId,
    pendingTextPrompt,
    dragSelectZoneMode,
    handleSketchUndo,
    handleSketchRedo,
    handleDeleteSelectedSketch,
    commitTwoPointSketch,
  ])

  useEffect(() => {
    const onResize = () => {
      if (!userPannedZoomedRef.current) applyCameraPreset(activeCamMode)
    }
    window.addEventListener('resize', onResize)
    return () => window.removeEventListener('resize', onResize)
  }, [activeCamMode, applyCameraPreset])

  const loadCadActivity = useCallback(async () => {
    if (!session?.token || !resolvedOrgId || resolvedOrgId === 'default') return
    setActivityLoading(true)
    try {
      const list = await api.activityList(session.token, resolvedOrgId, 120)
      setActivityItems(Array.isArray(list) ? list : [])
    } catch {
      /* ignore transient fetch errors */
    } finally {
      setActivityLoading(false)
    }
  }, [session?.token, resolvedOrgId])

  useEffect(() => {
    if (showActivityModal) {
      void loadCadActivity()
    }
  }, [showActivityModal, loadCadActivity])

  const resetDefaults = (openFloorOnly = false) => {
    if (openFloorOnly) {
      updateActiveSys((prev) => ({
        ...prev,
        selectedRankIdx: 0,
        roomX: '',
        roomY: '',
        doors: [],
        autoBays: false,
        autoUnits: false,
        orientationPref: 'horizontal',
        aisleSidePref: 'start',
        handleSidePref: 'auto',
      }))
      return
    }
    setClientName('')
    setDwgNo('')
    setDrawingName('')
    setActiveSavedId(null)
    setIsFinalLocked(false)
    setSystems([createDefaultSystemState(0, 'System A')])
    setActiveSysIdx(0)
  }

  const handleStartNewBlankDrawing = (silent?: unknown) => {
    const defSys = [createDefaultSystemState(0, 'System A')]
    setImportQtnId('')
    setImportedDxfStr(null)
    setImportedFileName(null)
    setClientName('')
    setDwgNo('')
    setDrawingName('')
    setActiveSavedId(null)
    setIsFinalLocked(false)
    setSameRoomMode(false)
    setSystems(defSys)
    setActiveSysIdx(0)
    clearActiveCadSession(resolvedOrgId)
    markSavedBaseline('', '', '', false, defSys)
    if (silent !== true) toast('Started a fresh editable CAD drawing.')
  }

  // Linked drafts follow quotation metadata without resetting their hand-edited geometry.
  const linkedSystems = (saved: CadSystemState[], project?: Project, locked = false) => {
    const source = project?.summary?.systems
    if (locked || !Array.isArray(source)) return saved
    return saved.map((sys, index) => {
      const row = sys.quotationSystemId != null
        ? source.find(item => String(item.id) === sys.quotationSystemId)
        : source[index]
      if (!row) return sys
      const useName = !sys.customSystemName && (sys.quotationSystemId != null || /^system [a-z]$/i.test(sys.systemName))
      return {
        ...sys,
        quotationSystemId: row.id != null ? String(row.id) : undefined,
        systemName: useName && row.name ? row.name : sys.systemName,
        customSystemName: !useName,
        setCount: sys.customSetCount ? sys.setCount : String(cadSetCount(row.quantity ?? sys.setCount)),
      }
    })
  }

  const applyAllSystemsFromQtn = (proj: Project, ignoreSavedCad = false) => {
    const savedOnProj = proj.summary?.cad_layout
    const localMatch = findLocalCadForProject(resolvedOrgId, proj.id)
    const serverTime = savedOnProj?.savedAt ? new Date(savedOnProj.savedAt).getTime() : 0
    const localTime = localMatch?.savedAt ? new Date(localMatch.savedAt).getTime() : 0
    const hasServer = Boolean(savedOnProj && Array.isArray(savedOnProj.systems) && savedOnProj.systems.length > 0)
    const hasLocal = Boolean(localMatch && Array.isArray(localMatch.systems) && localMatch.systems.length > 0)

    const applySnapshotState = (
      cName: string,
      dNo: string,
      dName: string,
      savedId: string | null,
      locked: boolean,
      sysList: CadSystemState[],
      sRoom: boolean,
    ) => {
      setClientName(cName)
      setDwgNo(dNo)
      sysList = linkedSystems(sysList, proj, locked)
      if (!locked) dName = cadDrawingTitle(dName || proj.name)
      setDrawingName(dName)
      setActiveSavedId(savedId)
      setIsFinalLocked(locked)
      setSystems(sysList)
      setSameRoomMode(sRoom)
      setActiveSysIdx(0)
      markSavedBaseline(cName, dNo, dName, sRoom, sysList)
    }

    if (!ignoreSavedCad && (hasServer || hasLocal)) {
      const useLocal = hasLocal && (!hasServer || (localTime >= serverTime && !(savedOnProj?.isFinal && !localMatch?.isFinal)))
      if (useLocal && localMatch) {
        applySnapshotState(
          String(localMatch.clientName || resolveProjectClientName(proj) || ''),
          String(localMatch.dwgNo || proj.summary?.client_info?.qtn_no || proj.name || ''),
          String(localMatch.drawingName || localMatch.title || ''),
          localMatch.id,
          Boolean(localMatch.isFinal),
          localMatch.systems,
          Boolean(localMatch.sameRoomMode),
        )
        toast(
          localMatch.isFinal
            ? `Opened Final Saved CAD drawing (read-only) for ${proj.summary?.client_info?.qtn_no || proj.name}`
            : `Loaded saved CAD layout (click ↻ Fresh QTN to re-fetch QTN values)`,
        )
        return
      }
      if (hasServer && savedOnProj) {
        applySnapshotState(
          String(savedOnProj.clientName ?? resolveProjectClientName(proj) ?? ''),
          String(savedOnProj.dwgNo ?? proj.summary?.client_info?.qtn_no ?? proj.name ?? ''),
          String(savedOnProj.drawingName ?? ''),
          proj.id ? `qtn_${proj.id}` : null,
          Boolean(savedOnProj.isFinal),
          savedOnProj.systems,
          Boolean((savedOnProj as any).sameRoomMode),
        )
        toast(
          savedOnProj.isFinal
            ? `Opened Final Saved CAD drawing (read-only) for ${proj.summary?.client_info?.qtn_no || proj.name}`
            : `Loaded saved CAD layout (click ↻ Fresh QTN to re-fetch QTN values)`,
        )
        return
      }
    }
    if (ignoreSavedCad && savedOnProj?.isFinal) {
      toast('This quotation has a Final Saved CAD drawing which is locked.', 'err')
      return
    }

    const rawSysList: any[] = proj.summary?.systems?.length ? proj.summary.systems :
      (proj.summary?.quotation_sets || []).map((q: any) => ({ name: q.system_title, quantity: q.quantity }))
    const count = Math.max(1, rawSysList.length)
    const fallbackClient = resolveProjectClientName(proj)

    let resolvedClient = ''
    let resolvedDwg = ''
    const nextSystems: CadSystemState[] = []

    for (let i = 0; i < count; i++) {
      const specs = extractQtnSpecsForCad(proj, wb || null, i, fallbackClient)
      if (i === 0) {
        resolvedClient = specs.clientName
        resolvedDwg = specs.dwgNo
      }
      const parts: string[] = []
      if (specs.sffuQty > 0) parts.push(`${specs.sffuQty} SFFU`)
      if (specs.dfmuQty > 0) parts.push(`${specs.dfmuQty} DFMU`)
      if (specs.sfmuQty > 0) parts.push(`${specs.sfmuQty} SFMU`)
      if (specs.dfmudQty > 0) parts.push(`${specs.dfmudQty} DFMU-D`)
      const qtnFacesSummary =
        specs.totalFaces > 0
          ? `${parts.join(' + ')} = ${specs.totalFaces} Faces · ${specs.trackCount} Tracks`
          : undefined

      nextSystems.push({
        systemName: String(rawSysList[i]?.name || `System ${String.fromCharCode(65 + i)}`),
        setCount: String(cadSetCount(rawSysList[i]?.quantity)),
        quotationSystemId: rawSysList[i]?.id != null ? String(rawSysList[i].id) : undefined,
        // Room X/Y/H & clearances stay blank when QTN has no room values; System Height takes QTN C3
        roomX: '',
        roomY: '',
        roomH: '',
        systemHeightMm: specs.hasExplicitHeight ? String(specs.systemHeightMm) : '',
        topClearMm: '',
        baseTrackMm: '160',
        totalWidthInput: specs.hasExplicitBays && specs.totalWidthMm > 0 ? String(specs.totalWidthMm) : '',
        doors: [],
        autoBays: false,
        allowedBays: [1170, 915, 750],
        manualBayWidths: specs.hasExplicitBays ? specs.bayWidths.map(String) : [''],
        autoUnits: false,
        includeStartSffu: specs.includeStartSffu,
        orientationPref: 'horizontal',
        aisleSidePref: 'start',
        handleSidePref: 'auto',
        handleDepthMm: '200',
        handleGapMm: '600',
        backGapMm: '',
        sffuDepth: specs.hasExplicitSffuDepth ? String(specs.sffuDepth) : '',
        dfmuDepth: specs.hasExplicitDfmuDepth ? String(specs.dfmuDepth) : '',
        sfmuDepth: specs.hasExplicitSfmuDepth ? String(specs.sfmuDepth) : '',
        endUnitPref: specs.endUnitPref,
        manualDfmuQty: specs.hasExplicitDfmuQty ? String(specs.dfmuQty) : '',
        compartmentsPref: specs.hasExplicitCompartments ? String(specs.compartments) : '',
        walkingMm: '',
        trackCount: specs.hasExplicitTracks ? String(specs.trackCount) : '',
        trackSideOffset: '',
        selectedRankIdx: 0,
        qtnFacesSummary,
      })
    }

    const nextDName = cadDrawingTitle(proj.name || resolvedDwg || '')
    setClientName(resolvedClient)
    setDwgNo(resolvedDwg)
    setDrawingName(nextDName)
    setActiveSavedId(proj.id ? `qtn_${proj.id}` : null)
    setIsFinalLocked(false)
    setSameRoomMode(false)
    setSystems(nextSystems)
    setActiveSysIdx(0)
    markSavedBaseline(resolvedClient, resolvedDwg, nextDName, false, nextSystems)

    const first = nextSystems[0]
    toast(
      `Loaded ${resolvedDwg || proj.name || 'QTN'}${resolvedClient ? ` · ${resolvedClient}` : ''} (${nextSystems.length} ${
        nextSystems.length === 1 ? 'System' : 'Systems'
      }${first?.systemHeightMm ? `, ${first.systemHeightMm}mm H` : ''})`,
    )
  }

  const handleImportFromQtn = async (projId: string, ignoreSavedCad = false) => {
    if (!projId) {
      toast('Select a quotation first.', 'err')
      return
    }
    setLoadingQtn(true)
    try {
      const existing = currentProject?.id === projId ? currentProject : projects.find((p) => p.id === projId)
      const hasFullQtnPayload = Boolean(
        existing?.template_snapshot?.definition &&
          existing?.inputs &&
          Object.keys(existing.inputs).length > 0 &&
          existing?.summary,
      )
      const fullProj = hasFullQtnPayload && existing ? existing : await api.projectGet(session.token, projId)
      applyAllSystemsFromQtn(fullProj, ignoreSavedCad)
    } catch (e) {
      toast(`Failed to load quotation: ${(e as Error).message}`, 'err')
    } finally {
      setLoadingQtn(false)
    }
  }

  useEffect(() => {
    if (!launchTarget?.seq) return
    if (launchTarget.seq === getLastConsumedCadLaunchSeq(resolvedOrgId)) return
    markCadLaunchSeqConsumed(resolvedOrgId, launchTarget.seq)

    if (launchTarget.isBlank) {
      handleStartNewBlankDrawing(true)
      return
    }
    if (launchTarget.cadId) {
      const latestSaved = loadLocalSavedCad(resolvedOrgId)
      const foundSnap =
        latestSaved.find((s) => s.id === launchTarget.cadId) ||
        remoteDrawings.find((s) => s.id === launchTarget.cadId) ||
        savedLayouts.find((s) => s.id === launchTarget.cadId)
      if (foundSnap) {
        // Also compare with linked server project in case another device saved a newer snapshot
        const linkedSrvProj = foundSnap.qtnId ? projects.find((p) => p.id === foundSnap.qtnId) : undefined
        const srvCad = linkedSrvProj?.summary?.cad_layout
        const srvTime = srvCad?.savedAt ? new Date(srvCad.savedAt).getTime() : 0
        const locTime = foundSnap.savedAt ? new Date(foundSnap.savedAt).getTime() : 0
        if (srvCad && Array.isArray(srvCad.systems) && srvCad.systems.length > 0 && (srvTime > locTime || (srvCad.isFinal && !foundSnap.isFinal))) {
          const cN = String(srvCad.clientName ?? foundSnap.clientName ?? '')
          const dNo = String(srvCad.dwgNo ?? foundSnap.dwgNo ?? '')
          const dNm = cadDrawingTitle(String(srvCad.drawingName || foundSnap.drawingName || linkedSrvProj?.name || foundSnap.title || ''))
          const sR = Boolean((srvCad as any).sameRoomMode ?? foundSnap.sameRoomMode)
          setClientName(cN)
          setDwgNo(dNo)
          setDrawingName(dNm)
          setActiveSavedId(foundSnap.id)
          setIsFinalLocked(Boolean(srvCad.isFinal))
          setSameRoomMode(sR)
          const restored = linkedSystems(srvCad.systems, linkedSrvProj, Boolean(srvCad.isFinal))
          setSystems(restored)
          setImportQtnId(foundSnap.qtnId || '')
          setActiveSysIdx(0)
          markSavedBaseline(cN, dNo, dNm, sR, restored)
          return
        }
        const cN = foundSnap.clientName || ''
        const dNo = foundSnap.dwgNo || ''
        const dNm = foundSnap.qtnId ? cadDrawingTitle(foundSnap.drawingName || linkedSrvProj?.name || foundSnap.title) : foundSnap.drawingName || foundSnap.title || ''
        const sR = Boolean(foundSnap.sameRoomMode)
        setClientName(cN)
        setDwgNo(dNo)
        setDrawingName(dNm)
        setActiveSavedId(foundSnap.id)
        setIsFinalLocked(Boolean(foundSnap.isFinal))
        setSameRoomMode(sR)
        const restored = linkedSystems(foundSnap.systems, linkedSrvProj, Boolean(foundSnap.isFinal))
        setSystems(restored)
        setImportQtnId(foundSnap.qtnId || '')
        setActiveSysIdx(0)
        markSavedBaseline(cN, dNo, dNm, sR, restored)
        return
      }
    }
    if (launchTarget.projectId) {
      setImportQtnId(launchTarget.projectId)
      void handleImportFromQtn(launchTarget.projectId, false)
    }
  }, [launchTarget?.seq]) // eslint-disable-line react-hooks/exhaustive-deps

  const handleSaveCadLayout = async (finalize = false): Promise<boolean> => {
    if (isFinalLocked) {
      toast('This drawing is Final Saved and permanently locked against edits.', 'err')
      return false
    }
    if (finalize) {
      const ok = await confirm({
        title: 'Final Save & Lock CAD Drawing?',
        body: 'Once Final Saved, this CAD drawing cannot be edited. You can still view it, revise it to a new Rev, download .DXF / .PDF, and create Quotations from it.',
        confirmLabel: '🔒 Final Save (Lock)',
      })
      if (!ok) return false
    }
    setSavingLayout(true)
    try {
      const totalBodies = drawingBodies
      const nowIso = new Date().toISOString()
      const linkedProj = importQtnId ? projects.find((p) => p.id === importQtnId) : undefined
      const cleanDrawingName = drawingName.trim()
      const title =
        cleanDrawingName ||
        dwgNo.trim() ||
        clientName.trim() ||
        linkedProj?.summary?.client_info?.qtn_no ||
        linkedProj?.name ||
        `CAD Layout ${new Date().toLocaleDateString('en-IN')}`

      const snapId = activeSavedId || (importQtnId ? `qtn_${importQtnId}` : `cad_${Date.now()}`)
      const snap: SavedCadSnapshot = {
        id: snapId,
        orgId: resolvedOrgId,
        title,
        drawingName: cleanDrawingName || title,
        revision: parseRevision(cleanDrawingName || title).currentRev,
        qtnId: importQtnId || undefined,
        qtnNo: linkedProj?.summary?.client_info?.qtn_no || linkedProj?.name || undefined,
        clientName: clientName.trim(),
        dwgNo: dwgNo.trim(),
        systemCount: systems.length,
        totalBodies,
        systems,
        sameRoomMode,
        isFinal: finalize,
        ...(finalize ? { finalizedAt: nowIso, finalizedBy: session.username } : {}),
        savedAt: nowIso,
        savedBy: session.username,
      }

      const nextSaved = upsertLocalSavedCad(resolvedOrgId, snap)
      setSavedLayouts(nextSaved)
      onDrawingsChanged?.()
      setActiveSavedId(snap.id)
      if (finalize) setIsFinalLocked(true)
      markSavedBaseline(clientName, dwgNo, cleanDrawingName || (drawingName ? '' : ''), sameRoomMode, systems)

      if (resolvedOrgId !== 'default') {
        void api.cadDrawingUpsert(session.token, resolvedOrgId, snap).catch(() => {})
      }

      const summaryLines = allSystemLayouts.map((b) => {
        const res = b.chosen
        return `${b.sys.systemName}: ${res?.bayWidths.join('+') || '—'} mm (${cadSetCount(b.sys.setCount)} sets, ${(res?.bodies || 0) * cadSetCount(b.sys.setCount)} bodies, H=${res?.heightMm || '—'}mm, ${res?.trackCount || 2} Tracks)`
      })

      let persistedToQtn = false
      let qtnSyncErr = ''
      if (importQtnId && resolvedOrgId !== 'default') {
        let acquiredTempLock = false
        try {
          if (!currentProject || currentProject.id !== importQtnId) {
            const lockRes = await api.projectAcquireLock(session.token, importQtnId).catch(() => null)
            if (lockRes && !lockRes.acquired) {
              throw new Error(`Quotation is currently open by @${lockRes.locked_by_username || 'another user'}.`)
            }
            acquiredTempLock = Boolean(lockRes?.acquired)
          }
          const fullProj = await api.projectGet(session.token, importQtnId)
          const nextSummary = {
            ...(fullProj.summary || {}),
            cad_layout: {
              clientName: clientName.trim(),
              dwgNo: dwgNo.trim(),
              drawingName: cleanDrawingName,
              systems,
              sameRoomMode,
              isFinal: finalize,
              ...(finalize ? { finalizedAt: nowIso, finalizedBy: session.username } : {}),
              savedAt: nowIso,
              savedBy: session.username,
            },
          }
          await api.projectUpdate(
            session.token,
            fullProj.id,
            fullProj.name,
            fullProj.status,
            fullProj.inputs,
            fullProj.formula_overrides || {},
            fullProj.total,
            nextSummary,
            `${finalize ? 'Final Saved (Locked)' : 'Saved'} CAD Layout "${title}" (${summaryLines.join(' | ')})`,
          )
          persistedToQtn = true
          await onProjectsChanged?.()
        } catch (err) {
          qtnSyncErr = (err as Error)?.message || 'QTN sync failed'
        } finally {
          if (acquiredTempLock) {
            void api.projectReleaseLock(session.token, importQtnId).catch(() => {})
          }
        }
      }

      if (resolvedOrgId !== 'default') {
        await api
          .logActivity(
            session.token,
            resolvedOrgId,
            'pdf_saved',
            {
              source: 'cad_studio',
              log_kind: 'cad_layout',
              name: title,
              drawing_name: cleanDrawingName || undefined,
              is_final: finalize,
              what: `${finalize ? 'CAD Drawing Final Saved (Locked)' : 'CAD Layout Saved'} (${systems.length} ${systems.length === 1 ? 'System' : 'Systems'})`,
              ...(clientName.trim() ? { buyer_name: clientName.trim() } : {}),
              ...(dwgNo.trim() ? { qtn_no: dwgNo.trim() } : {}),
              total_bodies: totalBodies,
              changes: summaryLines,
            },
            importQtnId || undefined,
          )
          .catch(() => {})
      }

      toast(
        finalize
          ? `🔒 Final Saved "${title}" — drawing is now locked against edits.`
          : persistedToQtn
            ? `Saved CAD layout "${title}" to Quotation & Activity Log.`
            : qtnSyncErr
              ? `Saved locally "${title}" (QTN server sync skipped: ${qtnSyncErr}).`
              : `Saved CAD draft "${title}" (${systems.length} Sys, ${totalBodies} Body) & logged.`,
      )
      if (showActivityModal) void loadCadActivity()
      return true
    } catch (e) {
      toast(`Failed to save CAD layout: ${(e as Error).message}`, 'err')
      return false
    } finally {
      setSavingLayout(false)
    }
  }

  const discardUnsavedCadChanges = useCallback(() => {
    const base = savedBaselineRef.current
    setClientName(base.clientName)
    setDwgNo(base.dwgNo)
    setDrawingName(base.drawingName)
    setSameRoomMode(base.sameRoomMode)
    setSystems(JSON.parse(JSON.stringify(base.systems)))
    setActiveSysIdx(0)
    markSavedBaseline(base.clientName, base.dwgNo, base.drawingName, base.sameRoomMode, base.systems)
  }, [markSavedBaseline])

  useEffect(() => {
    if (cadSaveRef) {
      cadSaveRef.current = () => handleSaveCadLayout(false)
    }
    if (cadDiscardRef) {
      cadDiscardRef.current = discardUnsavedCadChanges
    }
  })

  const requestProtectedAction = (label: string, action: () => void) => {
    if (!cadDirty) {
      action()
      return
    }
    setCadLeaveGuard({ label, action })
  }

  const openStudioNewDrawingModal = () => {
    setNewCadName('')
    setNewCadNo('')
    setNewCadNoTouched(false)
    setNewCadClientSearch('')
    setNewCadClientId('')
    setNewCadClientOpen(false)
    setShowNewCadModal(true)
  }

  const handleConfirmCreateNewInStudio = async () => {
    const dName = newCadName.trim()
    const cName = newCadClientSearch.trim()
    const dNo = newCadNo.trim() || buildOfficialQtnNo(dName)
    if (!dName) {
      toast('Please enter a Drawing Name.', 'err')
      return
    }
    const freshSys = [createDefaultSystemState(0, 'System A')]
    const snapId = `cad_${Date.now()}`
    const snap: SavedCadSnapshot = {
      id: snapId,
      orgId: resolvedOrgId,
      title: dName,
      drawingName: dName,
      revision: parseRevision(dName).currentRev,
      clientId: newCadClientId || undefined,
      clientName: cName,
      dwgNo: dNo,
      systemCount: 1,
      totalBodies: 0,
      systems: freshSys,
      sameRoomMode: false,
      isFinal: false,
      savedAt: new Date().toISOString(),
      savedBy: session.username,
    }
    setSavedLayouts(upsertLocalSavedCad(resolvedOrgId, snap))
    onDrawingsChanged?.()
    if (resolvedOrgId !== 'default') {
      void api.cadDrawingUpsert(session.token, resolvedOrgId, snap).catch(() => {})
    }
    setImportQtnId('')
    setImportedDxfStr(null)
    setImportedFileName(null)
    setClientName(cName)
    setDwgNo(dNo)
    setDrawingName(dName)
    setActiveSavedId(snapId)
    setIsFinalLocked(false)
    setSameRoomMode(false)
    setSystems(freshSys)
    setActiveSysIdx(0)
    markSavedBaseline(cName, dNo, dName, false, freshSys)
    setShowNewCadModal(false)
    toast(`Created new CAD Drawing "${dName}"`)
  }

  const openStudioReviseModal = () => {
    const baseLabel = drawingName.trim() || dwgNo.trim() || clientName.trim() || 'CAD Drawing'
    const info = parseRevision(baseLabel)
    const nextDwg = dwgNo.trim() ? parseRevision(dwgNo.trim()).nextName : buildOfficialQtnNo(info.nextName)
    setRevNameInput(info.nextName)
    setRevDwgNoInput(nextDwg)
    setShowReviseModal(true)
  }

  const handleConfirmStudioRevise = async () => {
    const nm = revNameInput.trim()
    if (!nm) {
      toast('Revision Drawing Name cannot be empty.', 'err')
      return
    }
    const totalBodies = drawingBodies
    const curSnap: SavedCadSnapshot = {
      id: activeSavedId || `cad_${Date.now()}`,
      orgId: resolvedOrgId,
      title: drawingName.trim() || dwgNo.trim() || 'CAD Drawing',
      drawingName: drawingName.trim() || dwgNo.trim() || 'CAD Drawing',
      qtnId: importQtnId || undefined,
      clientName: clientName.trim(),
      dwgNo: dwgNo.trim(),
      systemCount: systems.length,
      totalBodies,
      systems,
      sameRoomMode,
      isFinal: isFinalLocked,
      savedAt: new Date().toISOString(),
      savedBy: session.username,
    }
    const revised = buildRevisedCadSnapshot(curSnap, nm, session.username, revDwgNoInput)
    revised.orgId = resolvedOrgId
    setSavedLayouts(upsertLocalSavedCad(resolvedOrgId, revised))
    onDrawingsChanged?.()
    if (resolvedOrgId !== 'default') {
      void api.cadDrawingUpsert(session.token, resolvedOrgId, revised).catch(() => {})
    }
    setImportQtnId('')
    setClientName(revised.clientName)
    setDwgNo(revised.dwgNo)
    setDrawingName(revised.drawingName || revised.title)
    setActiveSavedId(revised.id)
    setIsFinalLocked(false)
    setSameRoomMode(Boolean(revised.sameRoomMode))
    setSystems(revised.systems)
    setActiveSysIdx(0)
    markSavedBaseline(revised.clientName, revised.dwgNo, revised.drawingName || revised.title, Boolean(revised.sameRoomMode), revised.systems)
    setShowReviseModal(false)
    toast(`Created unlocked Revision "${revised.drawingName}" (Rev ${revised.revision})`)
  }

  const openStudioCopyModal = () => {
    const baseLabel = drawingName.trim() || dwgNo.trim() || clientName.trim() || 'CAD Drawing'
    setCopyNameInput(`${baseLabel} (Copy)`)
    setCopyDwgNoInput(dwgNo.trim() ? `${dwgNo.trim()}-COPY` : '')
    setCopyClientSearchInput(clientName.trim())
    setCopyClientIdInput('')
    setCopyClientOpen(false)
    setShowCopyModal(true)
  }

  const handleConfirmStudioCopy = async () => {
    const nm = copyNameInput.trim()
    if (!nm) {
      toast('Copy Drawing Name cannot be empty.', 'err')
      return
    }
    const totalBodies = drawingBodies
    const curSnap: SavedCadSnapshot = {
      id: activeSavedId || `cad_${Date.now()}`,
      orgId: resolvedOrgId,
      title: drawingName.trim() || dwgNo.trim() || 'CAD Drawing',
      drawingName: drawingName.trim() || dwgNo.trim() || 'CAD Drawing',
      qtnId: importQtnId || undefined,
      clientName: clientName.trim(),
      dwgNo: dwgNo.trim(),
      systemCount: systems.length,
      totalBodies,
      systems,
      sameRoomMode,
      isFinal: isFinalLocked,
      savedAt: new Date().toISOString(),
      savedBy: session.username,
    }
    const copied = buildCopiedCadSnapshot(curSnap, nm, session.username, {
      clientId: copyClientIdInput || undefined,
      clientName: copyClientSearchInput.trim(),
      dwgNo: copyDwgNoInput.trim() || nm,
    })
    copied.orgId = resolvedOrgId
    setSavedLayouts(upsertLocalSavedCad(resolvedOrgId, copied))
    onDrawingsChanged?.()
    if (resolvedOrgId !== 'default') {
      void api.cadDrawingUpsert(session.token, resolvedOrgId, copied).catch(() => {})
    }
    setImportQtnId('')
    setClientName(copied.clientName)
    setDwgNo(copied.dwgNo)
    setDrawingName(copied.drawingName || copied.title)
    setActiveSavedId(copied.id)
    setIsFinalLocked(false)
    setSameRoomMode(Boolean(copied.sameRoomMode))
    setSystems(copied.systems)
    setActiveSysIdx(0)
    markSavedBaseline(copied.clientName, copied.dwgNo, copied.drawingName || copied.title, Boolean(copied.sameRoomMode), copied.systems)
    setShowCopyModal(false)
    toast(`Created independent copy "${copied.drawingName}"`)
  }

  const handleLoadSavedSnapshot = (snap: SavedCadSnapshot) => {
    const cN = snap.clientName || ''
    const dNo = snap.dwgNo || ''
    const dNm = snap.qtnId ? cadDrawingTitle(snap.drawingName || snap.title) : snap.drawingName || snap.title || ''
    const sR = Boolean(snap.sameRoomMode)
    setClientName(cN)
    setDwgNo(dNo)
    setDrawingName(dNm)
    setActiveSavedId(snap.id)
    setIsFinalLocked(Boolean(snap.isFinal))
    setSameRoomMode(sR)
    const restored = linkedSystems(snap.systems, projects.find(p => p.id === snap.qtnId), Boolean(snap.isFinal))
    setSystems(restored)
    setImportQtnId(snap.qtnId || '')
    setActiveSysIdx(0)
    markSavedBaseline(cN, dNo, dNm, sR, restored)
    toast(
      snap.isFinal
        ? `Opened Final Saved drawing "${snap.title}" (read-only).`
        : `Opened saved CAD layout "${snap.title}".`,
    )
  }

  const openCreateQtnModal = () => {
    const matchedClient = clientName.trim()
      ? savedClients.find((c) => c.name.trim().toLowerCase() === clientName.trim().toLowerCase())
      : undefined
    const suggestedName =
      dwgNo.trim().toUpperCase().startsWith('QTN')
        ? dwgNo.trim()
        : `QTN NO - ${drawingName.trim() || dwgNo.trim() || clientName.trim() || 'COMPACTOR'}`
    const defTpl = templates.find((t) => t.is_default) || templates[0]
    setQtnNameInput(suggestedName)
    setQtnClientIdInput(matchedClient?.id || '')
    setQtnClientNameInput(matchedClient?.name || clientName.trim())
    setQtnTemplateIdInput(defTpl?.id || '')
    setShowCreateQtnModal(true)
  }

  const handleConfirmCreateQtn = async () => {
    if (!onCreateQuotationFromCad) return
    const nm = qtnNameInput.trim()
    if (!nm) {
      toast('Enter a Quotation Name.', 'err')
      return
    }
    setCreatingQtn(true)
    try {
      const nowIso = new Date().toISOString()
      const cleanDrawingName = drawingName.trim()
      const cadSystemsPayload = allSystemLayouts.map((bundle, idx) => {
        const res = bundle.chosen
        const sffuD = parseNum(bundle.sys.sffuDepth, 330)
        const dfmuD = parseNum(bundle.sys.dfmuDepth, 610)
        const sfmuD = parseNum(bundle.sys.sfmuDepth, 475)
        const overrides = buildQtnSystemOverridesFromCad(res, { sffuDepth: sffuD, dfmuDepth: dfmuD, sfmuDepth: sfmuD })
        return {
          name: bundle.sys.systemName || `SYSTEM ${String.fromCharCode(65 + idx)}`,
          quantity: cadSetCount(bundle.sys.setCount),
          bay: Math.max(1, res.bayWidths.length),
          heightMm: Math.max(600, Math.round(res.heightMm || 2200)),
          overrides,
        }
      })

      const cadLayoutSnap = {
        clientName: (qtnClientNameInput || clientName).trim(),
        dwgNo: dwgNo.trim() || nm,
        drawingName: cleanDrawingName || nm,
        systems,
        sameRoomMode,
        isFinal: true,
        finalizedAt: nowIso,
        finalizedBy: session.username,
        savedAt: nowIso,
        savedBy: session.username,
      }

      const createdProj = await onCreateQuotationFromCad({
        name: nm,
        clientId: qtnClientIdInput || undefined,
        clientName: (qtnClientNameInput || clientName).trim(),
        templateId: qtnTemplateIdInput || null,
        systems: cadSystemsPayload,
        cadLayout: cadLayoutSnap,
      })

      if (createdProj) {
        const totalBodies = drawingBodies
        const prevLocalId = activeSavedId
        const linkedSnapId = `qtn_${createdProj.id}`
        const linkedSnap: SavedCadSnapshot = {
          id: linkedSnapId,
          title: cleanDrawingName || dwgNo.trim() || createdProj.name,
          drawingName: cleanDrawingName || createdProj.name,
          qtnId: createdProj.id,
          qtnNo: createdProj.summary?.client_info?.qtn_no || createdProj.name,
          clientName: (qtnClientNameInput || clientName).trim(),
          dwgNo: dwgNo.trim() || createdProj.name,
          systemCount: systems.length,
          totalBodies,
          systems,
          isFinal: true,
          finalizedAt: nowIso,
          finalizedBy: session.username,
          savedAt: nowIso,
          savedBy: session.username,
        }
        const nextSaved = [
          linkedSnap,
          ...loadLocalSavedCad(resolvedOrgId).filter((s) => s.id !== linkedSnapId && s.id !== prevLocalId),
        ]
        setSavedLayouts(nextSaved)
        saveLocalSavedCad(resolvedOrgId, nextSaved)
        setIsFinalLocked(true)
        setImportQtnId(createdProj.id)
        setActiveSavedId(linkedSnapId)
        markSavedBaseline(
          (qtnClientNameInput || clientName).trim(),
          dwgNo.trim() || createdProj.name,
          cleanDrawingName || createdProj.name,
          sameRoomMode,
          systems,
        )
        setShowCreateQtnModal(false)
        void onProjectsChanged?.()
        onDrawingsChanged?.()
      }
    } finally {
      setCreatingQtn(false)
    }
  }

  const handleAddBlankSystem = () => {
    if (isFinalLocked) return
    const nextIdx = systems.length
    const letter = String.fromCharCode(65 + nextIdx)
    setSystems((prev) => [...prev, createDefaultSystemState(nextIdx, `System ${letter}`)])
    setActiveSysIdx(nextIdx)
  }

  const handleClearAllSystems = () => {
    if (isFinalLocked) return
    const master = systems[0] || activeSys
    setSystems([
      {
        ...master,
        systemName: 'System A',
        setCount: '1', quotationSystemId: undefined, customSystemName: true, customSetCount: true,
        zoneRect: undefined,
        zoneUnplaced: true,
        selectedRankIdx: 0,
      },
    ])
    setActiveSysIdx(0)
    setSameRoomMode(false)
    setDragSelectZoneMode(false)
    toast('Cleared systems from room (Room, Doors & Pillars kept) — click "⬚ Select Area" to place System A.')
  }

  const handleRemoveSystem = (idxToRemove: number) => {
    if (isFinalLocked) return
    if (systems.length <= 1) {
      handleClearAllSystems()
      return
    }
    setSystems((prev) => prev.filter((_, i) => i !== idxToRemove))
    setActiveSysIdx((prevIdx) => {
      if (prevIdx > idxToRemove) return prevIdx - 1
      if (prevIdx === idxToRemove) return Math.max(0, idxToRemove - 1)
      return prevIdx
    })
  }

  const handleAddSystemInSameRoom = () => {
    if (isFinalLocked) return
    const nextIdx = systems.length
    const letter = String.fromCharCode(65 + nextIdx)
    const master = systems[0] || activeSys
    const rx = parseNonNeg(master.roomX, 0)
    const ry = parseNonNeg(master.roomY, 0)
    const occupiedZones: RoomZoneRect[] = allSystemLayouts
      .filter((b) => !b.sys.zoneUnplaced)
      .map((b) => {
        if (b.sys.zoneRect && b.sys.zoneRect.w > 0 && b.sys.zoneRect.h > 0) return b.sys.zoneRect
        const units = b.chosen?.positionedUnits || []
        if (units.length === 0) return null
        const ux1 = Math.min(...units.map((u) => u.x1))
        const uy1 = Math.min(...units.map((u) => u.y1))
        const ux2 = Math.max(...units.map((u) => u.x2))
        const uy2 = Math.max(...units.map((u) => u.y2))
        return { x: Math.max(0, ux1), y: Math.max(0, uy1), w: Math.max(100, ux2 - ux1), h: Math.max(100, uy2 - uy1) }
      })
      .filter((z): z is RoomZoneRect => Boolean(z))

    const baseMasterParams = buildParamsForSystem(master, clientName, dwgNo, drawingName)
    const remZone = rx > 0 && ry > 0
      ? findLargestRemainingRoomRect(rx, ry, occupiedZones, baseMasterParams.pillars || [], baseMasterParams.doors || [], baseMasterParams.roomPolygon)
      : null

    const baseNewSys: CadSystemState = {
      ...createDefaultSystemState(nextIdx, `System ${letter}`),
      roomX: master.roomX,
      roomY: master.roomY,
      roomH: master.roomH,
      roomPolygon: master.roomPolygon,
      systemHeightMm: master.systemHeightMm,
      topClearMm: master.topClearMm,
      baseTrackMm: master.baseTrackMm,
      doors: master.doors,
      pillars: master.pillars,
      zoneRect: remZone || undefined,
      zoneUnplaced: !remZone && rx > 0 && ry > 0,
    }
    const { nextSys } = remZone
      ? optimizeSystemToMaxFiles(baseNewSys, { lockDepths: true }, clientName, dwgNo, drawingName)
      : { nextSys: baseNewSys }
    setSameRoomMode(true)
    setSystems((prev) => [...prev, nextSys])
    setActiveSysIdx(nextIdx)
    if (remZone) {
      toast(`Added System ${letter} into empty area (${remZone.w} × ${remZone.h} mm). Drag or toggle above anytime!`)
    } else {
      setDragSelectZoneMode(true)
      toast(`Now drag a box directly inside the room for System ${letter}!`)
    }
  }

  const triggerDxfDownload = (content: string, fileName: string) => {
    if (!content) return
    const blob = new Blob([content], { type: 'application/dxf' })
    const a = document.createElement('a')
    a.href = URL.createObjectURL(blob)
    a.download = fileName
    a.click()
    setTimeout(() => URL.revokeObjectURL(a.href), 1500)
  }

  type DownloadMode = 'single_combined' | 'multiple' | 'current'

  const executeDxfDownload = (mode: DownloadMode) => {
    const rawName = cadDrawingTitle(drawingName) || dwgNo.trim() || clientName.trim() || 'Layout'
    const base = formatPlanLayoutFileBase(rawName)
    let exportedName = `${base}.dxf`
    if (importedDxfStr) {
      triggerDxfDownload(importedDxfStr, exportedName)
    } else if (mode === 'single_combined' && isMultiSystem) {
      const validResults = allSystemLayouts.map((item) => item.chosen).filter((r): r is NonNullable<typeof r> => Boolean(r))
      if (validResults.length === 0) return
      exportedName = sameRoomMode
        ? `${base} SharedRoom ${validResults.length} Systems.dxf`
        : `${base} Combined ${validResults.length} Systems.dxf`
      triggerDxfDownload(
        sameRoomMode
          ? buildSharedRoomCompactorDxfString(validResults, {
              activeIdx: safeSysIdx,
              sketchEntities: activeSys.sketchEntities,
              extraNotes: activeSys.extraNotes,
              viewOffsets: activeSys.viewOffsets,
              tableOverrides: activeSys.tableOverrides,
            })
          : buildMultiSystemCompactorDxfString(validResults),
        exportedName,
      )
      toast(
        sameRoomMode
          ? `Downloaded unified Shared-Room .DXF (${validResults.length} systems inside 1 room).`
          : `Downloaded single combined .DXF (${validResults.length} systems).`,
      )
    } else if (mode === 'multiple' && isMultiSystem) {
      allSystemLayouts.forEach((item, idx) => {
        if (!item.chosen) return
        const sysSlug = item.sys.systemName.replace(/[^a-zA-Z0-9_-]/g, '_')
        setTimeout(() => {
          triggerDxfDownload(buildCompactorDxfString(item.chosen), `${base}_${sysSlug}.dxf`)
        }, idx * 180)
      })
      exportedName = `${base}_Multiple_${allSystemLayouts.length}_Systems.dxf`
      toast(`Downloading ${allSystemLayouts.length} separate .DXF files…`)
    } else {
      const sysSuffix = isMultiSystem ? `_${activeSys.systemName.replace(/[^a-zA-Z0-9_-]/g, '_')}` : ''
      exportedName = `${base}${sysSuffix}.dxf`
      triggerDxfDownload(generatedDxfStr, exportedName)
    }

    setDownloadChoiceModal(null)
    if (resolvedOrgId !== 'default') {
      void api.logDownloadActivity(session.token, resolvedOrgId, {
        kind: 'pdf',
        what: 'CAD Drawing (.DXF)',
        fileName: exportedName,
        projectId: importQtnId || undefined,
        projectName: drawingName.trim() || dwgNo || clientName || exportedName,
        buyerName: clientName || undefined,
        qtnNo: dwgNo || undefined,
        source: 'cad_studio',
        logKind: 'cad_layout',
      })
    }
  }

  const executePdfDownload = (mode: DownloadMode) => {
    const rawName = cadDrawingTitle(drawingName) || dwgNo.trim() || clientName.trim() || 'Layout'
    const base = formatPlanLayoutFileBase(rawName)
    const pdfOpts = { darkMode: darkCad, drawingName: drawingName.trim() }
    let pdfFile = `${base}.pdf`
    if (importedDxfStr) {
      downloadCadPdf(
        [{ systemLabel: importedFileName || 'IMPORTED DXF', dxfStr: importedDxfStr, hiddenLayers, drawingName: drawingName.trim() }],
        base,
        pdfOpts,
      )
    } else if (mode === 'single_combined' && isMultiSystem) {
      if (sameRoomMode) {
        const validResults = allSystemLayouts.map((item) => item.chosen).filter((r): r is NonNullable<typeof r> => Boolean(r))
        if (validResults.length === 0) return
        pdfFile = `${base} SharedRoom Systems.pdf`
        downloadCadPdf(
          [
            {
              systemLabel: validResults.map((r, i) => r.systemLabel || `System ${String.fromCharCode(65 + i)}`).join(' + '),
              dxfStr: buildSharedRoomCompactorDxfString(validResults, {
                activeIdx: safeSysIdx,
                sketchEntities: activeSys.sketchEntities,
                extraNotes: activeSys.extraNotes,
                viewOffsets: activeSys.viewOffsets,
                tableOverrides: activeSys.tableOverrides,
              }),
              hiddenLayers,
              drawingName: drawingName.trim(),
            },
          ],
          `${base} SharedRoom Systems`,
          pdfOpts,
        )
        toast(`Downloaded unified Shared-Room ${darkCad ? 'Dark' : 'White'} PDF (${validResults.length} systems).`)
      } else {
        const sheets = allSystemLayouts
          .filter((item) => Boolean(item.chosen))
          .map((item) => ({
            systemLabel: item.sys.systemName,
            result: item.chosen,
            hiddenLayers,
            drawingName: drawingName.trim(),
          }))
        if (sheets.length === 0) return
        pdfFile = `${base} All Systems.pdf`
        downloadCadPdf(sheets, `${base} All Systems`, pdfOpts)
        toast(`Downloaded single combined ${darkCad ? 'Dark' : 'White'} PDF (${sheets.length} systems).`)
      }
    } else if (mode === 'multiple' && isMultiSystem) {
      const valid = allSystemLayouts.filter((item) => Boolean(item.chosen))
      valid.forEach((item, idx) => {
        const sysSlug = item.sys.systemName.replace(/[^a-zA-Z0-9 _-]/g, '_').trim()
        setTimeout(() => {
          downloadCadPdf(
            [{ systemLabel: item.sys.systemName, result: item.chosen, hiddenLayers, drawingName: drawingName.trim() }],
            `${base} ${sysSlug}`,
            pdfOpts,
          )
        }, idx * 200)
      })
      pdfFile = `${base} (${valid.length} PDFs).pdf`
      toast(`Downloading ${valid.length} separate ${darkCad ? 'Dark' : 'White'} PDFs…`)
    } else {
      if (!chosen) return
      const sysSuffix = isMultiSystem ? ` ${activeSys.systemName.replace(/[^a-zA-Z0-9 _-]/g, '_').trim()}` : ''
      pdfFile = `${base}${sysSuffix}.pdf`
      downloadCadPdf(
        [{ systemLabel: activeSys.systemName || 'Layout', result: chosen, hiddenLayers, drawingName: drawingName.trim() }],
        `${base}${sysSuffix}`,
        pdfOpts,
      )
      toast(`Downloaded ${pdfFile}.`)
    }

    setDownloadChoiceModal(null)
    if (resolvedOrgId !== 'default') {
      void api.logDownloadActivity(session.token, resolvedOrgId, {
        kind: 'pdf',
        what: 'CAD Layout PDF',
        fileName: pdfFile,
        projectId: importQtnId || undefined,
        projectName: drawingName.trim() || dwgNo || clientName || pdfFile,
        buyerName: clientName || undefined,
        qtnNo: dwgNo || undefined,
        source: 'cad_studio',
        logKind: 'cad_layout',
      })
    }
  }

  const handleClickDownloadDxf = () => {
    if (importedDxfStr || !isMultiSystem) {
      executeDxfDownload('current')
      return
    }
    setDownloadChoiceModal('dxf')
  }

  const executeAutoCadBridgeExport = async (format: 'dwg' | 'pdf') => {
    const dxfPayload = activeDxfStr || generatedDxfStr
    if (!dxfPayload) {
      toast('No CAD layout generated yet.', 'err')
      return
    }
    const baseEndpoint = await checkAcadBridge()
    if (!baseEndpoint) {
      toast(
        window.location.protocol === 'https:'
          ? 'Browser could not reach DWG Converter. Allow "Local network" access for this site in Chrome, or set your HTTPS DWG Server URL in Options & Layers.'
          : 'DWG Bridge not running: run scripts\\Start-AutoCAD-Bridge.cmd or configure Cloud DWG Server URL in Options & Layers.',
        'err',
      )
      return
    }
    setAcadConverting(format)
    try {
      const rawBase =
        (drawingName.trim() || dwgNo || clientName || 'Compactor_Layout').replace(/[^a-zA-Z0-9_-]/g, '_') || 'Compactor_Layout'
      const res = await fetch(`${baseEndpoint}/convert`, {
        method: 'POST',
        mode: 'cors',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ dxf: dxfPayload, filename: rawBase, format }),
      })
      if (!res.ok) {
        const errJson = await res.json().catch(() => null)
        throw new Error(errJson?.error || `AutoCAD Bridge error (${res.status})`)
      }
      const blob = await res.blob()
      const url = URL.createObjectURL(blob)
      const a = document.createElement('a')
      a.href = url
      a.download = `${rawBase}.${format}`
      document.body.appendChild(a)
      a.click()
      document.body.removeChild(a)
      URL.revokeObjectURL(url)
      toast(`Downloaded native AutoCAD 2024 .${format.toUpperCase()} (${rawBase}.${format}).`)
      if (resolvedOrgId !== 'default') {
        void api.logDownloadActivity(session.token, resolvedOrgId, {
          kind: 'pdf',
          what: format === 'pdf' ? 'CAD Layout AutoCAD PDF' : 'CAD Drawing (.DWG)',
          fileName: `${rawBase}.${format}`,
          projectId: importQtnId || undefined,
          projectName: drawingName.trim() || dwgNo || clientName || rawBase,
          buyerName: clientName || undefined,
          qtnNo: dwgNo || undefined,
          source: 'cad_studio',
          logKind: 'cad_layout',
        })
      }
    } catch (err) {
      toast(`AutoCAD 2024 conversion failed: ${(err as Error).message}`, 'err')
    } finally {
      setAcadConverting(null)
    }
  }

  const handleClickDownloadPdf = () => {
    if (importedDxfStr || !isMultiSystem) {
      executePdfDownload('current')
      return
    }
    setDownloadChoiceModal('pdf')
  }

  const toggleAllowedBay = (val: number, checked: boolean) => {
    updateActiveSys((prev) => {
      const next = checked
        ? prev.allowedBays.includes(val)
          ? prev.allowedBays
          : [...prev.allowedBays, val]
        : prev.allowedBays.filter((x) => x !== val)
      return { ...prev, selectedRankIdx: 0, allowedBays: next.length > 0 ? next : [val] }
    })
  }

  const trackGaps: number[] = []
  if (chosen) {
    for (let t = 0; t < chosen.trackOffsets.length - 1; t++) {
      trackGaps.push(chosen.trackOffsets[t + 1] - chosen.trackOffsets[t])
    }
  }

  const visibleCadActivities = useMemo(() => {
    if (showAllOrgActivity) return activityItems
    return activityItems.filter(
      (item) =>
        item.details?.source === 'cad_studio' ||
        item.details?.log_kind === 'cad_layout' ||
        String(item.details?.what || '').toLowerCase().includes('cad') ||
        String(item.details?.note || '').toLowerCase().includes('cad'),
    )
  }, [activityItems, showAllOrgActivity])

  const linkedProj = useMemo(
    () => (importQtnId ? projects.find((p) => p.id === importQtnId) || null : null),
    [projects, importQtnId],
  )
  const linkedQtnLabel = linkedProj?.summary?.client_info?.qtn_no || linkedProj?.name || ''
  const resolvedTopClient = (clientName.trim() || (linkedProj ? resolveProjectClientName(linkedProj) : '')).trim()

  const fieldLabelStyle = { fontSize: 11, minWidth: 0, display: 'flex', flexDirection: 'column', gap: 3 } as const
  const captionStyle = { color: '#475569', fontWeight: 600, fontSize: 11, whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' } as const

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: fullViewOnly ? 6 : 10 }}>
      {/* Minimal Top Header (hidden in Focus/Full View mode F so form + view fill the screen) */}
      {!fullViewOnly && (
      <div
        className="card"
        style={{
          display: 'flex',
          flexWrap: 'wrap',
          alignItems: 'center',
          justifyContent: 'space-between',
          gap: 12,
          padding: '10px 14px',
          background: '#ffffff',
          border: '1px solid #e2e8f0',
          boxShadow: '0 1px 3px rgba(15, 23, 42, 0.05)',
        }}
      >
        <div style={{ display: 'flex', alignItems: 'center', gap: 10, flexWrap: 'wrap', minWidth: 0 }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: 5 }}>
            {onToggleSidebar && (
              <button type="button" className="btn ghost sm" style={{ height: 30 }} onClick={onToggleSidebar}>
                {sidebarHidden ? '☰ Menu' : '◀ Hide Menu'}
              </button>
            )}
            <button type="button" className="btn ghost sm" style={{ height: 30 }} onClick={() => setControlsHidden((v) => !v)}>
              {controlsHidden ? '⚙ Show Inputs' : '◀ Hide Inputs'}
            </button>
            <button
              type="button"
              className={fullViewOnly ? 'btn primary sm' : 'btn ghost sm'}
              style={{ height: 30, fontWeight: 700 }}
              onClick={() => setFullViewOnly((v) => !v)}
              title="Toggle full-screen drawing view (Shortcut: F)"
            >
              {fullViewOnly ? '✕ Exit Full View' : '⛶ Full View (F)'}
            </button>
          </div>

          <div
            style={{
              display: 'flex',
              alignItems: 'center',
              gap: 14,
              flexWrap: 'wrap',
              padding: '5px 12px',
              borderRadius: 8,
              background: '#f8fafc',
              border: '1px solid #e2e8f0',
            }}
          >
            <div>
              <div style={{ fontSize: 9.5, fontWeight: 700, textTransform: 'uppercase', letterSpacing: '0.05em', color: '#64748b' }}>
                Drawing Name &amp; Ref
              </div>
              <div style={{ fontWeight: 700, fontSize: 13.5, color: '#0f172a', display: 'flex', alignItems: 'center', gap: 6, flexWrap: 'wrap' }}>
                <span>{drawingName.trim() || dwgNo.trim() || 'Untitled Drawing'}</span>
                {dwgNo.trim() && drawingName.trim() && dwgNo.trim() !== drawingName.trim() && dwgNo.trim() !== linkedQtnLabel && (
                  <span className="font-mono" style={{ fontSize: 11, fontWeight: 600, color: '#64748b' }}>
                    · {dwgNo.trim()}
                  </span>
                )}
                <span
                  className="font-mono"
                  style={{
                    fontSize: 10,
                    padding: '1px 7px',
                    borderRadius: 999,
                    background: isFinalLocked ? '#fef2f2' : '#eff6ff',
                    color: isFinalLocked ? '#991b1b' : '#1d4ed8',
                    border: `1px solid ${isFinalLocked ? '#fecaca' : '#bfdbfe'}`,
                    fontWeight: 700,
                  }}
                >
                  {isFinalLocked ? '🔒 Final' : 'Draft'}
                </span>
                {cadDirty && !isFinalLocked && (
                  <span
                    className="chip warn font-mono"
                    style={{ fontSize: 10, padding: '1px 7px', fontWeight: 700 }}
                    title="You have unsaved changes in this drawing"
                  >
                    ● Unsaved
                  </span>
                )}
              </div>
            </div>

            <div style={{ borderLeft: '1px solid #cbd5e1', paddingLeft: 12 }}>
              <div style={{ fontSize: 9.5, fontWeight: 700, textTransform: 'uppercase', letterSpacing: '0.05em', color: '#64748b' }}>
                QTN Name / No
              </div>
              {linkedProj && onOpenProject ? (
                <button
                  type="button"
                  onClick={() => onOpenProject(linkedProj.id)}
                  title="Open Quotation in Calculator"
                  style={{
                    background: 'none',
                    border: 'none',
                    padding: 0,
                    cursor: 'pointer',
                    fontWeight: 700,
                    fontSize: 13,
                    color: '#0f766e',
                    textDecoration: 'underline',
                    textUnderlineOffset: 2,
                  }}
                >
                  ↗ {linkedQtnLabel}
                </button>
              ) : (
                <div style={{ fontSize: 12.5, color: '#94a3b8', fontWeight: 600 }}>—</div>
              )}
            </div>

            <div style={{ borderLeft: '1px solid #cbd5e1', paddingLeft: 12 }}>
              <div style={{ fontSize: 9.5, fontWeight: 700, textTransform: 'uppercase', letterSpacing: '0.05em', color: '#64748b' }}>
                Client Name
              </div>
              <div style={{ fontSize: 13, fontWeight: 700, color: '#0f172a' }}>
                {resolvedTopClient || '—'}
              </div>
            </div>

            <span
              className="font-mono"
              style={{
                fontSize: 10.5,
                padding: '2px 8px',
                borderRadius: 999,
                background: hasRoom ? '#eff6ff' : '#f0fdf4',
                color: hasRoom ? '#1d4ed8' : '#166534',
                border: `1px solid ${hasRoom ? '#bfdbfe' : '#bbf7d0'}`,
                fontWeight: 700,
              }}
            >
              {hasRoom ? `ROOM ${activeSys.roomX}×${activeSys.roomY}` : 'OPEN FLOOR'}
            </span>
          </div>
        </div>

        <div style={{ display: 'flex', flexWrap: 'wrap', alignItems: 'center', gap: 6 }}>
          {onNavigateDrawings && (
            <button
              type="button"
              className="btn ghost sm"
              style={{ height: 30 }}
              onClick={() => requestProtectedAction('moving back to CAD Drawings', onNavigateDrawings)}
              title="Back to CAD Drawings directory"
            >
              ← Drawings
            </button>
          )}
          <button
            type="button"
            className="btn ghost sm"
            style={{ height: 30, fontWeight: 700 }}
            onClick={() => requestProtectedAction('creating a new CAD drawing', openStudioNewDrawingModal)}
            title="Create New CAD Drawing (with Client & Drawing Name)"
          >
            + New
          </button>
          <button
            type="button"
            className="btn ghost sm"
            style={{ height: 30, fontWeight: 700 }}
            onClick={() => requestProtectedAction('creating a drawing revision', openStudioReviseModal)}
            title="Create next Revision (Rev A → B → C…) preserving original"
          >
            ↻ Revise
          </button>
          <button
            type="button"
            className="btn ghost sm"
            style={{ height: 30 }}
            onClick={() => requestProtectedAction('copying this CAD drawing', openStudioCopyModal)}
            title="Copy / Duplicate this CAD drawing independently"
          >
            📋 Copy
          </button>
          <button
            type="button"
            className="btn ghost sm"
            style={{ height: 30 }}
            onClick={() => setShowLoadQtnModal(true)}
            title="Load specs from Quotation, import .DXF, or start a new drawing"
          >
            ⬇ Load QTN
          </button>
          <input
            ref={fileInputRef}
            type="file"
            accept=".dxf"
            style={{ display: 'none' }}
            onChange={async (e) => {
              const f = e.target.files?.[0]
              if (!f) return
              const txt = await f.text()
              setImportedDxfStr(txt)
              setImportedFileName(f.name)
              setHiddenLayers(new Set())
              setShowLoadQtnModal(false)
              applyCameraPreset('full')
            }}
          />

          {!isFinalLocked && (
            <>
              <button
                type="button"
                className="btn ghost sm"
                style={{ height: 30, borderColor: '#16a34a', color: '#15803d', fontWeight: 700 }}
                disabled={savingLayout}
                onClick={() => handleSaveCadLayout(false)}
              >
                {savingLayout ? 'Saving…' : '💾 Save Draft'}
              </button>
              <button
                type="button"
                className="btn ghost sm"
                style={{ height: 30, borderColor: '#b91c1c', color: '#991b1b', background: '#fef2f2', fontWeight: 700 }}
                disabled={savingLayout}
                onClick={() => handleSaveCadLayout(true)}
                title="Final Save locks this drawing so it can never be edited"
              >
                🔒 Final Save
              </button>
            </>
          )}
          {onCreateQuotationFromCad && (
            <button
              type="button"
              className="btn primary sm"
              style={{ height: 30, background: '#0f766e', borderColor: '#0f766e', fontWeight: 700 }}
              onClick={openCreateQtnModal}
              title="Create a new Quotation directly from this CAD drawing (auto-locks as Final Save)"
            >
              🧾 Create QTN
            </button>
          )}
          <button
            type="button"
            className="btn ghost sm"
            style={{ height: 30 }}
            onClick={() => setDarkCad((v) => !v)}
            title="Switch PDF & Canvas theme between AutoCAD Dark and Paper White"
          >
            {darkCad ? '☾ Dark' : '☀ White'}
          </button>
          <button type="button" className="btn ghost sm" style={{ height: 30 }} onClick={() => setShowActivityModal(true)}>
            📜 Activity Log
          </button>
          <button
            type="button"
            className="btn primary sm"
            style={{ height: 30, background: '#dc2626', borderColor: '#dc2626', fontWeight: 700 }}
            onClick={handleClickDownloadPdf}
          >
            ⬇ Download PDF
          </button>
          <button type="button" className="btn ghost sm" style={{ height: 30 }} onClick={handleClickDownloadDxf}>
            ⬇ Download .DXF
          </button>
          {acadBridgeOnline && (
            <button
              type="button"
              className="btn ghost sm"
              disabled={acadConverting !== null}
              style={{
                height: 30,
                borderColor: '#059669',
                color: '#047857',
                background: '#ecfdf5',
                fontWeight: 700,
              }}
              onClick={() => void executeAutoCadBridgeExport('dwg')}
              title="AutoCAD Bridge Connected — click to download .DWG"
            >
              {acadConverting === 'dwg' ? 'Converting…' : '● ⬇ .DWG'}
            </button>
          )}
        </div>
      </div>
      )}
      {isFinalLocked && !fullViewOnly && (
        <div
          className="card"
          style={{
            padding: '8px 14px',
            background: '#fef2f2',
            borderColor: '#fecaca',
            color: '#991b1b',
            fontSize: 12,
            display: 'flex',
            justifyContent: 'space-between',
            alignItems: 'center',
            gap: 10,
            flexWrap: 'wrap',
          }}
        >
          <span>
            <strong>🔒 Final Saved Drawing Locked:</strong> This drawing is read-only and cannot be modified. You can export `.PDF` / `.DXF` or view its linked Quotation.
          </span>
          <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
            <button type="button" className="btn primary xs" onClick={openStudioReviseModal}>
              ↻ Revise Drawing
            </button>
            <button type="button" className="btn ghost xs" onClick={openStudioCopyModal}>
              📋 Copy Drawing
            </button>
            {importQtnId && onOpenProject && (
              <button type="button" className="btn ghost xs" onClick={() => onOpenProject(importQtnId)}>
                ↗ Open QTN
              </button>
            )}
            <button type="button" className="btn ghost xs" onClick={() => openStudioNewDrawingModal()}>
              + Start New Drawing
            </button>
          </div>
        </div>
      )}

      {/* Multi-System Top Tabs Bar (hidden in Focus View F — moved compactly into the Form below) */}
      {!fullViewOnly && (
      <div
        className="card"
        style={{
          display: 'flex',
          flexWrap: 'wrap',
          alignItems: 'center',
          justifyContent: 'space-between',
          gap: 8,
          padding: '8px 12px',
          background: '#f8fafc',
          border: '1px solid #e2e8f0',
        }}
      >
        <div style={{ display: 'flex', flexWrap: 'wrap', alignItems: 'center', gap: 6 }}>
          <span style={{ fontSize: 11, fontWeight: 700, color: '#475569', letterSpacing: '0.03em', marginRight: 2 }}>
            SYSTEMS:
          </span>
          {allSystemLayouts.map((bundle, idx) => {
            const isActive = idx === safeSysIdx
            const bCount = bundle.chosen?.bayWidths.length || bundle.sys.manualBayWidths.length
            const span = bundle.chosen?.systemSpan || 0
            const bodies = (bundle.chosen?.bodies || 0) * cadSetCount(bundle.sys.setCount)
            return (
              <div
                key={idx}
                style={{
                  display: 'inline-flex',
                  alignItems: 'center',
                  borderRadius: 8,
                  border: isActive ? '1.5px solid #2563eb' : '1px solid #cbd5e1',
                  background: isActive ? '#eff6ff' : '#ffffff',
                  overflow: 'hidden',
                }}
              >
                <button
                  type="button"
                  onClick={() => setActiveSysIdx(idx)}
                  style={{
                    border: 'none',
                    background: 'transparent',
                    padding: '5px 10px',
                    cursor: 'pointer',
                    display: 'inline-flex',
                    alignItems: 'center',
                    gap: 6,
                    color: isActive ? '#1d4ed8' : '#334155',
                    fontWeight: 700,
                    fontSize: 12,
                  }}
                >
                  <span>{bundle.sys.systemName}</span>
                  <span
                    className="font-mono"
                    style={{
                      fontSize: 10.5,
                      fontWeight: 600,
                      padding: '1px 6px',
                      borderRadius: 999,
                      background: isActive ? '#dbeafe' : '#f1f5f9',
                      color: isActive ? '#1e40af' : '#475569',
                    }}
                  >
                    {bCount}B{span > 0 ? ` · ${span}` : ''} · {cadSetCount(bundle.sys.setCount)} {cadSetCount(bundle.sys.setCount) === 1 ? 'set' : 'sets'} · {bodies} bodies
                  </span>
                </button>
                {!isFinalLocked && (
                  <button
                    type="button"
                    title={systems.length <= 1 ? 'Clear systems (keep Room, Doors & Pillars)' : `Remove ${bundle.sys.systemName}`}
                    onClick={() => handleRemoveSystem(idx)}
                    style={{
                      border: 'none',
                      borderLeft: '1px solid #e2e8f0',
                      background: 'transparent',
                      padding: '5px 7px',
                      cursor: 'pointer',
                      fontSize: 11,
                      color: '#94a3b8',
                    }}
                  >
                    ✕
                  </button>
                )}
              </div>
            )
          })}
          {!isFinalLocked && (
            <>
              {hasRoom && (
                <button
                  type="button"
                  className="btn ghost xs"
                  style={{ height: 28, borderColor: '#2563eb', color: '#1d4ed8', fontWeight: 700 }}
                  onClick={handleAddSystemInSameRoom}
                  title="Add another independent compactor system inside this SAME room"
                >
                  + Add System in Room
                </button>
              )}
              {hasRoom && (
                <button
                  type="button"
                  className="btn ghost xs"
                  style={{ height: 28, borderColor: '#f87171', color: '#b91c1c' }}
                  onClick={handleClearAllSystems}
                  title="Delete all systems while keeping Room, Doors & Pillars"
                >
                  🗑 Clear Systems
                </button>
              )}
              <button type="button" className="btn ghost xs" style={{ height: 28 }} onClick={handleAddBlankSystem} title="Add a separate system tab (own room/sheet)">
                + Separate Sheet
              </button>
            </>
          )}
          {isMultiSystem && hasRoom && (
            <button
              type="button"
              className={sameRoomMode ? 'btn primary xs' : 'btn ghost xs'}
              style={{ height: 28, fontWeight: 700 }}
              onClick={() => setSameRoomMode((v) => !v)}
              title="Toggle viewing all Systems together inside ONE shared room"
            >
              ⊞ Same Room: {sameRoomMode ? 'ON' : 'OFF'}
            </button>
          )}
        </div>

        <div style={{ display: 'flex', alignItems: 'center', gap: 8, fontSize: 11.5, color: '#475569', flexWrap: 'wrap' }}>
          {drawingName.trim() && (
            <span>
              Drawing: <strong style={{ color: '#0f172a' }}>{drawingName}</strong>
            </span>
          )}
          {clientName.trim() && (
            <span>
              Client: <strong style={{ color: '#0f172a' }}>{clientName}</strong>
            </span>
          )}
          {dwgNo.trim() && (
            <span className="font-mono">
              Ref: <strong style={{ color: '#0f172a' }}>{dwgNo}</strong>
            </span>
          )}
        </div>
      </div>
      )}

      {/* Main Split Workspace */}
      <div
        style={{
          display: 'grid',
          gridTemplateColumns: controlsHidden ? '1fr' : 'minmax(365px, 415px) minmax(0, 1fr)',
          gap: 12,
          alignItems: 'start',
        }}
      >
        {!controlsHidden && (
          <div className="cad-left-panel" style={{ display: 'flex', flexDirection: 'column', gap: 9, maxHeight: fullViewOnly ? 'calc(100vh - 76px)' : 'calc(100vh - 175px)', overflowY: 'auto', paddingRight: 4 }}>
            {fullViewOnly && (
              <div className="cad-card" style={{ padding: 8, display: 'flex', flexDirection: 'column', gap: 6, background: '#f8fafc' }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 4, flexWrap: 'wrap' }}>
                  <strong style={{ fontSize: 11, color: '#0f172a' }}>SYSTEMS</strong>
                  <div style={{ display: 'flex', gap: 4, flexWrap: 'wrap' }}>
                    {isMultiSystem && hasRoom && (
                      <button
                        type="button"
                        className={sameRoomMode ? 'btn primary xs' : 'btn ghost xs'}
                        style={{ fontSize: 10, padding: '1px 6px' }}
                        onClick={() => setSameRoomMode((v) => !v)}
                      >
                        ⊞ Same Room: {sameRoomMode ? 'ON' : 'OFF'}
                      </button>
                    )}
                    {!isFinalLocked && hasRoom && (
                      <button
                        type="button"
                        className="btn ghost xs"
                        style={{ fontSize: 10, padding: '1px 6px', borderColor: '#2563eb', color: '#1d4ed8', fontWeight: 700 }}
                        onClick={handleAddSystemInSameRoom}
                      >
                        + System
                      </button>
                    )}
                    {!isFinalLocked && (
                      <button
                        type="button"
                        className="btn ghost xs"
                        style={{ fontSize: 10, padding: '1px 6px', borderColor: '#16a34a', color: '#15803d', fontWeight: 700 }}
                        disabled={savingLayout}
                        onClick={() => handleSaveCadLayout(false)}
                      >
                        💾 Save
                      </button>
                    )}
                    <button
                      type="button"
                      className="btn primary xs"
                      style={{ fontSize: 10, padding: '1px 6px', background: '#dc2626', borderColor: '#dc2626' }}
                      onClick={handleClickDownloadPdf}
                    >
                      ⬇ PDF
                    </button>
                    <button
                      type="button"
                      className="btn ghost xs"
                      style={{ fontSize: 10, padding: '1px 6px' }}
                      onClick={handleClickDownloadDxf}
                    >
                      .DXF
                    </button>
                  </div>
                </div>
                <div style={{ display: 'flex', gap: 5, flexWrap: 'wrap' }}>
                  {allSystemLayouts.map((bundle, idx) => {
                    const isActive = idx === safeSysIdx
                    return (
                      <div key={idx} style={{ display: 'inline-flex', alignItems: 'center', borderRadius: 6, border: isActive ? '1.5px solid #2563eb' : '1px solid #cbd5e1', background: isActive ? '#eff6ff' : '#fff', overflow: 'hidden' }}>
                        <button
                          type="button"
                          onClick={() => setActiveSysIdx(idx)}
                          style={{ border: 'none', background: 'transparent', padding: '3px 8px', fontSize: 11, fontWeight: 700, cursor: 'pointer', color: isActive ? '#1d4ed8' : '#334155' }}
                        >
                          {bundle.sys.systemName}
                        </button>
                        {!isFinalLocked && (
                          <button
                            type="button"
                            onClick={() => handleRemoveSystem(idx)}
                            style={{ border: 'none', borderLeft: '1px solid #e2e8f0', background: 'transparent', padding: '3px 5px', fontSize: 10, cursor: 'pointer', color: '#94a3b8' }}
                          >
                            ✕
                          </button>
                        )}
                      </div>
                    )
                  })}
                </div>
              </div>
            )}
            <fieldset disabled={isFinalLocked} style={{ border: 'none', padding: 0, margin: 0, display: 'flex', flexDirection: 'column', gap: 9, opacity: isFinalLocked ? 0.85 : 1 }}>
            {/* 0. Pinned Gemini AI Floor Plan -> Room + Doors + Pillars + Max Files Auto-Solver */}
            <div
              className="cad-card"
              style={{
                padding: 10,
                display: 'flex',
                flexDirection: 'column',
                gap: 7,
                background: 'linear-gradient(135deg, #f0f9ff 0%, #eef2ff 100%)',
                borderColor: '#bfdbfe',
              }}
            >
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 6, flexWrap: 'wrap' }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
                  <strong style={{ fontSize: 11.5, color: '#1e3a8a', letterSpacing: '0.02em' }}>✨ AI PLANNER</strong>
                  {!editingGeminiKey && geminiKeyInput.trim() && (
                    <button
                      type="button"
                      className="btn ghost xs"
                      style={{ fontSize: 10, padding: '1px 6px', height: 20, color: '#166534', borderColor: '#86efac', background: '#f0fdf4' }}
                      onClick={() => setEditingGeminiKey(true)}
                      title="Edit saved Gemini API key"
                    >
                      🔑 Key Ready
                    </button>
                  )}
                </div>
                <div style={{ display: 'flex', gap: 5, alignItems: 'center' }}>
                  <input
                    ref={aiFileInputRef}
                    type="file"
                    accept="image/*,application/pdf,.pdf"
                    style={{ display: 'none' }}
                    onChange={(e) => {
                      const f = e.target.files?.[0]
                      if (f) void handleAiFloorPlanUpload(f)
                    }}
                  />
                  <button
                    type="button"
                    className="btn primary xs"
                    disabled={aiExtracting}
                    onClick={() => aiFileInputRef.current?.click()}
                    style={{ whiteSpace: 'nowrap', fontSize: 11 }}
                  >
                    {aiExtracting ? 'Reading…' : '📷 Upload Plan'}
                  </button>
                  <button
                    type="button"
                    className="btn ghost xs"
                    style={{ fontSize: 11, fontWeight: 700, borderColor: '#93c5fd', color: '#1d4ed8', background: '#fff' }}
                    disabled={!hasRoom}
                    title={hasRoom ? 'Auto-compute best clash-free max Box Files layout for current room, doors & pillars' : 'Enter Room Width X & Length Y (or upload AI floor plan) first'}
                    onClick={() => applyBestMaxCapacityLayout(undefined, {})}
                  >
                    ★ Auto Max Files
                  </button>
                </div>
              </div>
              {(editingGeminiKey || !geminiKeyInput.trim()) && (
                <div style={{ display: 'flex', gap: 5, alignItems: 'center' }}>
                  <input
                    className="cad-input font-mono"
                    type={showGeminiKey ? 'text' : 'password'}
                    placeholder="Paste Gemini API Key (AQ.... or AIza...)"
                    value={geminiKeyInput}
                    style={{ flex: 1, fontSize: 11, background: '#fff', height: 27 }}
                    onChange={(e) => {
                      setGeminiKeyInput(e.target.value)
                      saveCadGeminiKey(resolvedOrgId, e.target.value)
                    }}
                  />
                  <button
                    type="button"
                    className="btn ghost xs"
                    style={{ height: 27 }}
                    onClick={() => setShowGeminiKey((v) => !v)}
                  >
                    {showGeminiKey ? 'Hide' : 'Show'}
                  </button>
                  {geminiKeyInput.trim() && (
                    <button
                      type="button"
                      className="btn primary xs"
                      style={{ height: 27 }}
                      onClick={() => setEditingGeminiKey(false)}
                    >
                      Done
                    </button>
                  )}
                </div>
              )}
              {aiSummaryNote && (
                <div style={{ fontSize: 10.5, color: '#1e40af', background: '#dbeafe', padding: '4px 7px', borderRadius: 6, lineHeight: 1.35 }}>
                  <strong>AI Detected:</strong> {aiSummaryNote}
                </div>
              )}
              <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
                <div style={{ display: 'flex', gap: 4, alignItems: 'center' }}>
                  <input
                    className="cad-input"
                    style={{ flex: 1, fontSize: 11, background: '#fff', height: 26, padding: '2px 7px' }}
                    placeholder="Write area e.g. 5ft*12ft left or room 9ft*12ft only 5ft*12ft"
                    value={areaCommandInput}
                    onChange={(e) => setAreaCommandInput(e.target.value)}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter' && areaCommandInput.trim()) {
                        e.preventDefault()
                        handleApplyAreaCommand()
                      }
                    }}
                  />
                  <button
                    type="button"
                    className="btn primary xs"
                    style={{ fontSize: 10.5, height: 26, whiteSpace: 'nowrap' }}
                    disabled={!areaCommandInput.trim()}
                    onClick={() => handleApplyAreaCommand()}
                    title="Create / place compactor inside the typed room or partial area size"
                  >
                    ⚡ Apply
                  </button>
                </div>
                {(hasRoom || areaCommandInput.trim()) && (
                  <div style={{ display: 'flex', gap: 3, flexWrap: 'wrap', alignItems: 'center' }}>
                    <span className="tiny muted" style={{ fontSize: 10 }}>Side:</span>
                    {(['auto', 'left', 'right', 'top', 'bottom'] as AreaAnchorSide[]).map((side) => (
                      <button
                        key={side}
                        type="button"
                        className={areaAnchorPref === side ? 'btn primary xs' : 'btn ghost xs'}
                        style={{ fontSize: 9.5, padding: '1px 5px', height: 19, textTransform: 'capitalize' }}
                        onClick={() => {
                          setAreaAnchorPref(side)
                          if (areaCommandInput.trim()) handleApplyAreaCommand(areaCommandInput, side)
                        }}
                      >
                        {side}
                      </button>
                    ))}
                    {activeSys.zoneRect && (
                      <button
                        type="button"
                        className="btn ghost xs"
                        style={{ fontSize: 9.5, padding: '1px 5px', height: 19, marginLeft: 'auto', color: '#475569' }}
                        onClick={() => updateActiveSys({ zoneUnplaced: false, zoneRect: undefined, selectedRankIdx: 0 })}
                      >
                        Full Room
                      </button>
                    )}
                  </div>
                )}
              </div>
            </div>

            {/* Segmented Studio Inspector Tabs */}
            <div className="cad-seg-tabs" role="tablist" aria-label="CAD Studio sections">
              <button
                type="button"
                role="tab"
                aria-selected={inspectorTab === 'room'}
                className={`cad-seg-tab${inspectorTab === 'room' ? ' active' : ''}`}
                onClick={() => setInspectorTab('room')}
              >
                📐 Room{(activeSys.doors.length + (activeSys.pillars?.length || 0)) > 0 ? ` (${activeSys.doors.length}D/${activeSys.pillars?.length || 0}P)` : ''}
              </button>
              <button
                type="button"
                role="tab"
                aria-selected={inspectorTab === 'layout'}
                className={`cad-seg-tab${inspectorTab === 'layout' ? ' active' : ''}`}
                onClick={() => setInspectorTab('layout')}
              >
                ⚙ Bays &amp; Units
              </button>
              <button
                type="button"
                role="tab"
                aria-selected={inspectorTab === 'layers'}
                className={`cad-seg-tab${inspectorTab === 'layers' ? ' active' : ''}`}
                onClick={() => setInspectorTab('layers')}
              >
                ★ Options &amp; Layers
              </button>
            </div>

            {inspectorTab === 'room' && (
            <>
            {/* 1. Room / System Height & Clearances */}
            <div className="cad-card" style={{ display: 'flex', flexDirection: 'column', gap: 9 }}>
              <div className="cad-card-hdr">
                <strong>1. HEIGHT, ROOM &amp; PROJECT (MM)</strong>
                <div style={{ display: 'flex', gap: 4, flexWrap: 'wrap' }}>
                  <button
                    type="button"
                    className="btn ghost xs"
                    style={{ fontSize: 10.5, padding: '2px 7px', borderRadius: 6 }}
                    title="Rotate Room, Doors, Pillars & Bays 90 degrees clockwise"
                    onClick={() =>
                      updateActiveSys((prev) =>
                        rotateCadSystemState(prev, 90, {
                          orientation: chosen?.orientation,
                          aisleSide: chosen?.aisleSide,
                          handleSide: chosen?.handleSide,
                        }),
                      )
                    }
                  >
                    ↻ 90°
                  </button>
                  <button
                    type="button"
                    className="btn ghost xs"
                    style={{ fontSize: 10.5, padding: '2px 7px', borderRadius: 6 }}
                    title="Flip handles & layout 180 degrees (Downwards <-> Upwards)"
                    onClick={() =>
                      updateActiveSys((prev) =>
                        rotateCadSystemState(prev, 180, {
                          orientation: chosen?.orientation,
                          aisleSide: chosen?.aisleSide,
                          handleSide: chosen?.handleSide,
                        }),
                      )
                    }
                  >
                    ⇅ Flip 180°
                  </button>
                  <button
                    type="button"
                    className="btn ghost xs"
                    style={{
                      fontSize: 10.5,
                      padding: '2px 7px',
                      borderRadius: 6,
                      borderColor: !hasRoom ? '#16a34a' : '#cbd5e1',
                      background: !hasRoom ? '#f0fdf4' : '#fff',
                      color: !hasRoom ? '#166534' : '#475569',
                      fontWeight: 600,
                    }}
                    onClick={() => resetDefaults(true)}
                  >
                    Open Floor (0×0)
                  </button>
                  <button type="button" className="btn ghost xs" style={{ fontSize: 10.5, padding: '2px 7px', borderRadius: 6 }} onClick={() => resetDefaults(false)}>
                    Reset
                  </button>
                </div>
              </div>

              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(3, minmax(0, 1fr))', gap: 8 }}>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Room Width X</span>
                  <input className="cad-input font-mono" type="number" placeholder="Blank / 0" value={activeSys.roomX} onChange={(e) => updateActiveSys({ roomX: e.target.value })} />
                </label>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Room Length Y</span>
                  <input className="cad-input font-mono" type="number" placeholder="Blank / 0" value={activeSys.roomY} onChange={(e) => updateActiveSys({ roomY: e.target.value })} />
                </label>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Room Ceiling H</span>
                  <input className="cad-input font-mono" type="number" placeholder="Optional" value={activeSys.roomH} onChange={(e) => updateActiveSys({ roomH: e.target.value })} />
                </label>
              </div>

              {Array.isArray(activeSys.roomPolygon) && activeSys.roomPolygon.length >= 3 && (
                <div style={{ padding: '5px 8px', borderRadius: 7, background: '#ecfdf5', border: '1px solid #a7f3d0', display: 'flex', flexDirection: 'column', gap: 6, fontSize: 11 }}>
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 6, flexWrap: 'wrap' }}>
                    <span style={{ color: '#065f46', fontWeight: 700 }}>
                      ◿ Sloped / Cutout Boundary Active ({activeSys.roomPolygon.length} corners)
                    </span>
                    <div style={{ display: 'flex', gap: 4 }}>
                      <button
                        type="button"
                        className="btn ghost xs"
                        style={{ fontSize: 10.5, padding: '1px 6px', color: '#047857', borderColor: '#6ee7b7' }}
                        onClick={() => setShowPolygonEditor((v) => !v)}
                      >
                        {showPolygonEditor ? '▾ Hide' : '✎ Edit Corners'}
                      </button>
                      <button
                        type="button"
                        className="btn ghost xs"
                        style={{ fontSize: 10.5, padding: '1px 6px', color: '#047857', borderColor: '#6ee7b7' }}
                        onClick={() => updateActiveSys({ roomPolygon: undefined, selectedRankIdx: 0 })}
                      >
                        ✕ Reset to Rect
                      </button>
                    </div>
                  </div>
                  {showPolygonEditor && (
                    <div style={{ display: 'flex', flexDirection: 'column', gap: 4, borderTop: '1px solid #bbf7d0', paddingTop: 5 }}>
                      {activeSys.roomPolygon.map((pt, pIdx) => (
                        <div key={pIdx} style={{ display: 'grid', gridTemplateColumns: '28px 1fr 1fr 24px', gap: 4, alignItems: 'center' }}>
                          <span className="font-mono" style={{ fontSize: 10, color: '#065f46', fontWeight: 700 }}>#{pIdx + 1}</span>
                          <input
                            className="cad-input font-mono"
                            type="number"
                            value={pt.x}
                            onChange={(e) => {
                              const vx = Math.max(0, Math.round(Number(e.target.value) || 0))
                              updateActiveSys((prev) => {
                                const pts = (prev.roomPolygon || []).map((q, qi) => (qi === pIdx ? { ...q, x: vx } : q))
                                const mx = pts.length ? Math.max(...pts.map((q) => q.x)) : 0
                                return { ...prev, roomPolygon: pts, ...(mx > 0 ? { roomX: String(mx) } : {}) }
                              })
                            }}
                          />
                          <input
                            className="cad-input font-mono"
                            type="number"
                            value={pt.y}
                            onChange={(e) => {
                              const vy = Math.max(0, Math.round(Number(e.target.value) || 0))
                              updateActiveSys((prev) => {
                                const pts = (prev.roomPolygon || []).map((q, qi) => (qi === pIdx ? { ...q, y: vy } : q))
                                const my = pts.length ? Math.max(...pts.map((q) => q.y)) : 0
                                return { ...prev, roomPolygon: pts, ...(my > 0 ? { roomY: String(my) } : {}) }
                              })
                            }}
                          />
                          <button
                            type="button"
                            className="btn ghost xs"
                            style={{ color: '#dc2626', padding: 0, height: 22 }}
                            title="Delete corner"
                            onClick={() =>
                              updateActiveSys((prev) => {
                                const pts = (prev.roomPolygon || []).filter((_, qi) => qi !== pIdx)
                                return { ...prev, roomPolygon: pts.length >= 3 ? pts : undefined, selectedRankIdx: 0 }
                              })
                            }
                          >
                            ✕
                          </button>
                        </div>
                      ))}
                      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginTop: 2 }}>
                        <button
                          type="button"
                          className="btn ghost xs"
                          style={{ fontSize: 10, padding: '1px 6px', color: '#047857' }}
                          onClick={() =>
                            updateActiveSys((prev) => {
                              const cur = prev.roomPolygon || []
                              const last = cur[cur.length - 1] || { x: 0, y: 0 }
                              return { ...prev, roomPolygon: [...cur, { x: last.x, y: last.y }] }
                            })
                          }
                        >
                          + Add Corner
                        </button>
                        <span style={{ fontSize: 10, color: '#047857' }}>CCW inner (X, Y) mm</span>
                      </div>
                    </div>
                  )}
                </div>
              )}

              {hasRoom && (sameRoomMode || Boolean(activeSys.zoneRect) || Boolean(activeSys.zoneUnplaced)) && (() => {
                const roomW = parseNonNeg(activeSys.roomX, 0)
                const roomL = parseNonNeg(activeSys.roomY, 0)
                const curZ = activeSys.zoneRect
                const setZoneValue = (field: keyof RoomZoneRect | 'endX' | 'endY', rawStr: string) => {
                  const trimmed = rawStr.trim()
                  if (trimmed === '') {
                    setZoneFieldDraft({ field, val: '' })
                    return
                  }
                  setZoneFieldDraft(null)
                  const v = Math.max(0, Math.round(Number(trimmed) || 0))
                  updateActiveSys((prev) => {
                    const base: RoomZoneRect = prev.zoneRect || { x: 0, y: 0, w: roomW, h: roomL }
                    if (field === 'endX') {
                      const nextW = Math.max(280, v - base.x)
                      return { ...prev, zoneUnplaced: false, zoneRect: { ...base, w: nextW }, selectedRankIdx: 0 }
                    }
                    if (field === 'endY') {
                      const nextH = Math.max(280, v - base.y)
                      return { ...prev, zoneUnplaced: false, zoneRect: { ...base, h: nextH }, selectedRankIdx: 0 }
                    }
                    return { ...prev, zoneUnplaced: false, zoneRect: { ...base, [field]: v }, selectedRankIdx: 0 }
                  })
                }
                const applyPresetZone = (z: RoomZoneRect) => {
                  updateActiveSys((prev) => {
                    const seeded: CadSystemState = { ...prev, zoneUnplaced: false, zoneRect: z, autoBays: true, autoUnits: true, orientationPref: 'auto', handleSidePref: 'auto' }
                    const { nextSys } = optimizeSystemToMaxFiles(seeded, { lockDepths: true }, clientName, dwgNo, drawingName)
                    return nextSys
                  })
                }
                const firstPil = (activeSys.pillars || [])[0]
                const pilObj = firstPil
                  ? {
                      x: parseNonNeg(firstPil.x, 0),
                      y: parseNonNeg(firstPil.y, 0),
                      w: Math.max(50, parseNum(firstPil.w, 300)),
                      h: Math.max(50, parseNum(firstPil.h, 300)),
                    }
                  : undefined
                const pilPresets = computePillarZonePresets(roomW, roomL, pilObj)
                const otherZones = allSystemLayouts
                  .filter((_, idx) => idx !== safeSysIdx && !allSystemLayouts[idx]?.sys.zoneUnplaced)
                  .map((b) => {
                    if (b.sys.zoneRect && b.sys.zoneRect.w > 0 && b.sys.zoneRect.h > 0) return b.sys.zoneRect
                    const us = b.chosen?.positionedUnits || []
                    if (!us.length) return null
                    const x1 = Math.min(...us.map((u) => u.x1))
                    const y1 = Math.min(...us.map((u) => u.y1))
                    return { x: x1, y: y1, w: Math.max(...us.map((u) => u.x2)) - x1, h: Math.max(...us.map((u) => u.y2)) - y1 }
                  })
                  .filter((z): z is RoomZoneRect => Boolean(z))

                return (
                  <div style={{ padding: '6px 8px', borderRadius: 8, background: '#f0f9ff', border: '1px solid #bae6fd', display: 'flex', flexDirection: 'column', gap: 6 }}>
                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 4, flexWrap: 'wrap' }}>
                      <span className="font-mono" style={{ fontSize: 11, fontWeight: 700, color: '#0369a1' }}>
                        {activeSys.zoneUnplaced
                          ? `${activeSys.systemName}: Empty (Select Area)`
                          : curZ
                            ? `${activeSys.systemName}: X ${curZ.x}→${curZ.x + curZ.w} · Y ${curZ.y}→${curZ.y + curZ.h} (${curZ.w}×${curZ.h})`
                            : `${activeSys.systemName}: Full Room (0→${roomW} × 0→${roomL})`}
                      </span>
                      <div style={{ display: 'flex', gap: 4, flexWrap: 'wrap' }}>
                        <button
                          type="button"
                          className={dragSelectZoneMode ? 'btn primary xs' : 'btn ghost xs'}
                          style={{ fontSize: 10.5, padding: '2px 7px', borderColor: '#0284c7', color: dragSelectZoneMode ? '#fff' : '#0369a1', fontWeight: 700 }}
                          onClick={() => setDragSelectZoneMode((v) => !v)}
                        >
                          {dragSelectZoneMode ? '✕ Cancel' : '⬚ Drag Area'}
                        </button>
                        <button
                          type="button"
                          className="btn ghost xs"
                          style={{ fontSize: 10.5, padding: '2px 6px' }}
                          onClick={() => setShowZoneNumbers((v) => !v)}
                        >
                          {showZoneNumbers ? '▾ Hide' : '✎ Values'}
                        </button>
                      </div>
                    </div>

                    {showZoneNumbers && (
                      <>
                        <div style={{ display: 'flex', gap: 4, flexWrap: 'wrap' }}>
                          <button
                            type="button"
                            className="btn ghost xs"
                            style={{ fontSize: 10, padding: '1px 6px' }}
                            onClick={() => {
                              const p = buildParamsForSystem(activeSys, clientName, dwgNo, drawingName)
                              const rem = findLargestRemainingRoomRect(roomW, roomL, otherZones, p.pillars || [], p.doors || [], p.roomPolygon)
                              if (rem) applyPresetZone(rem)
                              else toast('No larger free rectangle found outside existing zones.', 'err')
                            }}
                          >
                            Remaining Space
                          </button>
                          {(curZ || activeSys.zoneUnplaced) && (
                            <button
                              type="button"
                              className="btn ghost xs"
                              style={{ fontSize: 10, padding: '1px 6px', color: '#475569' }}
                              onClick={() => updateActiveSys({ zoneUnplaced: false, zoneRect: undefined, selectedRankIdx: 0 })}
                            >
                              Full Room
                            </button>
                          )}
                          {pilPresets && (
                            <>
                              <button type="button" className="btn ghost xs" style={{ fontSize: 10, padding: '1px 6px' }} onClick={() => applyPresetZone(pilPresets.left)}>Left P1</button>
                              <button type="button" className="btn ghost xs" style={{ fontSize: 10, padding: '1px 6px' }} onClick={() => applyPresetZone(pilPresets.right)}>Right P1</button>
                              <button type="button" className="btn ghost xs" style={{ fontSize: 10, padding: '1px 6px' }} onClick={() => applyPresetZone(pilPresets.below)}>Below P1</button>
                              <button type="button" className="btn ghost xs" style={{ fontSize: 10, padding: '1px 6px' }} onClick={() => applyPresetZone(pilPresets.above)}>Above P1</button>
                            </>
                          )}
                        </div>
                        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(3, minmax(0, 1fr))', gap: 6 }}>
                          <label style={fieldLabelStyle}>
                            <span style={captionStyle}>Start X</span>
                            <input className="cad-input font-mono" type="number" placeholder="0" value={zoneFieldDraft?.field === 'x' ? zoneFieldDraft.val : curZ ? String(curZ.x) : ''} onBlur={() => setZoneFieldDraft(null)} onChange={(e) => setZoneValue('x', e.target.value)} />
                          </label>
                          <label style={fieldLabelStyle}>
                            <span style={captionStyle}>End X</span>
                            <input className="cad-input font-mono" type="number" placeholder={String(roomW)} value={zoneFieldDraft?.field === 'endX' ? zoneFieldDraft.val : curZ ? String(curZ.x + curZ.w) : ''} onBlur={() => setZoneFieldDraft(null)} onChange={(e) => setZoneValue('endX', e.target.value)} />
                          </label>
                          <label style={fieldLabelStyle}>
                            <span style={captionStyle}>Width (W)</span>
                            <input className="cad-input font-mono" type="number" placeholder={String(roomW)} value={zoneFieldDraft?.field === 'w' ? zoneFieldDraft.val : curZ ? String(curZ.w) : ''} onBlur={() => setZoneFieldDraft(null)} onChange={(e) => setZoneValue('w', e.target.value)} />
                          </label>
                          <label style={fieldLabelStyle}>
                            <span style={captionStyle}>Start Y</span>
                            <input className="cad-input font-mono" type="number" placeholder="0" value={zoneFieldDraft?.field === 'y' ? zoneFieldDraft.val : curZ ? String(curZ.y) : ''} onBlur={() => setZoneFieldDraft(null)} onChange={(e) => setZoneValue('y', e.target.value)} />
                          </label>
                          <label style={fieldLabelStyle}>
                            <span style={captionStyle}>End Y</span>
                            <input className="cad-input font-mono" type="number" placeholder={String(roomL)} value={zoneFieldDraft?.field === 'endY' ? zoneFieldDraft.val : curZ ? String(curZ.y + curZ.h) : ''} onBlur={() => setZoneFieldDraft(null)} onChange={(e) => setZoneValue('endY', e.target.value)} />
                          </label>
                          <label style={fieldLabelStyle}>
                            <span style={captionStyle}>Length (L)</span>
                            <input className="cad-input font-mono" type="number" placeholder={String(roomL)} value={zoneFieldDraft?.field === 'h' ? zoneFieldDraft.val : curZ ? String(curZ.h) : ''} onBlur={() => setZoneFieldDraft(null)} onChange={(e) => setZoneValue('h', e.target.value)} />
                          </label>
                        </div>
                      </>
                    )}
                  </div>
                )
              })()}

              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(3, minmax(0, 1fr))', gap: 8 }}>
                <label style={fieldLabelStyle}>
                  <span style={{ ...captionStyle, color: '#1d4ed8' }}>System H (QTN)</span>
                  <input
                    className="cad-input font-mono"
                    type="number"
                    placeholder="2200"
                    style={{ borderColor: '#2563eb', fontWeight: 700 }}
                    value={activeSys.systemHeightMm}
                    onChange={(e) => updateActiveSys({ systemHeightMm: e.target.value })}
                  />
                </label>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Top Clear (-mm)</span>
                  <input className="cad-input font-mono" type="number" placeholder="40" value={activeSys.topClearMm} onChange={(e) => updateActiveSys({ topClearMm: e.target.value })} />
                </label>
                <label style={fieldLabelStyle}>
                  <span style={{ ...captionStyle, color: '#1d4ed8' }}>Trolley+Track</span>
                  <input
                    className="cad-input font-mono"
                    type="number"
                    placeholder="160"
                    style={{ borderColor: '#2563eb' }}
                    value={activeSys.baseTrackMm}
                    onChange={(e) => updateActiveSys({ baseTrackMm: e.target.value })}
                  />
                </label>
              </div>

              {chosen && (
                <div className="font-mono" style={{ padding: '6px 9px', borderRadius: 6, background: '#f8fafc', border: '1px solid #e2e8f0', fontSize: 11, color: '#334155', lineHeight: 1.45 }}>
                  System H: <strong>{chosen.heightMm}</strong> · Body: <strong>{chosen.bodyHeightMm}</strong> (−{chosen.baseTrackMm} TR/TK) ·{' '}
                  <strong>{chosen.compartments} × {Math.round(chosen.compartmentPitchMm)} mm</strong>
                  {!hasRoom && (
                    <div style={{ color: '#166534', marginTop: 2 }}>
                      Min Floor Required: <strong>{chosen.roomWidthX} × {chosen.roomLengthY} mm</strong>
                    </div>
                  )}
                </div>
              )}

              <label style={fieldLabelStyle}>
                <span style={{ ...captionStyle, color: '#1d4ed8' }}>Drawing Name (Shown on PDF &amp; CAD)</span>
                <input className="cad-input" type="text" placeholder="e.g. Basement Compactor Layout" value={drawingName} onChange={(e) => setDrawingName(e.target.value)} />
              </label>

              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(2, minmax(0, 1fr))', gap: 8 }}>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Client Name</span>
                  <input className="cad-input" type="text" placeholder="Enter client name" value={clientName} onChange={(e) => setClientName(e.target.value)} />
                </label>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Drawing / QTN No</span>
                  <input className="cad-input font-mono" type="text" placeholder="e.g. QTN-101" value={dwgNo} onChange={(e) => setDwgNo(e.target.value)} />
                </label>
              </div>

              <div style={{ display: 'grid', gridTemplateColumns: 'minmax(0, 1fr) 88px', gap: 8 }}>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>System name</span>
                  <input className="cad-input" value={activeSys.systemName} disabled={isFinalLocked}
                    onChange={(e) => updateActiveSys({ systemName: e.target.value, customSystemName: true })} />
                </label>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Sets Qty</span>
                  <input className="cad-input font-mono" type="number" min="1" step="1" disabled={isFinalLocked}
                    value={activeSys.setCount ?? '1'}
                    onChange={(e) => updateActiveSys({ setCount: e.target.value, customSetCount: true })}
                    onBlur={(e) => { if (e.target.value !== String(cadSetCount(e.target.value))) updateActiveSys({ setCount: String(cadSetCount(e.target.value)) }) }} />
                </label>
              </div>
              {activeSys.tableOverrides?.projectText?.trim() && (
                <div className="tiny muted">The project line uses custom text. Clear Project Title Line in Table &amp; Specs to show the system name.</div>
              )}
              {chosen && <div style={{ fontSize: 11, color: '#475569', lineHeight: 1.6 }}>
                Per set · {chosen.bodies} bodies · {chosen.totalShelves} shelves · ≈ {chosen.approxFiles} files
                {cadSetCount(activeSys.setCount) > 1 && <div style={{ color: '#1d4ed8', fontWeight: 600 }}>
                  Total · {chosen.bodies * cadSetCount(activeSys.setCount)} bodies · {chosen.totalShelves * cadSetCount(activeSys.setCount)} shelves · ≈ {chosen.approxFiles * cadSetCount(activeSys.setCount)} files
                </div>}
              </div>}
            </div>

            {/* 2. Doors & Gap (Available in both Room and 0x0 Open-Floor modes; empty by default) */}
            {!hasRoom && (
              <div className="card" style={{ padding: '8px 12px', background: '#f0fdf4', borderColor: '#bbf7d0', fontSize: 11.5, color: '#166534', lineHeight: 1.4 }}>
                <strong>Open-Floor Mode (No Room):</strong> No room walls drawn. You can still add optional doors below if needed.
              </div>
            )}
            <div className="card" style={{ padding: 12, display: 'flex', flexDirection: 'column', gap: 8 }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderBottom: '1px solid #e2e8f0', paddingBottom: 6 }}>
                  <strong style={{ fontSize: 12, color: '#0f172a' }}>2. DOOR LOCATION &amp; GAP</strong>
                  <button
                    type="button"
                    className="btn ghost xs"
                    onClick={() =>
                      updateActiveSys((prev) => ({
                        ...prev,
                        doors: [...prev.doors, { wall: 'left', offset: '0', width: '900', swing: 'inward', gap: '150' }],
                      }))
                    }
                  >
                    + Add Door
                  </button>
                </div>

                {activeSys.doors.length === 0 ? (
                  <div className="tiny muted" style={{ padding: '4px 0' }}>
                    No doors by default. Click <strong>+ Add Door</strong> if you want to place a door{hasRoom ? '' : ' (works even when Room is 0)'}.
                  </div>
                ) : (
                  activeSys.doors.map((d, idx) => {
                    const numDoor: DoorSpec = {
                      wall: d.wall,
                      swing: d.swing,
                      offset: parseNonNeg(d.offset, 0),
                      width: Math.max(300, parseNum(d.width, 900)),
                      gap: parseNonNeg(d.gap, 0),
                    }
                    return (
                      <div key={idx} style={{ padding: 8, borderRadius: 7, background: '#f8fafc', border: '1px solid #e2e8f0', display: 'flex', flexDirection: 'column', gap: 7 }}>
                        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: 11.5 }}>
                          <span>
                            <strong>Door {idx + 1}</strong>{' '}
                            <span className="font-mono" style={{ color: '#64748b' }}>
                              ({numDoor.offset}→{numDoor.offset + numDoor.width} · Clear: {getDoorClearDepth(numDoor)} mm)
                            </span>
                          </span>
                          <div style={{ display: 'flex', alignItems: 'center', gap: 4 }}>
                            {d.swing !== 'double_inward' && d.swing !== 'double_outward' && (
                              <button
                                type="button"
                                className="btn ghost xs"
                                style={{ fontSize: 10.5, padding: '0 6px' }}
                                title="Switch door hinge side (Left <-> Right or Bottom <-> Top)"
                                onClick={() =>
                                  updateActiveSys((prev) => ({
                                    ...prev,
                                    doors: prev.doors.map((x, i) => {
                                      if (i !== idx) return x
                                      const cur: 'start' | 'end' = x.hingeSide ?? (x.wall === 'right' ? 'end' : 'start')
                                      return { ...x, hingeSide: cur === 'start' ? 'end' : 'start' }
                                    }),
                                  }))
                                }
                              >
                                ⇄ {(d.hingeSide ?? (d.wall === 'right' ? 'end' : 'start')) === 'start'
                                  ? (d.wall === 'top' || d.wall === 'bottom' ? 'Left→Right' : 'Bot→Top')
                                  : (d.wall === 'top' || d.wall === 'bottom' ? 'Right→Left' : 'Top→Bot')}
                              </button>
                            )}
                            <button
                              type="button"
                              className="btn ghost xs"
                              style={{ color: '#dc2626', padding: '0 6px' }}
                              onClick={() =>
                                updateActiveSys((prev) => ({
                                  ...prev,
                                  doors: prev.doors.filter((_, i) => i !== idx),
                                }))
                              }
                            >
                              ✕
                            </button>
                          </div>
                        </div>
                        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(2, minmax(0, 1fr))', gap: 8 }}>
                          <label style={fieldLabelStyle}>
                            <span style={captionStyle}>Wall</span>
                            <select
                              className="cad-select"
                              value={d.wall}
                              onChange={(e) =>
                                updateActiveSys((prev) => ({
                                  ...prev,
                                  doors: prev.doors.map((x, i) => (i === idx ? { ...x, wall: e.target.value as DoorWall } : x)),
                                }))
                              }
                            >
                              <option value="left">Left Wall</option>
                              <option value="right">Right Wall</option>
                              <option value="top">Top Wall</option>
                              <option value="bottom">Bottom Wall</option>
                            </select>
                          </label>
                          <label style={fieldLabelStyle}>
                            <span style={captionStyle}>Swing</span>
                            <select
                              className="cad-select"
                              value={d.swing}
                              onChange={(e) =>
                                updateActiveSys((prev) => ({
                                  ...prev,
                                  doors: prev.doors.map((x, i) => (i === idx ? { ...x, swing: e.target.value as DoorSwing } : x)),
                                }))
                              }
                            >
                              <option value="inward">Inward</option>
                              <option value="double_inward">In (Double)</option>
                              <option value="outward">Outward</option>
                              <option value="double_outward">Out (Double)</option>
                            </select>
                          </label>
                        </div>
                        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(4, minmax(0, 1fr))', gap: 6 }}>
                          <label style={fieldLabelStyle}>
                            <span style={captionStyle}>Start</span>
                            <input
                              className="cad-input font-mono"
                              type="number"
                              value={d.offset}
                              onChange={(e) =>
                                updateActiveSys((prev) => ({
                                  ...prev,
                                  doors: prev.doors.map((x, i) => (i === idx ? { ...x, offset: e.target.value } : x)),
                                }))
                              }
                            />
                          </label>
                          <label style={fieldLabelStyle}>
                            <span style={captionStyle}>End</span>
                            <input
                              className="cad-input font-mono"
                              type="number"
                              value={String(parseNonNeg(d.offset, 0) + parseNonNeg(d.width, 900))}
                              onChange={(e) => {
                                const endVal = Math.max(parseNonNeg(d.offset, 0) + 300, Math.round(Number(e.target.value) || 0))
                                const nextW = String(Math.max(300, endVal - parseNonNeg(d.offset, 0)))
                                updateActiveSys((prev) => ({
                                  ...prev,
                                  doors: prev.doors.map((x, i) => (i === idx ? { ...x, width: nextW } : x)),
                                }))
                              }}
                            />
                          </label>
                          <label style={fieldLabelStyle}>
                            <span style={captionStyle}>Width</span>
                            <input
                              className="cad-input font-mono"
                              type="number"
                              placeholder="900"
                              value={d.width}
                              onChange={(e) =>
                                updateActiveSys((prev) => ({
                                  ...prev,
                                  doors: prev.doors.map((x, i) => (i === idx ? { ...x, width: e.target.value } : x)),
                                }))
                              }
                            />
                          </label>
                          <label style={fieldLabelStyle}>
                            <span style={{ ...captionStyle, color: '#1d4ed8' }}>Gap</span>
                            <input
                              className="cad-input font-mono"
                              type="number"
                              value={d.gap}
                              style={{ borderColor: '#2563eb' }}
                              onChange={(e) =>
                                updateActiveSys((prev) => ({
                                  ...prev,
                                  doors: prev.doors.map((x, i) => (i === idx ? { ...x, gap: e.target.value } : x)),
                                }))
                              }
                            />
                          </label>
                        </div>
                      </div>
                    )
                  })
                )}

                {/* Pillars / Columns inside Room */}
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderTop: '1px solid #e2e8f0', paddingTop: 8, marginTop: 4 }}>
                  <strong style={{ fontSize: 11.5, color: '#0f172a' }}>PILLARS / COLUMNS (MM)</strong>
                  <button
                    type="button"
                    className="btn ghost xs"
                    onClick={() =>
                      updateActiveSys((prev) => ({
                        ...prev,
                        pillars: [
                          ...(prev.pillars || []),
                          { x: '0', y: '0', w: '300', h: '300', label: `P${(prev.pillars || []).length + 1}` },
                        ],
                      }))
                    }
                  >
                    + Add Pillar
                  </button>
                </div>

                {(!activeSys.pillars || activeSys.pillars.length === 0) ? (
                  <div className="tiny muted">No pillars added. Add any structural columns so units &amp; bays clear them cleanly.</div>
                ) : (
                  activeSys.pillars.map((pil, pIdx) => (
                    <div key={pIdx} style={{ padding: 8, borderRadius: 7, background: '#f8fafc', border: '1px solid #e2e8f0', display: 'flex', flexDirection: 'column', gap: 6 }}>
                      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: 11, gap: 6 }}>
                        <input
                          className="cad-input"
                          style={{ width: 76, fontWeight: 700, fontSize: 11, height: 24 }}
                          value={pil.label || `P${pIdx + 1}`}
                          onChange={(e) =>
                            updateActiveSys((prev) => ({
                              ...prev,
                              pillars: (prev.pillars || []).map((x, i) => (i === pIdx ? { ...x, label: e.target.value } : x)),
                            }))
                          }
                        />
                        <span className="font-mono tiny muted" style={{ fontSize: 10 }}>
                          X:{parseNonNeg(pil.x, 0)}→{parseNonNeg(pil.x, 0) + parseNonNeg(pil.w, 0)} · Y:{parseNonNeg(pil.y, 0)}→{parseNonNeg(pil.y, 0) + parseNonNeg(pil.h, 0)}
                        </span>
                        <button
                          type="button"
                          className="btn ghost xs"
                          style={{ color: '#dc2626', padding: '0 6px' }}
                          onClick={() =>
                            updateActiveSys((prev) => ({
                              ...prev,
                              pillars: (prev.pillars || []).filter((_, i) => i !== pIdx),
                            }))
                          }
                        >
                          ✕
                        </button>
                      </div>
                      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(3, minmax(0, 1fr))', gap: 6 }}>
                        <label style={fieldLabelStyle}>
                          <span style={captionStyle}>Start X</span>
                          <input
                            className="cad-input font-mono"
                            type="number"
                            value={pil.x}
                            onChange={(e) =>
                              updateActiveSys((prev) => ({
                                ...prev,
                                pillars: (prev.pillars || []).map((x, i) => (i === pIdx ? { ...x, x: e.target.value } : x)),
                              }))
                            }
                          />
                        </label>
                        <label style={fieldLabelStyle}>
                          <span style={captionStyle}>End X</span>
                          <input
                            className="cad-input font-mono"
                            type="number"
                            value={String(parseNonNeg(pil.x, 0) + parseNonNeg(pil.w, 0))}
                            onChange={(e) => {
                              const endX = Math.max(parseNonNeg(pil.x, 0) + 50, Math.round(Number(e.target.value) || 0))
                              const nextW = String(Math.max(50, endX - parseNonNeg(pil.x, 0)))
                              updateActiveSys((prev) => ({
                                ...prev,
                                pillars: (prev.pillars || []).map((x, i) => (i === pIdx ? { ...x, w: nextW } : x)),
                              }))
                            }}
                          />
                        </label>
                        <label style={fieldLabelStyle}>
                          <span style={captionStyle}>W (mm)</span>
                          <input
                            className="cad-input font-mono"
                            type="number"
                            value={pil.w}
                            onChange={(e) =>
                              updateActiveSys((prev) => ({
                                ...prev,
                                pillars: (prev.pillars || []).map((x, i) => (i === pIdx ? { ...x, w: e.target.value } : x)),
                              }))
                            }
                          />
                        </label>
                        <label style={fieldLabelStyle}>
                          <span style={captionStyle}>Start Y</span>
                          <input
                            className="cad-input font-mono"
                            type="number"
                            value={pil.y}
                            onChange={(e) =>
                              updateActiveSys((prev) => ({
                                ...prev,
                                pillars: (prev.pillars || []).map((x, i) => (i === pIdx ? { ...x, y: e.target.value } : x)),
                              }))
                            }
                          />
                        </label>
                        <label style={fieldLabelStyle}>
                          <span style={captionStyle}>End Y</span>
                          <input
                            className="cad-input font-mono"
                            type="number"
                            value={String(parseNonNeg(pil.y, 0) + parseNonNeg(pil.h, 0))}
                            onChange={(e) => {
                              const endY = Math.max(parseNonNeg(pil.y, 0) + 50, Math.round(Number(e.target.value) || 0))
                              const nextH = String(Math.max(50, endY - parseNonNeg(pil.y, 0)))
                              updateActiveSys((prev) => ({
                                ...prev,
                                pillars: (prev.pillars || []).map((x, i) => (i === pIdx ? { ...x, h: nextH } : x)),
                              }))
                            }}
                          />
                        </label>
                        <label style={fieldLabelStyle}>
                          <span style={captionStyle}>D (mm)</span>
                          <input
                            className="cad-input font-mono"
                            type="number"
                            value={pil.h}
                            onChange={(e) =>
                              updateActiveSys((prev) => ({
                                ...prev,
                                pillars: (prev.pillars || []).map((x, i) => (i === pIdx ? { ...x, h: e.target.value } : x)),
                              }))
                            }
                          />
                        </label>
                      </div>
                    </div>
                  ))
                )}

                {chosen && activeSys.doors.length > 0 && (
                  <div
                    style={{
                      padding: '6px 8px',
                      borderRadius: 6,
                      fontSize: 11.5,
                      fontWeight: 700,
                      background: chosen.clashes.length === 0 ? '#f0fdf4' : '#fef2f2',
                      color: chosen.clashes.length === 0 ? '#166534' : '#b91c1c',
                      border: `1px solid ${chosen.clashes.length === 0 ? '#86efac' : '#fecaca'}`,
                    }}
                  >
                    {chosen.clashes.length === 0 ? '✓ All Doors & Pillars Clear — Zero Interference' : `⚠ ${chosen.clashes[0]}`}
                  </div>
                )}
              </div>
            </>
            )}

            {inspectorTab === 'layout' && (
            <>
            {/* 3. Total Width Scenarios + Bays & Per-Bay Width */}
            <div className="cad-card" style={{ display: 'flex', flexDirection: 'column', gap: 9 }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderBottom: '1px solid #e2e8f0', paddingBottom: 6, gap: 6 }}>
                <strong style={{ fontSize: 12, color: '#0f172a' }}>3. WIDTH SPLIT &amp; BAYS (1170 / 915 / 750)</strong>
                <div style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
                  {hasRoom && !activeSys.autoBays && (
                    <button
                      type="button"
                      className="btn ghost xs"
                      style={{ fontSize: 10, padding: '1px 6px', color: '#1d4ed8', borderColor: '#93c5fd' }}
                      title="Keep your selected bay count/widths and auto-solve unit qty, orientation, and handles around them"
                      onClick={() => applyBestMaxCapacityLayout(undefined, { lockBays: true, lockDepths: true })}
                    >
                      ★ Fit Units to Bays
                    </button>
                  )}
                  <label style={{ fontSize: 11.5, display: 'inline-flex', alignItems: 'center', gap: 4, cursor: 'pointer', color: hasRoom ? '#0f172a' : '#94a3b8' }}>
                    <input
                      type="checkbox"
                      checked={activeSys.autoBays && hasRoom}
                      disabled={!hasRoom}
                      onChange={(e) => updateActiveSys({ selectedRankIdx: 0, autoBays: e.target.checked })}
                    />
                    Auto Fit Room
                  </label>
                </div>
              </div>

              {/* Total Width -> Best Scenario Solver */}
              <div style={{ display: 'flex', alignItems: 'flex-end', gap: 6 }}>
                <label style={{ ...fieldLabelStyle, flex: 1 }}>
                  <span style={captionStyle}>Total Width (mm) → Auto Bay Split</span>
                  <input
                    className="cad-input font-mono"
                    type="number"
                    placeholder="e.g. 2745, 3510, 2835"
                    value={activeSys.totalWidthInput}
                    onChange={(e) => updateActiveSys({ totalWidthInput: e.target.value })}
                  />
                </label>
                <button
                  type="button"
                  className="btn primary xs"
                  style={{ height: 30, whiteSpace: 'nowrap' }}
                  disabled={widthScenarios.length === 0}
                  onClick={() => {
                    const best = widthScenarios[0]
                    if (!best) return
                    updateActiveSys({ autoBays: false, manualBayWidths: best.bayWidths.map(String), selectedRankIdx: 0 })
                  }}
                >
                  Best Split
                </button>
              </div>

              {widthScenarios.length > 0 && (
                <div style={{ display: 'flex', flexWrap: 'wrap', gap: 4 }}>
                  {widthScenarios.slice(0, 4).map((sc, sIdx) => {
                    const isCur = activeSys.manualBayWidths.join('+') === sc.bayWidths.join('+')
                    return (
                      <button
                        key={sIdx}
                        type="button"
                        className="font-mono"
                        onClick={() =>
                          updateActiveSys({
                            autoBays: false,
                            manualBayWidths: sc.bayWidths.map(String),
                            selectedRankIdx: 0,
                          })
                        }
                        style={{
                          fontSize: 10.5,
                          padding: '3px 7px',
                          borderRadius: 6,
                          cursor: 'pointer',
                          border: isCur ? '1.5px solid #2563eb' : '1px solid #cbd5e1',
                          background: isCur ? '#eff6ff' : '#f8fafc',
                          color: isCur ? '#1d4ed8' : '#334155',
                          fontWeight: isCur ? 700 : 500,
                        }}
                      >
                        {sc.bayWidths.join('+')}={sc.span} ({sc.bayCount}B)
                      </button>
                    )
                  })}
                </div>
              )}

              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: 11.5, gap: 8 }}>
                <div style={{ display: 'flex', gap: 8 }}>
                  {[1170, 915, 750].map((v) => (
                    <label key={v} className="font-mono" style={{ display: 'inline-flex', alignItems: 'center', gap: 3, cursor: 'pointer' }}>
                      <input type="checkbox" checked={activeSys.allowedBays.includes(v)} onChange={(e) => toggleAllowedBay(v, e.target.checked)} />
                      {v}
                    </label>
                  ))}
                </div>
                <div style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
                  <label style={{ display: 'inline-flex', alignItems: 'center', gap: 4 }}>
                    <span style={{ color: '#475569', fontWeight: 600 }}>Bays:</span>
                    <input
                      className="cad-input font-mono"
                      type="number"
                      min={1}
                      max={15}
                      style={{
                        width: 54,
                        textAlign: 'center',
                        borderColor: bayFitStatus.error ? '#dc2626' : undefined,
                        color: bayFitStatus.error ? '#b91c1c' : undefined,
                        fontWeight: 700,
                      }}
                      value={bayCountDraft !== null ? bayCountDraft : (activeSys.autoBays && hasRoom && chosen ? chosen.bayWidths.length : activeSys.manualBayWidths.length)}
                      onFocus={(e) => e.currentTarget.select()}
                      onBlur={() => setBayCountDraft(null)}
                      onChange={(e) => {
                        const raw = e.target.value.trim()
                        if (raw === '') {
                          setBayCountDraft('')
                          return
                        }
                        setBayCountDraft(null)
                        const cnt = Math.max(1, Math.min(15, Math.round(Number(raw) || 1)))
                        const allowed = activeSys.allowedBays.length > 0 ? activeSys.allowedBays : [1170, 915, 750]
                        const minAllowed = Math.min(...allowed)
                        const targetW = parseNonNeg(activeSys.totalWidthInput, 0)
                        const roomMaxW = hasRoom && chosen?.maxAvailableBaySpanMm ? chosen.maxAvailableBaySpanMm : 0
                        const limitW =
                          targetW > 0 && roomMaxW > 0 ? Math.min(targetW, roomMaxW) : targetW > 0 ? targetW : roomMaxW

                        if (limitW > 0) {
                          const fit = solveBaysForCountAndWidth(cnt, limitW, allowed)
                          if (fit.ok && fit.bayWidths.length === cnt) {
                            updateActiveSys({
                              autoBays: false,
                              manualBayWidths: fit.bayWidths.map(String),
                              selectedRankIdx: 0,
                            })
                            return
                          }
                          if (fit.error) {
                            toast(fit.error, 'err')
                          }
                          updateActiveSys({
                            autoBays: false,
                            manualBayWidths: Array.from({ length: cnt }, () => String(minAllowed)),
                            selectedRankIdx: 0,
                          })
                          return
                        }

                        updateActiveSys((prev) => {
                          const base = prev.autoBays && hasRoom && chosen ? chosen.bayWidths.map(String) : prev.manualBayWidths
                          const nextBays = Array.from({ length: cnt }, (_, i) => base[i] ?? '915')
                          return { ...prev, autoBays: false, manualBayWidths: nextBays }
                        })
                      }}
                    />
                  </label>
                  <label style={{ display: 'inline-flex', alignItems: 'center', gap: 3 }} title="Max auto-generated bays limit (standard 6 bays)">
                    <span style={{ color: '#64748b', fontSize: 10, fontWeight: 600 }}>Max:</span>
                    <input
                      className="cad-input font-mono"
                      type="number"
                      min={1}
                      max={16}
                      style={{ width: 42, textAlign: 'center', fontWeight: 700 }}
                      value={activeSys.maxBaysPref || '6'}
                      onChange={(e) => updateActiveSys({ selectedRankIdx: 0, maxBaysPref: e.target.value })}
                    />
                  </label>
                </div>
              </div>
              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(3, minmax(0, 1fr))', gap: 8 }}>
                {(activeSys.autoBays && hasRoom && chosen ? chosen.bayWidths.map(String) : activeSys.manualBayWidths).map((bw, idx) => (
                  <label key={idx} style={fieldLabelStyle}>
                    <span style={{ ...captionStyle, fontFamily: 'monospace' }}>Bay {idx + 1}</span>
                    <input
                      className="cad-input font-mono"
                      type="number"
                      placeholder="915"
                      value={bw}
                      style={{
                        fontWeight: 700,
                        textAlign: 'center',
                        borderColor: bayFitStatus.error ? '#fca5a5' : undefined,
                      }}
                      onChange={(e) => {
                        const nextVal = e.target.value
                        updateActiveSys((prev) => {
                          const base = prev.autoBays && hasRoom && chosen ? chosen.bayWidths.map(String) : [...prev.manualBayWidths]
                          base[idx] = nextVal
                          return { ...prev, autoBays: false, manualBayWidths: base }
                        })
                      }}
                    />
                  </label>
                ))}
              </div>
              {bayFitStatus.error && (
                <div
                  style={{
                    padding: '7px 9px',
                    borderRadius: 6,
                    fontSize: 11.5,
                    fontWeight: 700,
                    background: '#fef2f2',
                    color: '#b91c1c',
                    border: '1px solid #fecaca',
                    display: 'flex',
                    flexDirection: 'column',
                    gap: 6,
                  }}
                >
                  <span>⚠ {bayFitStatus.error}</span>
                  <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
                    {bayFitStatus.expandZone && (
                      <button
                        type="button"
                        className="btn primary xs"
                        style={{ background: '#0284c7', borderColor: '#0284c7' }}
                        onClick={() =>
                          updateActiveSys({
                            zoneUnplaced: false,
                            zoneRect: bayFitStatus.expandZone!,
                            selectedRankIdx: 0,
                          })
                        }
                      >
                        ↗ Expand Zone to {bayFitStatus.expandZone.w}×{bayFitStatus.expandZone.h} mm
                      </button>
                    )}
                    {bayFitStatus.canAutoRefit && bayFitStatus.refitWidths.length > 0 && (
                      <button
                        type="button"
                        className="btn primary xs"
                        style={{ background: '#dc2626', borderColor: '#dc2626' }}
                        onClick={() =>
                          updateActiveSys({
                            autoBays: false,
                            manualBayWidths: bayFitStatus.refitWidths.map(String),
                            selectedRankIdx: 0,
                          })
                        }
                      >
                        Auto-Fit {bayFitStatus.refitWidths.length} Bays ({bayFitStatus.refitWidths.join('+')})
                      </button>
                    )}
                  </div>
                </div>
              )}
            </div>

            {/* 4. Faces, Handles (200+600), Depths & Tracks */}
            <div className="card" style={{ padding: 12, display: 'flex', flexDirection: 'column', gap: 9 }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderBottom: '1px solid #e2e8f0', paddingBottom: 6, gap: 6 }}>
                <strong style={{ fontSize: 12, color: '#0f172a' }}>4. FACES, HANDLES (200+600) &amp; TRACKS</strong>
                <div style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
                  {hasRoom && !activeSys.autoUnits && (
                    <button
                      type="button"
                      className="btn ghost xs"
                      style={{ fontSize: 10, padding: '1px 6px', color: '#1d4ed8', borderColor: '#93c5fd' }}
                      title="Keep your chosen unit qty & depths and auto-solve best bays, direction & handle placement"
                      onClick={() => applyBestMaxCapacityLayout(undefined, { lockUnits: true, lockDepths: true })}
                    >
                      ★ Fit Bays to Qty
                    </button>
                  )}
                  <label style={{ fontSize: 11.5, display: 'inline-flex', alignItems: 'center', gap: 4, cursor: 'pointer', color: hasRoom ? '#0f172a' : '#94a3b8' }}>
                    <input
                      type="checkbox"
                      checked={activeSys.autoUnits && hasRoom}
                      disabled={!hasRoom}
                      onChange={(e) => updateActiveSys({ selectedRankIdx: 0, autoUnits: e.target.checked })}
                    />
                    Auto Pack
                  </label>
                </div>
              </div>

              {activeSys.qtnFacesSummary && (
                <div className="font-mono" style={{ padding: '5px 8px', borderRadius: 6, background: '#eff6ff', border: '1px solid #bfdbfe', fontSize: 11, color: '#1e40af', fontWeight: 600 }}>
                  QTN Specs: {activeSys.qtnFacesSummary}
                </div>
              )}

              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(3, minmax(0, 1fr))', gap: 8 }}>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Bay Direction</span>
                  <select className="cad-select" value={activeSys.orientationPref} onChange={(e) => updateActiveSys({ selectedRankIdx: 0, orientationPref: e.target.value as OrientationPref })}>
                    <option value="auto">Auto</option>
                    <option value="horizontal">Horiz (L↔R)</option>
                    <option value="vertical">Vert (B↕T)</option>
                  </select>
                </label>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Aisle Flip</span>
                  <select className="cad-select" value={activeSys.aisleSidePref} onChange={(e) => updateActiveSys({ selectedRankIdx: 0, aisleSidePref: e.target.value as SidePref })}>
                    <option value="auto">Auto</option>
                    <option value="start">Left / Bot</option>
                    <option value="end">Right / Top 180°</option>
                  </select>
                </label>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Handle Side</span>
                  <select className="cad-select" value={activeSys.handleSidePref} onChange={(e) => updateActiveSys({ selectedRankIdx: 0, handleSidePref: e.target.value as SidePref })}>
                    <option value="auto">Auto</option>
                    <option value="start">Bot / Left</option>
                    <option value="end">Top / Right</option>
                  </select>
                </label>
              </div>

              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(3, minmax(0, 1fr))', gap: 8 }}>
                <label style={fieldLabelStyle}>
                  <span style={{ ...captionStyle, color: '#1d4ed8' }}>Handle (mm)</span>
                  <input className="cad-input font-mono" style={{ borderColor: '#2563eb' }} type="number" placeholder="200" value={activeSys.handleDepthMm} onChange={(e) => updateActiveSys({ handleDepthMm: e.target.value })} />
                </label>
                <label style={fieldLabelStyle}>
                  <span style={{ ...captionStyle, color: '#1d4ed8' }}>From Handle</span>
                  <input className="cad-input font-mono" style={{ borderColor: '#2563eb' }} type="number" placeholder="600" value={activeSys.handleGapMm} onChange={(e) => updateActiveSys({ handleGapMm: e.target.value })} />
                </label>
                <label style={fieldLabelStyle} title="Space behind the compactor (opposite the Handle side). Enter 0 for flush against wall.">
                  <span style={captionStyle}>Back Space (0+)</span>
                  <input className="cad-input font-mono" type="number" min={0} placeholder="100" value={activeSys.backGapMm} onChange={(e) => updateActiveSys({ backGapMm: e.target.value })} />
                </label>
              </div>

              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(3, minmax(0, 1fr))', gap: 8 }}>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>SFFU Depth</span>
                  <input
                    className="cad-input font-mono"
                    type="number"
                    list="cad-sffu-depths"
                    placeholder="330"
                    value={activeSys.sffuDepth}
                    onChange={(e) => updateActiveSys({ selectedRankIdx: 0, sffuDepth: e.target.value })}
                  />
                  <datalist id="cad-sffu-depths">
                    <option value="330" />
                    <option value="406" />
                    <option value="475" />
                  </datalist>
                </label>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>DFMU Depth</span>
                  <input
                    className="cad-input font-mono"
                    type="number"
                    list="cad-dfmu-depths"
                    placeholder="610"
                    value={activeSys.dfmuDepth}
                    onChange={(e) => updateActiveSys({ selectedRankIdx: 0, dfmuDepth: e.target.value })}
                  />
                  <datalist id="cad-dfmu-depths">
                    <option value="610" />
                    <option value="762" />
                    <option value="900" />
                  </datalist>
                </label>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>SFMU Depth</span>
                  <input
                    className="cad-input font-mono"
                    type="number"
                    list="cad-sffu-depths"
                    placeholder="475"
                    value={activeSys.sfmuDepth}
                    onChange={(e) => updateActiveSys({ selectedRankIdx: 0, sfmuDepth: e.target.value })}
                  />
                </label>
              </div>

              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(4, minmax(0, 1fr))', gap: 8 }}>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Fixed SFFU</span>
                  <select
                    className="cad-select"
                    value={activeSys.includeStartSffu ? 'yes' : 'no'}
                    onChange={(e) => updateActiveSys({ selectedRankIdx: 0, includeStartSffu: e.target.value === 'yes' })}
                  >
                    <option value="yes">1 SFFU</option>
                    <option value="no">None</option>
                  </select>
                </label>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Aisle End</span>
                  <select className="cad-select" value={activeSys.endUnitPref} onChange={(e) => updateActiveSys({ selectedRankIdx: 0, endUnitPref: e.target.value as EndUnitPref })}>
                    <option value="auto">Auto</option>
                    <option value="sfmu">SFMU (Close Door)</option>
                    <option value="dual_sfmu">Dual SFMU (2 Close Doors)</option>
                    <option value="dfmu_door">DFMU-D</option>
                    <option value="dual_sffu">Dual SFFU</option>
                    <option value="none">None</option>
                  </select>
                </label>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>DFMU Qty</span>
                  <input
                    className="cad-input font-mono"
                    type="number"
                    placeholder="3"
                    value={activeSys.autoUnits && hasRoom && chosen ? String(chosen.dfmuCount) : activeSys.manualDfmuQty}
                    onChange={(e) => updateActiveSys({ autoUnits: false, manualDfmuQty: e.target.value })}
                  />
                </label>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Compartments</span>
                  <input
                    className="cad-input font-mono"
                    type="text"
                    list="cad-comp-opts"
                    placeholder="5"
                    value={activeSys.compartmentsPref}
                    onChange={(e) => updateActiveSys({ compartmentsPref: e.target.value })}
                  />
                  <datalist id="cad-comp-opts">
                    <option value="auto" />
                    <option value="4" />
                    <option value="5" />
                    <option value="6" />
                    <option value="7" />
                    <option value="8" />
                    <option value="9" />
                  </datalist>
                </label>
              </div>

              <div>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: 11, marginBottom: 4, gap: 6 }}>
                  <span style={{ color: '#475569', fontWeight: 600 }}>Walking Aisle (mm):</span>
                  <div style={{ display: 'flex', alignItems: 'center', gap: 4 }}>
                    <input
                      className="cad-input font-mono"
                      type="number"
                      placeholder="900"
                      style={{ width: 68, height: 24, textAlign: 'center' }}
                      value={activeSys.walkingMm}
                      onChange={(e) => updateActiveSys({ walkingMm: e.target.value })}
                    />
                    <button type="button" className="btn ghost xs font-mono" onClick={() => updateActiveSys({ walkingMm: '750' })}>750</button>
                    <button type="button" className="btn ghost xs font-mono" onClick={() => updateActiveSys({ walkingMm: '900' })}>900</button>
                  </div>
                </div>
                <input
                  type="range"
                  min={500}
                  max={1800}
                  step={10}
                  value={parseNum(activeSys.walkingMm, 900)}
                  onChange={(e) => updateActiveSys({ walkingMm: e.target.value })}
                  style={{ width: '100%' }}
                />
              </div>

              {/* Per-Face / Per-Unit Custom Depths */}
              {chosen && chosen.units.length > 0 && (() => {
                const ovCount = Object.keys(activeSys.unitFaceDepths || {}).length
                return (
                  <div style={{ borderTop: '1px solid #e2e8f0', paddingTop: 8, display: 'flex', flexDirection: 'column', gap: 6 }}>
                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 6 }}>
                      <button
                        type="button"
                        className="btn ghost xs"
                        style={{ fontSize: 11, fontWeight: 700, color: '#1e40af', padding: '2px 8px', borderColor: '#bfdbfe' }}
                        onClick={() => setShowFaceDepthEditor((v) => !v)}
                      >
                        {showFaceDepthEditor ? '▾ Hide Face Depths' : '▸ Custom Depth Per Face'}
                        {ovCount > 0 ? ` (${ovCount} custom)` : ''}
                      </button>
                      {ovCount > 0 && (
                        <button
                          type="button"
                          className="btn ghost xs"
                          style={{ fontSize: 10.5, color: '#b91c1c', padding: '2px 6px' }}
                          onClick={() => updateActiveSys({ unitFaceDepths: undefined })}
                        >
                          Reset All
                        </button>
                      )}
                    </div>
                    {showFaceDepthEditor && (
                      <div
                        style={{
                          maxHeight: 200,
                          overflowY: 'auto',
                          display: 'flex',
                          flexDirection: 'column',
                          gap: 5,
                          padding: 6,
                          borderRadius: 6,
                          background: '#f8fafc',
                          border: '1px solid #e2e8f0',
                        }}
                      >
                        {chosen.units.map((u, uIdx) => {
                          const ov = activeSys.unitFaceDepths?.[u.label]
                          const defaultHalf1 = Math.round(u.depth / 2)
                          const valF1 = ov?.f1 !== undefined ? String(ov.f1) : String(u.faces >= 2 ? (u.faceDepths?.[0] ?? defaultHalf1) : u.depth)
                          const valF2 = ov?.f2 !== undefined ? String(ov.f2) : String(u.faceDepths?.[1] ?? (u.depth - (u.faceDepths?.[0] ?? defaultHalf1)))
                          const updateFace = (field: 'f1' | 'f2', rawStr: string) => {
                            const n = Math.round(Number(rawStr))
                            updateActiveSys((prev) => {
                              const cur = { ...(prev.unitFaceDepths || {}) }
                              const prevEntry = { ...(cur[u.label] || {}) }
                              if (!rawStr.trim() || !Number.isFinite(n) || n <= 0) {
                                delete prevEntry[field]
                              } else {
                                prevEntry[field] = n
                              }
                              if (prevEntry.f1 === undefined && prevEntry.f2 === undefined) {
                                delete cur[u.label]
                              } else {
                                cur[u.label] = prevEntry
                              }
                              return { ...prev, unitFaceDepths: Object.keys(cur).length > 0 ? cur : undefined }
                            })
                          }
                          return (
                            <div
                              key={`${u.label}_${uIdx}`}
                              style={{
                                display: 'grid',
                                gridTemplateColumns: u.faces >= 2 ? 'minmax(0, 1.3fr) 62px 62px 54px' : 'minmax(0, 1.3fr) 62px 1fr',
                                alignItems: 'center',
                                gap: 5,
                                fontSize: 11,
                              }}
                            >
                              <span className="font-mono" style={{ fontWeight: 700, color: ov ? '#1d4ed8' : '#334155', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }} title={u.label}>
                                {u.label}
                              </span>
                              <input
                                className="cad-input font-mono"
                                type="number"
                                min={150}
                                max={1500}
                                title={`${u.label} Face 1 depth (mm)`}
                                style={{ height: 24, padding: '2px 4px', textAlign: 'center', fontSize: 11 }}
                                value={valF1}
                                onChange={(e) => updateFace('f1', e.target.value)}
                              />
                              {u.faces >= 2 ? (
                                <>
                                  <input
                                    className="cad-input font-mono"
                                    type="number"
                                    min={150}
                                    max={1500}
                                    title={`${u.label} Face 2 depth (mm)`}
                                    style={{ height: 24, padding: '2px 4px', textAlign: 'center', fontSize: 11 }}
                                    value={valF2}
                                    onChange={(e) => updateFace('f2', e.target.value)}
                                  />
                                  <span className="font-mono" style={{ fontSize: 10, color: '#64748b', textAlign: 'right' }}>
                                    ={u.depth}
                                  </span>
                                </>
                              ) : (
                                <span className="font-mono" style={{ fontSize: 10, color: '#64748b' }}>
                                  1 Face ({u.depth} mm)
                                </span>
                              )}
                            </div>
                          )
                        })}
                      </div>
                    )}
                  </div>
                )
              })()}

              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(2, minmax(0, 1fr))', gap: 8, borderTop: '1px solid #e2e8f0', paddingTop: 8 }}>
                <label style={fieldLabelStyle}>
                  <span style={{ ...captionStyle, color: '#1d4ed8' }}>Aisle Position</span>
                  <select
                    className="cad-select"
                    value={activeSys.aisleGapMode || 'auto'}
                    onChange={(e) => updateActiveSys({ selectedRankIdx: 0, aisleGapMode: e.target.value as AisleGapMode })}
                  >
                    <option value="auto">Auto (Standard)</option>
                    <option value="before_last">Between Last 2 Units</option>
                    <option value="end">After End Unit (Outer End)</option>
                  </select>
                </label>
                <label style={fieldLabelStyle}>
                  <span style={{ ...captionStyle, color: '#1d4ed8' }}>Split Parts (DFFU)</span>
                  <input
                    className="cad-input font-mono"
                    type="number"
                    min={1}
                    max={8}
                    placeholder="1"
                    title="Split compactor into 2+ parts with fixed DFFU between and aisle space on BOTH sides"
                    value={activeSys.splitAtPillarAsDffu ? '2' : (activeSys.splitParts ?? '1')}
                    disabled={Boolean(activeSys.splitAtPillarAsDffu)}
                    onChange={(e) => updateActiveSys({ selectedRankIdx: 0, splitParts: e.target.value })}
                  />
                </label>
                <label style={fieldLabelStyle}>
                  <span style={{ ...captionStyle, color: '#1d4ed8' }}>Make Pillar as DFFU</span>
                  <div style={{ display: 'flex', alignItems: 'center', height: 28, gap: 5, fontSize: 11, fontWeight: 600, color: '#0f172a' }}>
                    <input
                      type="checkbox"
                      checked={Boolean(activeSys.splitAtPillarAsDffu)}
                      disabled={!(activeSys.pillars && activeSys.pillars.length > 0)}
                      onChange={(e) =>
                        updateActiveSys({
                          selectedRankIdx: 0,
                          autoUnits: true,
                          splitAtPillarAsDffu: e.target.checked,
                          usePostPillarSpace: e.target.checked ? false : activeSys.usePostPillarSpace,
                        })
                      }
                    />
                    <span>DFFU @ Pillar + 2 Aisles</span>
                  </div>
                </label>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Post-Pillar Space</span>
                  <div style={{ display: 'flex', alignItems: 'center', height: 28, gap: 5, fontSize: 11, fontWeight: 600, color: '#0f172a' }}>
                    <input
                      type="checkbox"
                      checked={Boolean(activeSys.usePostPillarSpace) && !activeSys.splitAtPillarAsDffu}
                      disabled={!(activeSys.pillars && activeSys.pillars.length > 0) || Boolean(activeSys.splitAtPillarAsDffu)}
                      onChange={(e) => updateActiveSys({ selectedRankIdx: 0, usePostPillarSpace: e.target.checked })}
                    />
                    <span>Fill After Pillar</span>
                  </div>
                </label>
              </div>

              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(2, minmax(0, 1fr))', gap: 8, borderTop: '1px solid #e2e8f0', paddingTop: 8 }}>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Tracks ({trackGaps.join(' / ') || 'Auto'})</span>
                  <input
                    className="cad-input font-mono"
                    type="number"
                    placeholder="2"
                    value={activeSys.trackCount}
                    onChange={(e) => updateActiveSys({ selectedRankIdx: 0, trackCount: e.target.value })}
                  />
                </label>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Side Offset (mm)</span>
                  <input
                    className="cad-input font-mono"
                    type="number"
                    placeholder="400"
                    value={activeSys.trackSideOffset}
                    onChange={(e) => updateActiveSys({ trackSideOffset: e.target.value })}
                  />
                </label>
              </div>
              <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 6, borderTop: '1px solid #e2e8f0', paddingTop: 8 }}>
                <span style={{ ...captionStyle, color: '#0f172a' }}>Plan Text Size (mm)</span>
                <div style={{ display: 'inline-flex', alignItems: 'center', gap: 4 }}>
                  <button
                    type="button"
                    className="btn ghost xs"
                    style={{ fontSize: 11, padding: '1px 7px' }}
                    onClick={() => {
                      const cur = Number(activeSys.planLabelSizeMm || 85) || 85
                      updateActiveSys({ planLabelSizeMm: String(Math.max(35, cur - 10)) })
                    }}
                  >
                    −
                  </button>
                  <input
                    className="cad-input font-mono"
                    type="number"
                    min={30}
                    max={260}
                    step={5}
                    placeholder="Auto"
                    style={{ width: 66, height: 26, textAlign: 'center', fontSize: 11.5 }}
                    value={activeSys.planLabelSizeMm ?? ''}
                    onChange={(e) => updateActiveSys({ planLabelSizeMm: e.target.value })}
                  />
                  <button
                    type="button"
                    className="btn ghost xs"
                    style={{ fontSize: 11, padding: '1px 7px' }}
                    onClick={() => {
                      const cur = Number(activeSys.planLabelSizeMm || 85) || 85
                      updateActiveSys({ planLabelSizeMm: String(Math.min(260, cur + 10)) })
                    }}
                  >
                    +
                  </button>
                  {(activeSys.planLabelSizeMm || (activeSys.unitTextSizes && Object.keys(activeSys.unitTextSizes).length > 0)) && (
                    <button
                      type="button"
                      className="btn ghost xs"
                      style={{ fontSize: 10, padding: '1px 6px' }}
                      onClick={() => updateActiveSys({ planLabelSizeMm: undefined, unitTextSizes: undefined })}
                      title="Reset Plan unit & aisle label sizes back to Auto"
                    >
                      Auto
                    </button>
                  )}
                </div>
              </div>
            </div>
            </>
            )}

            {inspectorTab === 'layers' && (
            <>
            {/* 5. Ranked Utilization Options */}
            <div className="cad-card" style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
              <div className="cad-card-hdr"><strong>LAYOUT VARIATIONS (MAX FILES RANKED)</strong></div>
              {rankedLayouts.slice(0, 5).map((opt, idx) => (
                <button
                  key={idx}
                  type="button"
                  onClick={() => updateActiveSys({ selectedRankIdx: idx })}
                  style={{
                    textAlign: 'left',
                    padding: '6px 8px',
                    borderRadius: 6,
                    cursor: isFinalLocked ? 'not-allowed' : 'pointer',
                    border: idx === activeSys.selectedRankIdx ? '1.5px solid #2563eb' : '1px solid #e2e8f0',
                    background: idx === activeSys.selectedRankIdx ? '#eff6ff' : '#f8fafc',
                  }}
                >
                  <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: 11.5, fontWeight: 700 }}>
                    <span>#{idx + 1} {opt.optionTitle}</span>
                    <span className="font-mono" style={{ color: opt.clashes.length > 0 ? '#dc2626' : '#16a34a' }}>
                      {opt.clashes.length > 0 ? 'CLASH' : `${opt.approxFiles} Files`}
                    </span>
                  </div>
                  <div className="font-mono" style={{ fontSize: 11, color: '#64748b', marginTop: 2 }}>
                    {opt.totalFaces} Faces × {opt.bayWidths.length}B = {opt.bodies} Body · Hdl {opt.handleDepthMm}+{opt.handleAfterMm} mm
                  </div>
                </button>
              ))}
            </div>
            </>
            )}
            </fieldset>

            {/* 6. CAD Layers */}
            {inspectorTab === 'layers' && (
            <div className="cad-card" style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
              <div className="cad-card-hdr">
                <strong>CAD LAYERS</strong>
                <button type="button" className="proj-title-btn" style={{ padding: 0, fontSize: 11 }} onClick={() => setHiddenLayers(new Set())}>
                  All On
                </button>
              </div>
              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 5 }}>
                {parsed.layers.map((layer) => {
                  const layerColorMap: Record<string, string> = {
                    WALLS: '#22c55e',
                    DOORS: '#22c55e',
                    COMPACTOR_UNITS: '#3b82f6',
                    DIMENSIONS: '#ef4444',
                    AISLE: '#d946ef',
                    ELEVATION: '#3b82f6',
                    ISOMETRIC: '#3b82f6',
                    TRACKS: '#06b6d4',
                    TITLE_BLOCK: '#0f172a',
                    TABLE: '#0f172a',
                  }
                  const dotCol = layerColorMap[layer] || '#64748b'
                  return (
                    <label key={layer} className="font-mono" style={{ display: 'flex', alignItems: 'center', gap: 5, fontSize: 11, padding: '4px 6px', border: '1px solid #e2e8f0', borderRadius: 6, cursor: 'pointer', background: hiddenLayers.has(layer) ? '#f8fafc' : '#fff', opacity: hiddenLayers.has(layer) ? 0.55 : 1 }}>
                      <input
                        type="checkbox"
                        checked={!hiddenLayers.has(layer)}
                        onChange={(e) =>
                          setHiddenLayers((prev) => {
                            const next = new Set(prev)
                            if (e.target.checked) next.delete(layer)
                            else next.add(layer)
                            return next
                          })
                        }
                      />
                      <span style={{ width: 8, height: 8, borderRadius: 99, background: dotCol, flexShrink: 0 }} />
                      <span style={{ overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{layer}</span>
                    </label>
                  )
                })}
              </div>
              <div style={{ marginTop: 8, paddingTop: 8, borderTop: '1px solid #e2e8f0', display: 'flex', flexDirection: 'column', gap: 5 }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: 11 }}>
                  <strong style={{ color: '#0f172a' }}>.DWG CONVERTER SERVER</strong>
                  <span className="font-mono" style={{ color: acadBridgeOnline ? '#059669' : '#64748b', fontWeight: 700 }}>
                    {acadBridgeOnline ? `● Connected (${acadActiveBase})` : '○ Offline'}
                  </span>
                </div>
                <div style={{ display: 'flex', gap: 5 }}>
                  <input
                    className="cad-input font-mono"
                    type="url"
                    placeholder="Optional HTTPS Cloud DWG URL (e.g. Synology / Docker)"
                    value={acadServerUrl}
                    onChange={(e) => {
                      const val = e.target.value
                      setAcadServerUrl(val)
                      try { localStorage.setItem('myriad_cad_dwg_server_url', val) } catch {}
                    }}
                  />
                  <button
                    type="button"
                    className="btn ghost xs"
                    onClick={() => void checkAcadBridge().then((u) => toast(u ? `Connected to ${u}` : 'Could not reach DWG server.', u ? 'ok' : 'err'))}
                  >
                    Test
                  </button>
                </div>
              </div>
            </div>
            )}
            {inspectorTab !== 'layers' && (
              <div style={{ fontSize: 11, color: '#64748b', textAlign: 'center', padding: '2px 0' }}>
                Switch tabs above for <strong>{inspectorTab === 'room' ? 'Bays, Units & Split Parts' : 'Room, Doors & Pillars'}</strong> or <strong>Options &amp; Layers</strong>.
              </div>
            )}
          </div>
        )}

        {/* Right CAD Viewport */}
        <div className="card" style={{ padding: 10, display: 'flex', flexDirection: 'column', gap: 8 }}>
          <div style={{ display: 'flex', flexWrap: 'wrap', justifyContent: 'space-between', alignItems: 'center', gap: 8 }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: 6, flexWrap: 'wrap' }}>
              <span style={{ fontSize: 12, color: '#64748b', fontWeight: 600 }}>View:</span>
              {(
                [
                  ['full', 'Full Sheet'],
                  ['plan', 'Plan'],
                  ['elev', 'Front Elev'],
                  ['iso', 'Isometric'],
                  ['table', 'Table & Specs'],
                ] as Array<[CamMode, string]>
              ).map(([mode, label]) => (
                <button
                  key={mode}
                  type="button"
                  className={activeCamMode === mode ? 'btn primary xs' : 'btn ghost xs'}
                  onClick={() => applyCameraPreset(mode)}
                >
                  {label}
                </button>
              ))}
              <button
                type="button"
                className={fullViewOnly ? 'btn primary xs' : 'btn ghost xs'}
                style={{ fontWeight: 700, borderColor: '#0284c7', color: fullViewOnly ? '#ffffff' : '#0369a1' }}
                onClick={() => {
                  const next = !fullViewOnly
                  userPannedZoomedRef.current = false
                  setFullViewOnly(next)
                }}
                title="Hide upper header & keep Form + Systems + Drawing (Shortcut: F)"
              >
                {fullViewOnly ? '✕ Exit Full View (F)' : '⛶ Full View (F)'}
              </button>
              {!isFinalLocked && (
                <button
                  type="button"
                  className={showDrawTools || sketchTool !== 'pan' ? 'btn primary xs' : 'btn ghost xs'}
                  style={{ fontWeight: 700, borderColor: '#0f766e', color: showDrawTools || sketchTool !== 'pan' ? '#ffffff' : '#0f766e' }}
                  onClick={() => {
                    setShowDrawTools((v) => {
                      if (v) {
                        sketchDraftStartRef.current = null
                        setTypedLenBuf('')
                        setSketchTool('pan')
                      }
                      return !v
                    })
                  }}
                  title="Mini AutoCAD Draw & Edit Tools (Line, Rect, Circle, Text, Dim, Move Door/Pillar)"
                >
                  ✎ {showDrawTools ? 'Hide Draw' : 'Draw Tools'}
                </button>
              )}
              {fullViewOnly && (
                <>
                  <button type="button" className="btn ghost xs" onClick={() => setControlsHidden((v) => !v)}>
                    {controlsHidden ? '⚙ Show Form' : '◀ Hide Form'}
                  </button>
                  <button type="button" className="btn ghost xs" onClick={() => setDarkCad((v) => !v)}>
                    {darkCad ? '☾ Dark' : '☀ White'}
                  </button>
                </>
              )}
              {!isFinalLocked && !fullViewOnly && (
                <>
                  <button
                    type="button"
                    className="btn ghost xs"
                    title="Rotate Plan drawing 90° clockwise"
                    onClick={() =>
                      updateActiveSys((prev) =>
                        rotateCadSystemState(prev, 90, {
                          orientation: chosen?.orientation,
                          aisleSide: chosen?.aisleSide,
                          handleSide: chosen?.handleSide,
                        }),
                      )
                    }
                  >
                    ↻ Rotate 90°
                  </button>
                  <button
                    type="button"
                    className="btn ghost xs"
                    title="Flip Plan 180° (switch facing Downwards <-> Upwards)"
                    onClick={() =>
                      updateActiveSys((prev) =>
                        rotateCadSystemState(prev, 180, {
                          orientation: chosen?.orientation,
                          aisleSide: chosen?.aisleSide,
                          handleSide: chosen?.handleSide,
                        }),
                      )
                    }
                  >
                    ⇅ Flip Up/Down
                  </button>
                  {hasRoom && (
                    <>
                      <button
                        type="button"
                        className={dragSelectZoneMode ? 'btn primary xs' : 'btn ghost xs'}
                        style={{
                          borderColor: '#0284c7',
                          color: dragSelectZoneMode ? '#ffffff' : '#0369a1',
                          fontWeight: 700,
                        }}
                        onClick={() => {
                          setDragSelectZoneMode((v) => !v)
                          applyCameraPreset('plan')
                        }}
                        title={`Drag a box directly inside the room for ${activeSys.systemName}`}
                      >
                        {dragSelectZoneMode ? `✕ Cancel Select (${activeSys.systemName})` : `⬚ Select Area (${activeSys.systemName})`}
                      </button>
                      <button
                        type="button"
                        className="btn ghost xs"
                        style={{ borderColor: '#f87171', color: '#b91c1c' }}
                        onClick={handleClearAllSystems}
                        title="Delete all systems while keeping Room, Doors & Pillars visible"
                      >
                        🗑 Empty Room
                      </button>
                    </>
                  )}
                </>
              )}
            </div>

            {chosen && (
              <div style={{ display: 'flex', alignItems: 'center', gap: 6, flexWrap: 'wrap', fontSize: 11.5 }}>
                {isMultiSystem && (
                  <span className="chip sm" style={{ background: '#1d4ed8', color: '#ffffff', fontWeight: 700 }}>
                    {activeSys.systemName}
                  </span>
                )}
                <span className="chip sm font-mono" style={{ background: '#eff6ff', color: '#1e40af', fontWeight: 700 }}>
                  {chosen.bayWidths.length}B ({chosen.systemSpan} mm)
                </span>
                <span className="chip sm font-mono" style={{ background: '#f0fdf4', color: '#166534', fontWeight: 700 }}>
                  {chosen.totalFaces}F · {chosen.bodies} Body · {chosen.approxFiles} Files
                </span>
                <span className="chip sm font-mono" style={{ background: '#f8fafc', color: '#334155', border: '1px solid #cbd5e1' }}>
                  H {chosen.heightMm} ({chosen.compartments}×{Math.round(chosen.compartmentPitchMm)})
                </span>
                  {(() => {
                    const errCount = chosen.validations.filter((v) => v.status === 'error').length
                    const warnCount = chosen.validations.filter((v) => v.status === 'warn').length
                    return (
                      <span
                        className="chip sm font-mono"
                        style={{
                          background: errCount > 0 ? '#fef2f2' : warnCount > 0 ? '#fffbeb' : '#f0fdf4',
                          color: errCount > 0 ? '#b91c1c' : warnCount > 0 ? '#b45309' : '#166534',
                          border: `1px solid ${errCount > 0 ? '#fecaca' : warnCount > 0 ? '#fde68a' : '#bbf7d0'}`,
                          fontWeight: 700,
                        }}
                      >
                        {errCount > 0
                          ? `✕ ${errCount} Error${errCount > 1 ? 's' : ''}`
                          : warnCount > 0
                            ? `⚠ ${warnCount} Warning${warnCount > 1 ? 's' : ''}`
                            : `✓ ${chosen.validations.length}/${chosen.validations.length} Valid`}
                      </span>
                    )
                  })()}
                  <span className="tiny muted">Scroll to Zoom · Drag to Pan</span>
              </div>
            )}
          </div>

          {topProductivityOptions.length > 0 && !isFinalLocked && !fullViewOnly && (
            <div style={{ display: 'flex', alignItems: 'center', gap: 6, flexWrap: 'wrap', paddingTop: 4, borderTop: '1px dashed #e2e8f0' }}>
              <span style={{ fontSize: 11, fontWeight: 700, color: '#0f172a' }}>Best Productivity:</span>
              {topProductivityOptions.map(({ tag, result: opt }, idx) => {
                const isActiveOpt =
                  chosen &&
                  chosen.orientation === opt.orientation &&
                  chosen.handleSide === opt.handleSide &&
                  chosen.bodies === opt.bodies &&
                  chosen.splitAtPillarAsDffu === opt.splitAtPillarAsDffu &&
                  chosen.usePostPillarSpace === opt.usePostPillarSpace
                const hdlTag =
                  opt.orientation === 'horizontal'
                    ? (opt.handleSide === 'end' ? 'Hdl-R' : 'Hdl-L')
                    : (opt.handleSide === 'end' ? 'Hdl-Top' : 'Hdl-Bot')
                return (
                  <button
                    key={idx}
                    type="button"
                    onClick={() => applyProductivityOption(opt)}
                    className={isActiveOpt ? 'btn primary xs' : 'btn ghost xs'}
                    style={{
                      fontSize: 11,
                      padding: '3px 8px',
                      borderColor: isActiveOpt ? '#1d4ed8' : '#cbd5e1',
                      fontWeight: isActiveOpt ? 700 : 600,
                    }}
                    title={`${opt.optionTitle} — ${opt.bayWidths.join('+')} mm (${opt.approxFiles} Files)`}
                  >
                    {idx === 0 ? '★ ' : ''}
                    {tag}: {opt.bodies} Body · {opt.bayWidths.length}B · {hdlTag} ({opt.approxFiles}F)
                  </button>
                )
              })}
            </div>
          )}

          {/* Real-World Engineering Validation Strip (every rule checked live) */}
          {chosen && !fullViewOnly && (
            <div
              style={{
                display: 'flex',
                flexDirection: 'column',
                gap: 6,
                padding: '7px 10px',
                borderRadius: 8,
                background: '#f8fafc',
                border: '1px solid #e2e8f0',
              }}
            >
              <div style={{ display: 'flex', flexWrap: 'wrap', gap: 5, alignItems: 'center' }}>
                {chosen.validations.map((v) => {
                  const bg = v.status === 'error' ? '#fef2f2' : v.status === 'warn' ? '#fffbeb' : '#f0fdf4'
                  const fg = v.status === 'error' ? '#991b1b' : v.status === 'warn' ? '#92400e' : '#166534'
                  const bd = v.status === 'error' ? '#fecaca' : v.status === 'warn' ? '#fde68a' : '#bbf7d0'
                  const icon = v.status === 'error' ? '✕' : v.status === 'warn' ? '⚠' : '✓'
                  return (
                    <span
                      key={v.key}
                      title={v.message}
                      style={{
                        display: 'inline-flex',
                        alignItems: 'center',
                        gap: 4,
                        fontSize: 10.5,
                        fontWeight: 700,
                        padding: '2px 7px',
                        borderRadius: 6,
                        background: bg,
                        color: fg,
                        border: `1px solid ${bd}`,
                      }}
                    >
                      <span>{icon}</span>
                      <span>{v.label}</span>
                    </span>
                  )
                })}
                {chosen.recommendedHandleSide && chosen.handleSide !== chosen.recommendedHandleSide && !isFinalLocked && (
                  <button
                    type="button"
                    className="btn primary xs"
                    style={{ marginLeft: 'auto', background: '#d97706', borderColor: '#d97706', fontSize: 10.5 }}
                    onClick={() => updateActiveSys({ handleSidePref: chosen.recommendedHandleSide!, selectedRankIdx: 0 })}
                  >
                    Fix: Move Handles to {chosen.orientation === 'horizontal' ? (chosen.recommendedHandleSide === 'start' ? 'Left' : 'Right') : (chosen.recommendedHandleSide === 'start' ? 'Bottom' : 'Top')}
                  </button>
                )}
                {hasRoom && !isFinalLocked && chosen.validations.some((v) => v.status === 'error') && (
                  <button
                    type="button"
                    className="btn primary xs"
                    style={{ marginLeft: chosen.recommendedHandleSide && chosen.handleSide !== chosen.recommendedHandleSide ? 6 : 'auto', background: '#2563eb', borderColor: '#2563eb', fontSize: 10.5 }}
                    onClick={() => applyBestMaxCapacityLayout(undefined, { lockDepths: true })}
                  >
                    ✨ Auto-Solve Best Fit (No Clash)
                  </button>
                )}
              </div>
              {chosen.validations.some((v) => v.status !== 'ok') && (
                <div style={{ display: 'flex', flexDirection: 'column', gap: 2 }}>
                  {chosen.validations
                    .filter((v) => v.status !== 'ok')
                    .map((v) => (
                      <div
                        key={v.key}
                        style={{
                          fontSize: 11,
                          fontWeight: 600,
                          color: v.status === 'error' ? '#b91c1c' : '#b45309',
                        }}
                      >
                        {v.status === 'error' ? '✕' : '⚠'} <strong>{v.label}:</strong> {v.message}
                      </div>
                    ))}
                </div>
              )}
            </div>
          )}

          {showDrawTools && !isFinalLocked && (
            <div
              style={{
                display: 'flex',
                flexDirection: 'column',
                gap: 6,
                padding: '6px 9px',
                borderRadius: 8,
                background: '#f8fafc',
                border: '1px solid #cbd5e1',
              }}
            >
              <div style={{ display: 'flex', flexWrap: 'wrap', alignItems: 'center', gap: 4 }}>
                {(
                  [
                    ['pan', '✋ Pan'],
                    ['select', '↖ Select / Edit (V)'],
                    ['line', '╱ Line (L)'],
                    ['rect', '▭ Rect (R)'],
                    ['circle', '◯ Circle (C)'],
                    ['text', 'T Text (T)'],
                    ['dim', '↔ Dim (D)'],
                    ...(hasRoom ? ([['move_dp', '✥ Move Door/Pillar']] as Array<[typeof sketchTool, string]>) : []),
                    ['move_views', '✥ Move Views'],
                  ] as Array<[typeof sketchTool, string]>
                ).map(([toolId, label]) => (
                  <button
                    key={toolId}
                    type="button"
                    className={sketchTool === toolId ? 'btn primary xs' : 'btn ghost xs'}
                    style={{ fontSize: 11, padding: '2px 7px', fontWeight: sketchTool === toolId ? 700 : 500 }}
                    onClick={() => {
                      sketchDraftStartRef.current = null
                      setTypedLenBuf('')
                      setPendingTextPrompt(null)
                      setDragSelectZoneMode(false)
                      setSketchTool(toolId)
                    }}
                  >
                    {label}
                  </button>
                ))}
                <span style={{ borderLeft: '1px solid #cbd5e1', height: 18, margin: '0 2px' }} />
                {(
                  [
                    [3, '#22c55e', 'Green (Walls)'],
                    [5, '#3b82f6', 'Blue (Units)'],
                    [1, '#ef4444', 'Red (Dims/Notes)'],
                    [4, '#06b6d4', 'Cyan (Tracks)'],
                    [6, '#d946ef', 'Magenta (Aisle)'],
                    [7, '#0f172a', 'Black/White'],
                  ] as Array<[number, string, string]>
                ).map(([aci, hex, title]) => (
                  <button
                    key={aci}
                    type="button"
                    title={title}
                    onClick={() => {
                      setSketchColor(aci)
                      if (selectedSketchId) {
                        commitSketchEntities(
                          (activeSys.sketchEntities || []).map((s) => (s.id === selectedSketchId ? { ...s, color: aci } : s)),
                        )
                      }
                    }}
                    style={{
                      width: 17,
                      height: 17,
                      borderRadius: 4,
                      background: hex,
                      border: sketchColor === aci ? '2px solid #0284c7' : '1px solid #94a3b8',
                      boxShadow: sketchColor === aci ? '0 0 0 1px #fff inset' : 'none',
                      cursor: 'pointer',
                      padding: 0,
                    }}
                  />
                ))}
                <button
                  type="button"
                  className={sketchDashed ? 'btn primary xs' : 'btn ghost xs'}
                  style={{ fontSize: 10.5, padding: '2px 6px' }}
                  onClick={() => {
                    const next = !sketchDashed
                    setSketchDashed(next)
                    if (selectedSketchId) {
                      commitSketchEntities(
                        (activeSys.sketchEntities || []).map((s) =>
                          s.id === selectedSketchId && s.kind !== 'text' && s.kind !== 'dim'
                            ? { ...s, dashed: next || undefined }
                            : s,
                        ),
                      )
                    }
                  }}
                  title="Toggle Dashed linetype for drawn lines/rects/circles"
                >
                  - - Dashed
                </button>
                <button
                  type="button"
                  className={orthoMode ? 'btn primary xs' : 'btn ghost xs'}
                  style={{ fontSize: 10.5, padding: '2px 6px' }}
                  onClick={() => setOrthoMode((v) => !v)}
                  title="Ortho 90° Straight Lines (F8)"
                >
                  ∟ Ortho
                </button>
                <button
                  type="button"
                  className={snapMode ? 'btn primary xs' : 'btn ghost xs'}
                  style={{ fontSize: 10.5, padding: '2px 6px' }}
                  onClick={() => setSnapMode((v) => !v)}
                  title="OSNAP Corner & Midpoint Snap (F3)"
                >
                  ⌖ Snap
                </button>
                <button
                  type="button"
                  className="btn ghost xs"
                  style={{ fontSize: 10.5, padding: '2px 6px' }}
                  disabled={sketchUndoRef.current.length === 0}
                  onClick={handleSketchUndo}
                  title="Undo sketch edit (Ctrl+Z)"
                >
                  ↶ Undo
                </button>
                <button
                  type="button"
                  className="btn ghost xs"
                  style={{ fontSize: 10.5, padding: '2px 6px' }}
                  disabled={sketchRedoRef.current.length === 0}
                  onClick={handleSketchRedo}
                  title="Redo sketch edit (Ctrl+Y)"
                >
                  ↷ Redo
                </button>
                <button
                  type="button"
                  className={Boolean(activeSys.dashedElevation) ? 'btn primary xs' : 'btn ghost xs'}
                  style={{ fontSize: 10.5, padding: '2px 6px' }}
                  onClick={() => {
                    const cur = Boolean(activeSys.dashedElevation)
                    updateActiveSys({ dashedElevation: !cur })
                  }}
                  title="Toggle Dashed Hidden Shelves & Door Seams in Front Elevation / Isometric"
                >
                  - - Dashed Elev
                </button>
                <button
                  type="button"
                  className={showTableSpecsModal ? 'btn primary xs' : 'btn ghost xs'}
                  style={{ fontSize: 10.5, padding: '2px 6px', fontWeight: 600 }}
                  onClick={() => {
                    setTableSpecsDraft({
                      ...(activeSys.tableOverrides || {}),
                      techSpecsText:
                        activeSys.tableOverrides?.techSpecsText ??
                        (chosen ? getDefaultTechSpecLines(chosen).join('\n') : ''),
                    })
                    setShowTableSpecsModal(true)
                  }}
                  title="Edit Schedule Table rows, Technical Specification, Important Note & Title Block"
                >
                  📋 Edit Table & Specs
                </button>
                {chosen && (
                  <button
                    type="button"
                    className={selectedCadPart?.kind === 'sheet_border' ? 'btn primary xs' : 'btn ghost xs'}
                    style={{ fontSize: 10.5, padding: '2px 6px', fontWeight: 600 }}
                    onClick={() => {
                      const { sheetBox } = getCadSheetLayoutCoords(chosen)
                      setSelectedSketchId(null)
                      setSelectedCadPart({
                        kind: 'sheet_border',
                        edge: 'se',
                        label: `Sheet Border (${Math.round(sheetBox.x2 - sheetBox.x1)} × ${Math.round(sheetBox.y2 - sheetBox.y1)} mm)`,
                        box: sheetBox,
                      })
                    }}
                    title="Resize outer sheet border or crop empty blank space"
                  >
                    ▭ Sheet Size
                  </button>
                )}
                {selectedSketchId && (
                  <button
                    type="button"
                    className="btn ghost xs"
                    style={{ fontSize: 10.5, padding: '2px 6px', borderColor: '#f87171', color: '#dc2626', fontWeight: 700 }}
                    onClick={handleDeleteSelectedSketch}
                    title="Delete selected sketch item (Del)"
                  >
                    🗑 Del
                  </button>
                )}
              </div>
              {selectedCadPart && (
                <div
                  style={{
                    display: 'flex',
                    flexWrap: 'wrap',
                    alignItems: 'center',
                    gap: 6,
                    padding: '5px 8px',
                    borderRadius: 6,
                    background: '#fffbeb',
                    border: '1px solid #f59e0b',
                    fontSize: 11,
                  }}
                >
                  <strong style={{ color: '#92400e' }}>✎ Editing {selectedCadPart.label}</strong>
                  {selectedCadPart.kind === 'track' && (
                    <>
                      <label style={{ display: 'inline-flex', alignItems: 'center', gap: 3 }}>
                        Bar W (mm):
                        <input
                          type="number"
                          className="cad-input font-mono"
                          style={{ width: 54, height: 22, padding: '1px 4px', fontSize: 11 }}
                          value={activeSys.trackBarWidthMm ?? '28'}
                          onChange={(e) => updateActiveSys({ trackBarWidthMm: e.target.value })}
                        />
                      </label>
                      {[25, 28, 40, 50].map((wMm) => (
                        <button
                          key={wMm}
                          type="button"
                          className={Number(activeSys.trackBarWidthMm || 28) === wMm ? 'btn primary xs' : 'btn ghost xs'}
                          style={{ fontSize: 10, padding: '1px 5px' }}
                          onClick={() => updateActiveSys({ trackBarWidthMm: String(wMm) })}
                        >
                          {wMm}
                        </button>
                      ))}
                      <label style={{ display: 'inline-flex', alignItems: 'center', gap: 3 }}>
                        Offset (mm):
                        <input
                          type="number"
                          className="cad-input font-mono"
                          style={{ width: 56, height: 22, padding: '1px 4px', fontSize: 11 }}
                          value={activeSys.trackSideOffset}
                          onChange={(e) => updateActiveSys({ trackSideOffset: e.target.value })}
                        />
                      </label>
                      <button
                        type="button"
                        className="btn ghost xs"
                        style={{ fontSize: 10, padding: '1px 5px' }}
                        onClick={() => updateActiveSys({ trackSideOffset: String(Math.max(50, (Number(activeSys.trackSideOffset) || 400) - 50)) })}
                      >
                        -50
                      </button>
                      <button
                        type="button"
                        className="btn ghost xs"
                        style={{ fontSize: 10, padding: '1px 5px' }}
                        onClick={() => updateActiveSys({ trackSideOffset: String((Number(activeSys.trackSideOffset) || 400) + 50) })}
                      >
                        +50
                      </button>
                      <label style={{ display: 'inline-flex', alignItems: 'center', gap: 3 }}>
                        End +/- (mm):
                        <input
                          type="number"
                          className="cad-input font-mono"
                          style={{ width: 62, height: 22, padding: '1px 4px', fontSize: 11 }}
                          title="Adjust the free end of the tracks in mm. Negative values shorten the rails while the system start stays fixed."
                          value={activeSys.trackLengthExtraMm ?? '0'}
                          onChange={(e) => updateActiveSys({ trackLengthExtraMm: e.target.value })}
                        />
                      </label>
                      <label style={{ display: 'inline-flex', alignItems: 'center', gap: 3 }}>
                        Qty:
                        <button
                          type="button"
                          className="btn ghost xs"
                          style={{ fontSize: 10, padding: '1px 5px' }}
                          onClick={() => updateActiveSys({ trackCount: String(Math.max(2, (Number(activeSys.trackCount) || 2) - 1)) })}
                        >
                          -
                        </button>
                        <span className="font-mono" style={{ fontWeight: 700 }}>{activeSys.trackCount}</span>
                        <button
                          type="button"
                          className="btn ghost xs"
                          style={{ fontSize: 10, padding: '1px 5px' }}
                          onClick={() => updateActiveSys({ trackCount: String(Math.min(10, (Number(activeSys.trackCount) || 2) + 1)) })}
                        >
                          +
                        </button>
                      </label>
                    </>
                  )}
                  {selectedCadPart.kind === 'bay' && chosen && (
                    <>
                      {[750, 915, 1170].map((bw) => (
                        <button
                          key={bw}
                          type="button"
                          className={chosen.bayWidths[selectedCadPart.bayIndex] === bw ? 'btn primary xs' : 'btn ghost xs'}
                          style={{ fontSize: 10.5, padding: '1px 6px' }}
                          onClick={() => {
                            const nextBays = [...(chosen.bayWidths.length ? chosen.bayWidths : [915])].map(String)
                            nextBays[selectedCadPart.bayIndex] = String(bw)
                            updateActiveSys({ autoBays: false, manualBayWidths: nextBays, selectedRankIdx: 0 })
                          }}
                        >
                          {bw}
                        </button>
                      ))}
                      <label style={{ display: 'inline-flex', alignItems: 'center', gap: 3 }}>
                        Width (mm):
                        <input
                          type="number"
                          className="cad-input font-mono"
                          style={{ width: 64, height: 22, padding: '1px 4px', fontSize: 11 }}
                          value={String(chosen.bayWidths[selectedCadPart.bayIndex] ?? 915)}
                          onChange={(e) => {
                            const nextBays = [...(chosen.bayWidths.length ? chosen.bayWidths : [915])].map(String)
                            nextBays[selectedCadPart.bayIndex] = e.target.value
                            updateActiveSys({ autoBays: false, manualBayWidths: nextBays, selectedRankIdx: 0 })
                          }}
                        />
                      </label>
                      <label style={{ display: 'inline-flex', alignItems: 'center', gap: 3 }}>
                        Bay Text (mm):
                        <button
                          type="button"
                          className="btn ghost xs"
                          style={{ fontSize: 10, padding: '1px 5px' }}
                          onClick={() => {
                            const cur = activeSys.unitTextSizes?.BAY ?? 92
                            updateActiveSys({ unitTextSizes: { ...(activeSys.unitTextSizes || {}), BAY: Math.max(30, cur - 10) } })
                          }}
                        >
                          −
                        </button>
                        <input
                          type="number"
                          min={30}
                          max={240}
                          step={5}
                          placeholder="92"
                          className="cad-input font-mono"
                          style={{ width: 52, height: 22, padding: '1px 4px', fontSize: 11, textAlign: 'center' }}
                          value={activeSys.unitTextSizes?.BAY !== undefined ? String(activeSys.unitTextSizes.BAY) : ''}
                          onChange={(e) => {
                            const n = Math.round(Number(e.target.value))
                            updateActiveSys((prev) => {
                              const next = { ...(prev.unitTextSizes || {}) }
                              if (!e.target.value.trim() || !Number.isFinite(n) || n < 30) delete next.BAY
                              else next.BAY = Math.min(260, n)
                              return { ...prev, unitTextSizes: Object.keys(next).length ? next : undefined }
                            })
                          }}
                        />
                        <button
                          type="button"
                          className="btn ghost xs"
                          style={{ fontSize: 10, padding: '1px 5px' }}
                          onClick={() => {
                            const cur = activeSys.unitTextSizes?.BAY ?? 92
                            updateActiveSys({ unitTextSizes: { ...(activeSys.unitTextSizes || {}), BAY: Math.min(260, cur + 10) } })
                          }}
                        >
                          +
                        </button>
                      </label>
                    </>
                  )}
                  {selectedCadPart.kind === 'unit' && chosen && (() => {
                    const pu = chosen.positionedUnits[selectedCadPart.unitIndex]
                    if (!pu) return null
                    const isDouble = pu.type === 'DFMU' || pu.type === 'DFMU-D' || pu.type === 'DFFU'
                    const curF1 = pu.unit.faceDepths?.[0] ?? Math.round(isDouble ? pu.depth / 2 : pu.depth)
                    const curF2 = pu.unit.faceDepths?.[1] ?? Math.round(pu.depth - curF1)
                    const renderedTxt = parsed.entities.find((e) => e.type === 'TEXT' && e.str === pu.label)
                    const curTxtH = activeSys.unitTextSizes?.[pu.label] ?? Math.round(renderedTxt?.h || 80)
                    return (
                      <>
                        <label style={{ display: 'inline-flex', alignItems: 'center', gap: 3 }}>
                          {isDouble ? 'F1 (mm):' : 'Depth (mm):'}
                          <input
                            type="number"
                            className="cad-input font-mono"
                            style={{ width: 58, height: 22, padding: '1px 4px', fontSize: 11 }}
                            value={String(curF1)}
                            onChange={(e) => {
                              const v = Math.max(150, Number(e.target.value) || curF1)
                              updateActiveSys((prev) => ({
                                ...prev,
                                unitFaceDepths: {
                                  ...(prev.unitFaceDepths || {}),
                                  [pu.label]: isDouble ? { ...(prev.unitFaceDepths?.[pu.label] || {}), f1: v, f2: curF2 } : { f1: v },
                                },
                              }))
                            }}
                          />
                        </label>
                        {isDouble && (
                          <label style={{ display: 'inline-flex', alignItems: 'center', gap: 3 }}>
                            F2 (mm):
                            <input
                              type="number"
                              className="cad-input font-mono"
                              style={{ width: 58, height: 22, padding: '1px 4px', fontSize: 11 }}
                              value={String(curF2)}
                              onChange={(e) => {
                                const v = Math.max(150, Number(e.target.value) || curF2)
                                updateActiveSys((prev) => ({
                                  ...prev,
                                  unitFaceDepths: {
                                    ...(prev.unitFaceDepths || {}),
                                    [pu.label]: { ...(prev.unitFaceDepths?.[pu.label] || {}), f1: curF1, f2: v },
                                  },
                                }))
                              }}
                            />
                          </label>
                        )}
                        <label style={{ display: 'inline-flex', alignItems: 'center', gap: 3 }}>
                          Text Size:
                          <button
                            type="button"
                            className="btn ghost xs"
                            style={{ fontSize: 10, padding: '1px 5px' }}
                            onClick={() =>
                              updateActiveSys({
                                unitTextSizes: {
                                  ...(activeSys.unitTextSizes || {}),
                                  [pu.label]: Math.max(30, curTxtH - 10),
                                },
                              })
                            }
                          >
                            −
                          </button>
                          <input
                            type="number"
                            min={30}
                            max={260}
                            step={5}
                            className="cad-input font-mono"
                            style={{ width: 52, height: 22, padding: '1px 4px', fontSize: 11, textAlign: 'center' }}
                            placeholder={String(curTxtH)}
                            value={activeSys.unitTextSizes?.[pu.label] !== undefined ? String(activeSys.unitTextSizes[pu.label]) : ''}
                            onChange={(e) => {
                              const n = Math.round(Number(e.target.value))
                              updateActiveSys((prev) => {
                                const next = { ...(prev.unitTextSizes || {}) }
                                if (!e.target.value.trim() || !Number.isFinite(n) || n < 30) delete next[pu.label]
                                else next[pu.label] = Math.min(260, n)
                                return { ...prev, unitTextSizes: Object.keys(next).length ? next : undefined }
                              })
                            }}
                          />
                          <button
                            type="button"
                            className="btn ghost xs"
                            style={{ fontSize: 10, padding: '1px 5px' }}
                            onClick={() =>
                              updateActiveSys({
                                unitTextSizes: {
                                  ...(activeSys.unitTextSizes || {}),
                                  [pu.label]: Math.min(260, curTxtH + 10),
                                },
                              })
                            }
                          >
                            +
                          </button>
                          <button
                            type="button"
                            className="btn ghost xs"
                            style={{ fontSize: 10, padding: '1px 5px' }}
                            title="Apply this text size to ALL units in this system"
                            onClick={() => updateActiveSys({ planLabelSizeMm: String(curTxtH), unitTextSizes: undefined })}
                          >
                            All
                          </button>
                          {activeSys.unitTextSizes?.[pu.label] !== undefined && (
                            <button
                              type="button"
                              className="btn ghost xs"
                              style={{ fontSize: 10, padding: '1px 5px' }}
                              onClick={() =>
                                updateActiveSys((prev) => {
                                  const next = { ...(prev.unitTextSizes || {}) }
                                  delete next[pu.label]
                                  return { ...prev, unitTextSizes: Object.keys(next).length ? next : undefined }
                                })
                              }
                            >
                              Auto
                            </button>
                          )}
                        </label>
                        <button
                          type="button"
                          className="btn ghost xs"
                          style={{ fontSize: 10, padding: '1px 5px' }}
                          onClick={() => updateActiveSys({ autoUnits: false, manualDfmuQty: String(Math.max(0, chosen.dfmuCount - 1)) })}
                        >
                          -1 DFMU
                        </button>
                        <button
                          type="button"
                          className="btn ghost xs"
                          style={{ fontSize: 10, padding: '1px 5px' }}
                          onClick={() => updateActiveSys({ autoUnits: false, manualDfmuQty: String(chosen.dfmuCount + 1) })}
                        >
                          +1 DFMU
                        </button>
                      </>
                    )
                  })()}
                  {selectedCadPart.kind === 'aisle' && (() => {
                    const renderedAisleTxt = parsed.entities.find((e) => e.type === 'TEXT' && (e.str || '').startsWith('AISLE SPACE'))
                    const curAisleTxtH = activeSys.unitTextSizes?.AISLE ?? Math.round(renderedAisleTxt?.h || 95)
                    return (
                    <>
                      <label style={{ display: 'inline-flex', alignItems: 'center', gap: 3 }}>
                        Walking Aisle (mm):
                        <input
                          type="number"
                          className="cad-input font-mono"
                          style={{ width: 64, height: 22, padding: '1px 4px', fontSize: 11 }}
                          value={activeSys.walkingMm}
                          onChange={(e) => updateActiveSys({ walkingMm: e.target.value })}
                        />
                      </label>
                      {[750, 900, 1050].map((w) => (
                        <button
                          key={w}
                          type="button"
                          className={Number(activeSys.walkingMm) === w ? 'btn primary xs' : 'btn ghost xs'}
                          style={{ fontSize: 10, padding: '1px 5px' }}
                          onClick={() => updateActiveSys({ walkingMm: String(w) })}
                        >
                          {w}
                        </button>
                      ))}
                      <label style={{ display: 'inline-flex', alignItems: 'center', gap: 3 }}>
                        Text Size:
                        <button
                          type="button"
                          className="btn ghost xs"
                          style={{ fontSize: 10, padding: '1px 5px' }}
                          onClick={() =>
                            updateActiveSys({
                              unitTextSizes: {
                                ...(activeSys.unitTextSizes || {}),
                                AISLE: Math.max(30, curAisleTxtH - 10),
                              },
                            })
                          }
                        >
                          −
                        </button>
                        <input
                          type="number"
                          min={30}
                          max={260}
                          step={5}
                          placeholder={String(curAisleTxtH)}
                          className="cad-input font-mono"
                          style={{ width: 52, height: 22, padding: '1px 4px', fontSize: 11, textAlign: 'center' }}
                          value={activeSys.unitTextSizes?.AISLE !== undefined ? String(activeSys.unitTextSizes.AISLE) : ''}
                          onChange={(e) => {
                            const n = Math.round(Number(e.target.value))
                            updateActiveSys((prev) => {
                              const next = { ...(prev.unitTextSizes || {}) }
                              if (!e.target.value.trim() || !Number.isFinite(n) || n < 30) delete next.AISLE
                              else next.AISLE = Math.min(260, n)
                              return { ...prev, unitTextSizes: Object.keys(next).length ? next : undefined }
                            })
                          }}
                        />
                        <button
                          type="button"
                          className="btn ghost xs"
                          style={{ fontSize: 10, padding: '1px 5px' }}
                          onClick={() =>
                            updateActiveSys({
                              unitTextSizes: {
                                ...(activeSys.unitTextSizes || {}),
                                AISLE: Math.min(260, curAisleTxtH + 10),
                              },
                            })
                          }
                        >
                          +
                        </button>
                      </label>
                    </>
                    )
                  })()}
                  {selectedCadPart.kind === 'elevation' && (
                    <>
                      <label style={{ display: 'inline-flex', alignItems: 'center', gap: 3 }}>
                        Sys H (mm):
                        <input
                          type="number"
                          className="cad-input font-mono"
                          style={{ width: 64, height: 22, padding: '1px 4px', fontSize: 11 }}
                          value={activeSys.systemHeightMm || String(chosen?.heightMm || 2200)}
                          onChange={(e) => updateActiveSys({ systemHeightMm: e.target.value })}
                        />
                      </label>
                      <label style={{ display: 'inline-flex', alignItems: 'center', gap: 3 }}>
                        Base+Track:
                        <input
                          type="number"
                          className="cad-input font-mono"
                          style={{ width: 54, height: 22, padding: '1px 4px', fontSize: 11 }}
                          value={activeSys.baseTrackMm}
                          onChange={(e) => updateActiveSys({ baseTrackMm: e.target.value })}
                        />
                      </label>
                      <label style={{ display: 'inline-flex', alignItems: 'center', gap: 3 }}>
                        Comp:
                        <input
                          type="text"
                          className="cad-input font-mono"
                          style={{ width: 46, height: 22, padding: '1px 4px', fontSize: 11 }}
                          value={activeSys.compartmentsPref}
                          onChange={(e) => updateActiveSys({ compartmentsPref: e.target.value })}
                        />
                      </label>
                      <button
                        type="button"
                        className="btn ghost xs"
                        style={{ fontSize: 10, padding: '1px 5px' }}
                        onClick={() => setSketchTool('move_views')}
                        title="Switch to Move Views tool to drag Plan, Front View, Isometric, Box File & Table/Specs on sheet"
                      >
                        ✥ Move View
                      </button>
                    </>
                  )}
                  {(selectedCadPart.kind === 'view_box' || selectedCadPart.kind === 'table_specs') && (() => {
                    const activeViewKey: CadViewKey =
                      selectedCadPart.kind === 'view_box' ? selectedCadPart.viewKey : 'table'
                    return (
                    <>
                      <label style={{ display: 'inline-flex', alignItems: 'center', gap: 3 }}>
                        X Shift (mm):
                        <input
                          type="number"
                          step={50}
                          className="cad-input font-mono"
                          style={{ width: 66, height: 22, padding: '1px 4px', fontSize: 11 }}
                          value={String(activeSys.viewOffsets?.[activeViewKey]?.dx ?? 0)}
                          onChange={(e) => {
                            const dx = Math.round(Number(e.target.value) || 0)
                            const curY = activeSys.viewOffsets?.[activeViewKey]?.dy ?? 0
                            updateActiveSys({
                              viewOffsets: { ...(activeSys.viewOffsets || {}), [activeViewKey]: { dx, dy: curY } },
                            })
                          }}
                        />
                      </label>
                      <label style={{ display: 'inline-flex', alignItems: 'center', gap: 3 }}>
                        Y Shift (mm):
                        <input
                          type="number"
                          step={50}
                          className="cad-input font-mono"
                          style={{ width: 66, height: 22, padding: '1px 4px', fontSize: 11 }}
                          value={String(activeSys.viewOffsets?.[activeViewKey]?.dy ?? 0)}
                          onChange={(e) => {
                            const dy = Math.round(Number(e.target.value) || 0)
                            const curX = activeSys.viewOffsets?.[activeViewKey]?.dx ?? 0
                            updateActiveSys({
                              viewOffsets: { ...(activeSys.viewOffsets || {}), [activeViewKey]: { dx: curX, dy } },
                            })
                          }}
                        />
                      </label>
                      <button
                        type="button"
                        className="btn ghost xs"
                        style={{ fontSize: 10.5, padding: '1px 6px' }}
                        onClick={() =>
                          updateActiveSys({
                            viewOffsets: { ...(activeSys.viewOffsets || {}), [activeViewKey]: { dx: 0, dy: 0 } },
                          })
                        }
                      >
                        ↺ Reset Pos
                      </button>
                      <button
                        type="button"
                        className="btn ghost xs"
                        style={{ fontSize: 10.5, padding: '1px 6px' }}
                        onClick={() => updateActiveSys({ viewOffsets: undefined })}
                      >
                        ↺ Reset All Views
                      </button>
                      {activeViewKey === 'table' && (
                        <button
                          type="button"
                          className="btn primary xs"
                          style={{ fontSize: 10.5, padding: '2px 8px' }}
                          onClick={() => {
                            setTableSpecsDraft({
                              ...(activeSys.tableOverrides || {}),
                              techSpecsText:
                                activeSys.tableOverrides?.techSpecsText ??
                                (chosen ? getDefaultTechSpecLines(chosen).join('\n') : ''),
                            })
                            setShowTableSpecsModal(true)
                          }}
                        >
                          📋 Open Table & Specs Editor
                        </button>
                      )}
                    </>
                    )
                  })()}
                  {selectedCadPart.kind === 'sheet_border' && chosen && (() => {
                    const { sheetBox, tightSheetBox } = getCadSheetLayoutCoords(chosen)
                    const curW = Math.round(sheetBox.x2 - sheetBox.x1)
                    const curH = Math.round(sheetBox.y2 - sheetBox.y1)
                    const setBorderRect = (next: CadSheetBorderRect) => {
                      const x1 = Math.round(next.x1)
                      const y1 = Math.round(next.y1)
                      const x2 = Math.max(x1 + 2500, Math.round(next.x2))
                      const y2 = Math.max(y1 + 2500, Math.round(next.y2))
                      updateActiveSys({ viewOffsets: { ...(activeSys.viewOffsets || {}), sheet: { x1, y1, x2, y2 } } })
                      setSelectedCadPart({
                        kind: 'sheet_border',
                        edge: 'se',
                        label: `Sheet Border (${x2 - x1} × ${y2 - y1} mm)`,
                        box: { x1, y1, x2, y2 },
                      })
                    }
                    return (
                      <>
                        <label style={{ display: 'inline-flex', alignItems: 'center', gap: 3 }}>
                          W (mm):
                          <input
                            type="number"
                            step={200}
                            className="cad-input font-mono"
                            style={{ width: 68, height: 22, padding: '1px 4px', fontSize: 11 }}
                            value={String(curW)}
                            onChange={(e) => {
                              const w = Math.max(2500, Math.round(Number(e.target.value) || curW))
                              setBorderRect({ ...sheetBox, x2: sheetBox.x1 + w })
                            }}
                          />
                        </label>
                        <label style={{ display: 'inline-flex', alignItems: 'center', gap: 3 }}>
                          H (mm):
                          <input
                            type="number"
                            step={200}
                            className="cad-input font-mono"
                            style={{ width: 68, height: 22, padding: '1px 4px', fontSize: 11 }}
                            value={String(curH)}
                            onChange={(e) => {
                              const h = Math.max(2500, Math.round(Number(e.target.value) || curH))
                              setBorderRect({ ...sheetBox, y2: sheetBox.y1 + h })
                            }}
                          />
                        </label>
                        <label style={{ display: 'inline-flex', alignItems: 'center', gap: 3 }}>
                          Bottom Y:
                          <input
                            type="number"
                            step={200}
                            className="cad-input font-mono"
                            style={{ width: 66, height: 22, padding: '1px 4px', fontSize: 11 }}
                            value={String(Math.round(sheetBox.y1))}
                            onChange={(e) => {
                              const ny1 = Math.round(Number(e.target.value) || 0)
                              setBorderRect({ ...sheetBox, y1: Math.min(sheetBox.y2 - 2500, ny1) })
                            }}
                          />
                        </label>
                        <button
                          type="button"
                          className="btn primary xs"
                          style={{ fontSize: 10.5, padding: '2px 7px' }}
                          onClick={() => setBorderRect(tightSheetBox)}
                          title="Shrink border tightly around all visible views (removes blank bottom/side space)"
                        >
                          ✂ Crop Empty Space
                        </button>
                        <button
                          type="button"
                          className="btn ghost xs"
                          style={{ fontSize: 10.5, padding: '2px 7px' }}
                          onClick={() => {
                            const tw = tightSheetBox.x2 - tightSheetBox.x1
                            const th = tightSheetBox.y2 - tightSheetBox.y1
                            const targetRatio = 420 / 297
                            let fw = tw
                            let fh = th
                            if (fw / Math.max(1, fh) < targetRatio) fw = Math.round(fh * targetRatio)
                            else fh = Math.round(fw / targetRatio)
                            const cx = (tightSheetBox.x1 + tightSheetBox.x2) * 0.5
                            const cy = (tightSheetBox.y1 + tightSheetBox.y2) * 0.5
                            setBorderRect({
                              x1: Math.round(cx - fw * 0.5),
                              y1: Math.round(cy - fh * 0.5),
                              x2: Math.round(cx + fw * 0.5),
                              y2: Math.round(cy + fh * 0.5),
                            })
                          }}
                          title="Match A3 Landscape 420×297 proportions around content"
                        >
                          ▭ Fit A3 Landscape
                        </button>
                        <button
                          type="button"
                          className="btn ghost xs"
                          style={{ fontSize: 10.5, padding: '2px 7px' }}
                          onClick={() => {
                            updateActiveSys({ viewOffsets: { ...(activeSys.viewOffsets || {}), sheet: undefined } })
                            setSelectedCadPart(null)
                          }}
                        >
                          ↺ Auto Border
                        </button>
                      </>
                    )
                  })()}
                  {selectedCadPart.kind === 'door' && activeSys.doors[selectedCadPart.doorIndex] && (() => {
                    const dr = activeSys.doors[selectedCadPart.doorIndex]
                    const dStart = parseNonNeg(dr.offset, 0)
                    const dW = parseNonNeg(dr.width, 900)
                    return (
                    <>
                      <label style={{ display: 'inline-flex', alignItems: 'center', gap: 3 }}>
                        Start:
                        <input
                          type="number"
                          className="cad-input font-mono"
                          style={{ width: 60, height: 22, padding: '1px 4px', fontSize: 11 }}
                          value={dr.offset}
                          onChange={(e) =>
                            updateActiveSys((prev) => ({
                              ...prev,
                              doors: prev.doors.map((d, di) => (di === selectedCadPart.doorIndex ? { ...d, offset: e.target.value } : d)),
                            }))
                          }
                        />
                      </label>
                      <label style={{ display: 'inline-flex', alignItems: 'center', gap: 3 }}>
                        End:
                        <input
                          type="number"
                          className="cad-input font-mono"
                          style={{ width: 60, height: 22, padding: '1px 4px', fontSize: 11 }}
                          value={String(dStart + dW)}
                          onChange={(e) => {
                            const endV = Math.max(dStart + 300, Math.round(Number(e.target.value) || 0))
                            updateActiveSys((prev) => ({
                              ...prev,
                              doors: prev.doors.map((d, di) => (di === selectedCadPart.doorIndex ? { ...d, width: String(endV - dStart) } : d)),
                            }))
                          }}
                        />
                      </label>
                      <label style={{ display: 'inline-flex', alignItems: 'center', gap: 3 }}>
                        Width:
                        <input
                          type="number"
                          className="cad-input font-mono"
                          style={{ width: 56, height: 22, padding: '1px 4px', fontSize: 11 }}
                          value={dr.width}
                          onChange={(e) =>
                            updateActiveSys((prev) => ({
                              ...prev,
                              doors: prev.doors.map((d, di) => (di === selectedCadPart.doorIndex ? { ...d, width: e.target.value } : d)),
                            }))
                          }
                        />
                      </label>
                      <button
                        type="button"
                        className="btn ghost xs"
                        style={{ fontSize: 10.5, padding: '1px 6px' }}
                        onClick={() =>
                          updateActiveSys((prev) => ({
                            ...prev,
                            doors: prev.doors.map((d, di) => {
                              if (di !== selectedCadPart.doorIndex) return d
                              const cur: 'start' | 'end' = d.hingeSide ?? (d.wall === 'right' ? 'end' : 'start')
                              return { ...d, hingeSide: cur === 'start' ? 'end' : 'start' }
                            }),
                          }))
                        }
                      >
                        ⇄ Flip Door Hinge
                      </button>
                      <span className="tiny muted">(or drag door on canvas)</span>
                    </>
                    )
                  })()}
                  {selectedCadPart.kind === 'pillar' && (activeSys.pillars || [])[selectedCadPart.pillarIndex] && (() => {
                    const pCur = (activeSys.pillars || [])[selectedCadPart.pillarIndex]
                    const pX = parseNonNeg(pCur.x, 0)
                    const pY = parseNonNeg(pCur.y, 0)
                    const pW = parseNonNeg(pCur.w, 300)
                    const pH = parseNonNeg(pCur.h, 300)
                    return (
                    <>
                      <label style={{ display: 'inline-flex', alignItems: 'center', gap: 2 }}>
                        Start X:
                        <input type="number" className="cad-input font-mono" style={{ width: 54, height: 22, padding: '1px 4px', fontSize: 11 }} value={pCur.x} onChange={(e) => updateActiveSys((prev) => ({ ...prev, pillars: (prev.pillars || []).map((p, pi) => (pi === selectedCadPart.pillarIndex ? { ...p, x: e.target.value } : p)) }))} />
                      </label>
                      <label style={{ display: 'inline-flex', alignItems: 'center', gap: 2 }}>
                        End X:
                        <input type="number" className="cad-input font-mono" style={{ width: 54, height: 22, padding: '1px 4px', fontSize: 11 }} value={String(pX + pW)} onChange={(e) => { const endV = Math.max(pX + 50, Math.round(Number(e.target.value) || 0)); updateActiveSys((prev) => ({ ...prev, pillars: (prev.pillars || []).map((p, pi) => (pi === selectedCadPart.pillarIndex ? { ...p, w: String(endV - pX) } : p)) })) }} />
                      </label>
                      <label style={{ display: 'inline-flex', alignItems: 'center', gap: 2 }}>
                        Start Y:
                        <input type="number" className="cad-input font-mono" style={{ width: 54, height: 22, padding: '1px 4px', fontSize: 11 }} value={pCur.y} onChange={(e) => updateActiveSys((prev) => ({ ...prev, pillars: (prev.pillars || []).map((p, pi) => (pi === selectedCadPart.pillarIndex ? { ...p, y: e.target.value } : p)) }))} />
                      </label>
                      <label style={{ display: 'inline-flex', alignItems: 'center', gap: 2 }}>
                        End Y:
                        <input type="number" className="cad-input font-mono" style={{ width: 54, height: 22, padding: '1px 4px', fontSize: 11 }} value={String(pY + pH)} onChange={(e) => { const endV = Math.max(pY + 50, Math.round(Number(e.target.value) || 0)); updateActiveSys((prev) => ({ ...prev, pillars: (prev.pillars || []).map((p, pi) => (pi === selectedCadPart.pillarIndex ? { ...p, h: String(endV - pY) } : p)) })) }} />
                      </label>
                      <span className="tiny muted">({pW}×{pH} · drag on canvas)</span>
                    </>
                    )
                  })()}
                  <button
                    type="button"
                    className="btn ghost xs"
                    style={{ marginLeft: 'auto', fontSize: 10.5, padding: '1px 6px' }}
                    onClick={() => setSelectedCadPart(null)}
                  >
                    Done
                  </button>
                </div>
              )}
              <div style={{ display: 'flex', flexWrap: 'wrap', alignItems: 'center', gap: 5, fontSize: 11 }}>
                <span className="tiny muted">
                  {sketchTool === 'line'
                    ? 'Click 2 points (or click start + type mm e.g. 1500 + Enter). Right-click/Esc cancels.'
                    : sketchTool === 'rect'
                      ? 'Click 2 opposite corners to draw wall/table/column box.'
                      : sketchTool === 'circle'
                        ? 'Click center, then radius point (or type radius mm + Enter).'
                        : sketchTool === 'text'
                          ? 'Click anywhere on sheet -> type text -> Enter.'
                          : sketchTool === 'dim'
                            ? 'Click 2 corners to place an AutoCAD mm dimension.'
                            : sketchTool === 'select'
                              ? 'Click ANY Track, Bay, Unit, Aisle, Door, Pillar, Elevation OR drawn sketch to edit its size in mm.'
                              : sketchTool === 'move_dp'
                                ? 'Drag any green Door along its wall or amber Pillar directly inside the room.'
                                : sketchTool === 'move_views'
                                  ? 'Drag PLAN, FRONT VIEW, FRONT ISOMETRIC, BOX FILE, or TABLE & SPECS directly on the sheet to reposition.'
                                  : 'Scroll to Zoom in/out · Drag to Pan · Pick a tool above to draw.'}
                </span>
                <div style={{ marginLeft: 'auto', display: 'flex', alignItems: 'center', gap: 4 }}>
                  <input
                    className="cad-input"
                    style={{ width: 170, fontSize: 11, padding: '2px 6px', height: 24 }}
                    placeholder="+ Sheet Note (Floor/Stamp)"
                    value={extraNoteDraft}
                    onChange={(e) => setExtraNoteDraft(e.target.value)}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter' && extraNoteDraft.trim()) {
                        updateActiveSys({ extraNotes: [...(activeSys.extraNotes || []), extraNoteDraft.trim()] })
                        setExtraNoteDraft('')
                      }
                    }}
                  />
                  <button
                    type="button"
                    className="btn ghost xs"
                    style={{ fontSize: 10.5, padding: '2px 6px' }}
                    onClick={() => {
                      if (!extraNoteDraft.trim()) return
                      updateActiveSys({ extraNotes: [...(activeSys.extraNotes || []), extraNoteDraft.trim()] })
                      setExtraNoteDraft('')
                    }}
                  >
                    + Add Note
                  </button>
                </div>
              </div>
              {(activeSys.extraNotes || []).length > 0 && (
                <div style={{ display: 'flex', flexWrap: 'wrap', gap: 4 }}>
                  {(activeSys.extraNotes || []).map((note, idx) => (
                    <span
                      key={idx}
                      className="chip sm"
                      style={{ background: '#fff', border: '1px solid #cbd5e1', fontSize: 10.5, gap: 4 }}
                    >
                      📝 {note}
                      <button
                        type="button"
                        style={{ border: 'none', background: 'none', cursor: 'pointer', color: '#dc2626', fontWeight: 700, padding: 0 }}
                        onClick={() =>
                          updateActiveSys({ extraNotes: (activeSys.extraNotes || []).filter((_, i) => i !== idx) })
                        }
                      >
                        ✕
                      </button>
                    </span>
                  ))}
                </div>
              )}
            </div>
          )}

          <div
            style={{
              position: 'relative',
              height: fullViewOnly ? 'calc(100vh - 120px)' : 'calc(100vh - 205px)',
              minHeight: 560,
              width: '100%',
              borderRadius: 10,
              overflow: 'hidden',
              overscrollBehavior: 'contain',
              border: `1px solid ${darkCad ? '#1e293b' : '#cbd5e1'}`,
              boxShadow: 'inset 0 0 0 1px rgba(255,255,255,0.04)',
            }}
          >
            {pendingTextPrompt && (
              <div
                style={{
                  position: 'absolute',
                  left: Math.max(8, Math.min(pendingTextPrompt.sx, 420)),
                  top: Math.max(8, pendingTextPrompt.sy - 18),
                  zIndex: 20,
                  display: 'flex',
                  gap: 4,
                  background: '#0f172a',
                  padding: 4,
                  borderRadius: 6,
                  border: '1px solid #38bdf8',
                }}
              >
                <input
                  autoFocus
                  className="cad-input"
                  style={{ width: 190, fontSize: 12, padding: '3px 7px', background: '#fff', color: '#0f172a' }}
                  placeholder="Type label & press Enter"
                  value={pendingTextPrompt.value}
                  onChange={(e) => setPendingTextPrompt((p) => (p ? { ...p, value: e.target.value } : null))}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') {
                      e.preventDefault()
                      commitPendingTextPrompt()
                    } else if (e.key === 'Escape') {
                      e.preventDefault()
                      setPendingTextPrompt(null)
                    }
                  }}
                />
                <button type="button" className="btn primary xs" onClick={commitPendingTextPrompt}>
                  Add
                </button>
                <button type="button" className="btn ghost xs" style={{ color: '#cbd5e1' }} onClick={() => setPendingTextPrompt(null)}>
                  ✕
                </button>
              </div>
            )}
            <canvas
              ref={canvasRef}
              style={{
                width: '100%',
                height: '100%',
                display: 'block',
                touchAction: 'none',
                cursor:
                  dragSelectZoneMode || sketchTool === 'line' || sketchTool === 'rect' || sketchTool === 'circle' || sketchTool === 'dim' || sketchTool === 'text'
                    ? 'crosshair'
                    : sketchTool === 'select' || sketchTool === 'move_dp' || sketchTool === 'move_views'
                      ? 'move'
                      : 'grab',
              }}
              onContextMenu={(e) => {
                if (sketchDraftStartRef.current || pendingTextPrompt) {
                  e.preventDefault()
                  sketchDraftStartRef.current = null
                  setTypedLenBuf('')
                  setPendingTextPrompt(null)
                  drawCanvas()
                }
              }}
              onMouseDown={(e) => {
                clickCheckRef.current = { x: e.clientX, y: e.clientY }
                if (e.button === 1 || e.button === 2) {
                  dragRef.current = { active: true, lastX: e.clientX, lastY: e.clientY }
                  return
                }
                if (dragSelectZoneMode && chosen && chosen.hasRoom && !isFinalLocked && canvasRef.current) {
                  const rect = canvasRef.current.getBoundingClientRect()
                  const mx = e.clientX - rect.left
                  const my = e.clientY - rect.top
                  const cam = camRef.current
                  const { rx1, ry1 } = getDxfRoomOrigin(chosen.roomWidthX, chosen.roomLengthY, activeSys.viewOffsets)
                  const roomXmm = Math.round(((mx - cam.ox) / cam.scale - rx1) / 10) * 10
                  const roomYmm = Math.round(((cam.oy - my) / cam.scale - ry1) / 10) * 10
                  zoneMarqueeRef.current = { active: true, x1: roomXmm, y1: roomYmm, x2: roomXmm, y2: roomYmm }
                  drawCanvas()
                  return
                }
                if (!isFinalLocked && sketchTool === 'move_dp' && chosen && chosen.hasRoom && canvasRef.current) {
                  const pt = screenToDxf(e.clientX, e.clientY, false)
                  const { rx1, ry1 } = getDxfRoomOrigin(chosen.roomWidthX, chosen.roomLengthY, activeSys.viewOffsets)
                  const rx = pt.rawX - rx1
                  const ry = pt.rawY - ry1
                  const pilIdx = (chosen.pillars || []).findIndex(
                    (p) => rx >= p.x - 140 && rx <= p.x + p.w + 140 && ry >= p.y - 140 && ry <= p.y + p.h + 140,
                  )
                  if (pilIdx >= 0) {
                    const p = (activeSys.pillars || [])[pilIdx]
                    if (p) {
                      dragDpRef.current = {
                        active: true,
                        kind: 'pillar',
                        index: pilIdx,
                        startDxfX: pt.rawX,
                        startDxfY: pt.rawY,
                        origX: Number(p.x) || 0,
                        origY: Number(p.y) || 0,
                        origOffset: 0,
                      }
                      return
                    }
                  }
                  const doorIdx = (chosen.doors || []).findIndex((d) => {
                    const z = getDoorSwingZone(d, chosen.roomWidthX, chosen.roomLengthY)
                    return rx >= z.x1 - 150 && rx <= z.x2 + 150 && ry >= z.y1 - 150 && ry <= z.y2 + 150
                  })
                  if (doorIdx >= 0) {
                    const d = activeSys.doors[doorIdx]
                    if (d) {
                      dragDpRef.current = {
                        active: true,
                        kind: 'door',
                        index: doorIdx,
                        startDxfX: pt.rawX,
                        startDxfY: pt.rawY,
                        origX: 0,
                        origY: 0,
                        origOffset: Number(d.offset) || 0,
                      }
                      return
                    }
                  }
                }
                if (!isFinalLocked && sketchTool === 'move_views' && chosen && canvasRef.current) {
                  const pt = screenToDxf(e.clientX, e.clientY, false)
                  const tolBorder = Math.max(250, 14 / Math.max(0.001, camRef.current.scale))
                  const bEdge = hitTestCadSheetBorderEdge(chosen, pt.rawX, pt.rawY, tolBorder)
                  if (bEdge) {
                    setSelectedCadPart({
                      kind: 'sheet_border',
                      edge: bEdge.edge,
                      label: `Sheet Border (${Math.round(bEdge.box.x2 - bEdge.box.x1)} × ${Math.round(bEdge.box.y2 - bEdge.box.y1)} mm)`,
                      box: bEdge.box,
                    })
                    dragSheetRef.current = {
                      active: true,
                      edge: bEdge.edge,
                      startDxfX: pt.rawX,
                      startDxfY: pt.rawY,
                      origBox: bEdge.box,
                    }
                    return
                  }
                  const vh = hitTestCadViewBox(chosen, pt.rawX, pt.rawY)
                  if (vh) {
                    const curOff = activeSys.viewOffsets?.[vh.viewKey] || { dx: 0, dy: 0 }
                    setSelectedCadPart({ kind: 'view_box', viewKey: vh.viewKey, label: vh.label, box: vh.box })
                    dragViewRef.current = {
                      active: true,
                      viewKey: vh.viewKey,
                      startDxfX: pt.rawX,
                      startDxfY: pt.rawY,
                      origDx: curOff.dx || 0,
                      origDy: curOff.dy || 0,
                    }
                    return
                  }
                }
                if (!isFinalLocked && sketchTool === 'select' && canvasRef.current) {
                  const pt = screenToDxf(e.clientX, e.clientY, false)
                  const tol = Math.max(40, 12 / Math.max(0.001, camRef.current.scale))
                  const list = activeSys.sketchEntities || []
                  const hit = [...list].reverse().find((s) => hitTestSketchEntity(s, pt.rawX, pt.rawY, tol))
                  if (hit) {
                    setSelectedCadPart(null)
                    setSelectedSketchId(hit.id)
                    dragSketchRef.current = {
                      active: true,
                      id: hit.id,
                      lastX: pt.rawX,
                      lastY: pt.rawY,
                      startSnapshot: list,
                      moved: false,
                    }
                    return
                  }
                  const cadHit = hitTestCadPart(chosen, pt.rawX, pt.rawY, tol)
                  if (cadHit) {
                    setSelectedSketchId(null)
                    setSelectedCadPart(cadHit)
                    if (cadHit.kind === 'view_box') {
                      const curOff = activeSys.viewOffsets?.[cadHit.viewKey] || { dx: 0, dy: 0 }
                      dragViewRef.current = {
                        active: true,
                        viewKey: cadHit.viewKey,
                        startDxfX: pt.rawX,
                        startDxfY: pt.rawY,
                        origDx: curOff.dx || 0,
                        origDy: curOff.dy || 0,
                      }
                    } else if (cadHit.kind === 'elevation') {
                      const curOff = activeSys.viewOffsets?.elev || { dx: 0, dy: 0 }
                      dragViewRef.current = {
                        active: true,
                        viewKey: 'elev',
                        startDxfX: pt.rawX,
                        startDxfY: pt.rawY,
                        origDx: curOff.dx || 0,
                        origDy: curOff.dy || 0,
                      }
                    } else if (cadHit.kind === 'sheet_border') {
                      dragSheetRef.current = {
                        active: true,
                        edge: cadHit.edge,
                        startDxfX: pt.rawX,
                        startDxfY: pt.rawY,
                        origBox: cadHit.box,
                      }
                    } else if (cadHit.kind === 'table_specs') {
                      const curOff = activeSys.viewOffsets?.table || { dx: 0, dy: 0 }
                      dragViewRef.current = {
                        active: true,
                        viewKey: 'table',
                        startDxfX: pt.rawX,
                        startDxfY: pt.rawY,
                        origDx: curOff.dx || 0,
                        origDy: curOff.dy || 0,
                        openTableModalOnClick: true,
                        moved: false,
                      }
                    } else if (cadHit.kind === 'pillar' && (activeSys.pillars || [])[cadHit.pillarIndex]) {
                      const p = (activeSys.pillars || [])[cadHit.pillarIndex]
                      dragDpRef.current = {
                        active: true,
                        kind: 'pillar',
                        index: cadHit.pillarIndex,
                        startDxfX: pt.rawX,
                        startDxfY: pt.rawY,
                        origX: Number(p.x) || 0,
                        origY: Number(p.y) || 0,
                        origOffset: 0,
                      }
                    } else if (cadHit.kind === 'door' && activeSys.doors[cadHit.doorIndex]) {
                      const d = activeSys.doors[cadHit.doorIndex]
                      dragDpRef.current = {
                        active: true,
                        kind: 'door',
                        index: cadHit.doorIndex,
                        startDxfX: pt.rawX,
                        startDxfY: pt.rawY,
                        origX: 0,
                        origY: 0,
                        origOffset: Number(d.offset) || 0,
                      }
                    }
                    return
                  }
                  setSelectedSketchId(null)
                  setSelectedCadPart(null)
                }
                if (!isFinalLocked && sketchTool === 'text' && canvasRef.current) {
                  const rect = canvasRef.current.getBoundingClientRect()
                  const pt = screenToDxf(e.clientX, e.clientY, true)
                  setPendingTextPrompt({
                    x: Math.round(pt.x),
                    y: Math.round(pt.y),
                    sx: e.clientX - rect.left,
                    sy: e.clientY - rect.top,
                    value: '',
                  })
                  return
                }
                if (!isFinalLocked && (sketchTool === 'line' || sketchTool === 'rect' || sketchTool === 'circle' || sketchTool === 'dim')) {
                  const pt = screenToDxf(e.clientX, e.clientY, true)
                  hoverDxfRef.current = pt
                  if (!sketchDraftStartRef.current) {
                    sketchDraftStartRef.current = { x: pt.x, y: pt.y }
                    setTypedLenBuf('')
                    drawCanvas()
                  } else {
                    const p1 = sketchDraftStartRef.current
                    commitTwoPointSketch(sketchTool, p1, pt)
                    sketchDraftStartRef.current = null
                    setTypedLenBuf('')
                    drawCanvas()
                  }
                  return
                }
                dragRef.current = { active: true, lastX: e.clientX, lastY: e.clientY }
              }}
              onMouseUp={(e) => {
                dragRef.current.active = false
                dragDpRef.current = null
                dragSheetRef.current = null
                const finishedViewDrag = dragViewRef.current
                dragViewRef.current = null
                if (finishedViewDrag?.openTableModalOnClick && !finishedViewDrag.moved) {
                  setTableSpecsDraft({
                    ...(activeSys.tableOverrides || {}),
                    techSpecsText:
                      activeSys.tableOverrides?.techSpecsText ??
                      (chosen ? getDefaultTechSpecLines(chosen).join('\n') : ''),
                  })
                  setShowTableSpecsModal(true)
                }
                if (dragSketchRef.current) {
                  if (dragSketchRef.current.moved) {
                    sketchUndoRef.current = [...sketchUndoRef.current.slice(-39), dragSketchRef.current.startSnapshot]
                    sketchRedoRef.current = []
                    setSketchHistoryTick((t) => t + 1)
                  }
                  dragSketchRef.current = null
                }
                if (zoneMarqueeRef.current?.active && chosen && chosen.hasRoom) {
                  const m = zoneMarqueeRef.current
                  zoneMarqueeRef.current = null
                  const zx1 = Math.max(0, Math.min(chosen.roomWidthX, Math.round(Math.min(m.x1, m.x2))))
                  const zy1 = Math.max(0, Math.min(chosen.roomLengthY, Math.round(Math.min(m.y1, m.y2))))
                  const zx2 = Math.max(0, Math.min(chosen.roomWidthX, Math.round(Math.max(m.x1, m.x2))))
                  const zy2 = Math.max(0, Math.min(chosen.roomLengthY, Math.round(Math.max(m.y1, m.y2))))
                  const zw = zx2 - zx1
                  const zh = zy2 - zy1
                  setDragSelectZoneMode(false)
                  if (zw >= 800 && zh >= 800) {
                    const rawZr: RoomZoneRect = { x: zx1, y: zy1, w: zw, h: zh }
                    const otherPeerBoxes: PillarSpec[] = sameRoomMode
                      ? allSystemLayouts
                          .filter((_, oIdx) => oIdx !== safeSysIdx && !allSystemLayouts[oIdx]?.sys.zoneUnplaced)
                          .map((b): PillarSpec | null => {
                            const us = b.chosen?.positionedUnits || []
                            if (us.length > 0) {
                              const ux1 = Math.min(...us.map((u) => u.x1))
                              const uy1 = Math.min(...us.map((u) => u.y1))
                              return {
                                x: ux1,
                                y: uy1,
                                w: Math.max(...us.map((u) => u.x2)) - ux1,
                                h: Math.max(...us.map((u) => u.y2)) - uy1,
                                label: b.sys.systemName,
                              }
                            }
                            if (b.sys.zoneRect && b.sys.zoneRect.w > 0 && b.sys.zoneRect.h > 0) {
                              return { ...b.sys.zoneRect, label: b.sys.systemName }
                            }
                            return null
                          })
                          .filter((z): z is PillarSpec => Boolean(z))
                      : []

                    const rawParams = buildParamsForSystem(activeSys, clientName, dwgNo, drawingName)
                    const placed = placeCompactorInDraggedArea(
                      rawZr,
                      { ...rawParams, otherSystemBoxes: otherPeerBoxes },
                      { lockDepths: true },
                    )
                    if (!placed.ok || !placed.best || !placed.zoneRect) {
                      drawCanvas()
                      toast(placed.reason || 'Cannot create a realistic compactor system in that area.', 'err')
                      return
                    }
                    const best = placed.best
                    const finalZr = placed.zoneRect
                    const bestDfmuDepth = best.units.find((u) => u.type.startsWith('DFMU'))?.depth
                    updateActiveSys((prev) => ({
                      ...prev,
                      zoneUnplaced: false,
                      zoneRect: finalZr,
                      autoBays: false,
                      manualBayWidths: best.bayWidths.map(String),
                      autoUnits: false,
                      manualDfmuQty: String(best.dfmuCount),
                      dfmuDepth: String(bestDfmuDepth || prev.dfmuDepth || '610'),
                      orientationPref: best.orientation,
                      aisleSidePref: best.aisleSide,
                      aisleGapMode: prev.aisleGapMode || best.aisleGapMode,
                      splitParts: String(best.splitParts || 1),
                      splitAtPillarAsDffu: best.splitAtPillarAsDffu,
                      usePostPillarSpace: best.usePostPillarSpace,
                      handleSidePref: best.handleSide,
                      endUnitPref: best.endTypeMode,
                      selectedRankIdx: 0,
                    }))
                    toast(
                      placed.adjusted
                        ? `Adjusted clear of Door/Pillar/System: placed ${activeSys.systemName} (${best.bodies} Body, ${best.bayWidths.join('+')} mm) in ${finalZr.w}×${finalZr.h} mm.`
                        : `Placed realistic ${activeSys.systemName} (${best.bodies} Body, ${best.bayWidths.join('+')} mm) in ${finalZr.w}×${finalZr.h} mm.`,
                    )
                  } else {
                    drawCanvas()
                    toast('Dragged area too small — drag a realistic area inside the room.', 'err')
                  }
                  return
                }

                // Direct canvas click: in Same Room mode, clicking inside any System's zone selects that System for editing
                if (sameRoomMode && isMultiSystem && clickCheckRef.current && chosen && chosen.hasRoom && canvasRef.current) {
                  const dist = Math.hypot(e.clientX - clickCheckRef.current.x, e.clientY - clickCheckRef.current.y)
                  if (dist < 5) {
                    const rect = canvasRef.current.getBoundingClientRect()
                    const mx = e.clientX - rect.left
                    const my = e.clientY - rect.top
                    const cam = camRef.current
                    const { rx1, ry1 } = getDxfRoomOrigin(chosen.roomWidthX, chosen.roomLengthY, activeSys.viewOffsets)
                    const rx = (mx - cam.ox) / cam.scale - rx1
                    const ry = (cam.oy - my) / cam.scale - ry1
                    const hitIdx = allSystemLayouts.findIndex((b) => {
                      const uList = b.chosen?.positionedUnits || []
                      const inUnits = uList.some((u) => rx >= u.x1 && rx <= u.x2 && ry >= u.y1 && ry <= u.y2)
                      if (inUnits) return true
                      const z = b.sys.zoneRect
                      return Boolean(z && rx >= z.x && rx <= z.x + z.w && ry >= z.y && ry <= z.y + z.h)
                    })
                    if (hitIdx >= 0 && hitIdx !== safeSysIdx) {
                      setActiveSysIdx(hitIdx)
                    }
                  }
                }
                clickCheckRef.current = null
              }}
              onMouseLeave={() => {
                dragRef.current.active = false
                dragDpRef.current = null
                dragViewRef.current = null
                dragSheetRef.current = null
                dragSketchRef.current = null
                hoverDxfRef.current = null
                if (zoneMarqueeRef.current?.active) {
                  zoneMarqueeRef.current = null
                }
                drawCanvas()
              }}
              onMouseMove={(e) => {
                if (zoneMarqueeRef.current?.active && chosen && chosen.hasRoom && canvasRef.current) {
                  const rect = canvasRef.current.getBoundingClientRect()
                  const mx = e.clientX - rect.left
                  const my = e.clientY - rect.top
                  const cam = camRef.current
                  const { rx1, ry1 } = getDxfRoomOrigin(chosen.roomWidthX, chosen.roomLengthY, activeSys.viewOffsets)
                  zoneMarqueeRef.current.x2 = Math.round(((mx - cam.ox) / cam.scale - rx1) / 10) * 10
                  zoneMarqueeRef.current.y2 = Math.round(((cam.oy - my) / cam.scale - ry1) / 10) * 10
                  drawCanvas()
                  return
                }
                if (dragSheetRef.current?.active && !isFinalLocked) {
                  const ds = dragSheetRef.current
                  const pt = screenToDxf(e.clientX, e.clientY, false)
                  const dx = Math.round((pt.rawX - ds.startDxfX) / 50) * 50
                  const dy = Math.round((pt.rawY - ds.startDxfY) / 50) * 50
                  let { x1, y1, x2, y2 } = ds.origBox
                  const minSz = 2500
                  if (ds.edge === 'move') {
                    x1 += dx
                    x2 += dx
                    y1 += dy
                    y2 += dy
                  } else {
                    if (ds.edge.includes('w')) x1 = Math.min(x2 - minSz, x1 + dx)
                    if (ds.edge.includes('e')) x2 = Math.max(x1 + minSz, x2 + dx)
                    if (ds.edge.includes('s')) y1 = Math.min(y2 - minSz, y1 + dy)
                    if (ds.edge.includes('n')) y2 = Math.max(y1 + minSz, y2 + dy)
                  }
                  const nextSheet: CadSheetBorderRect = {
                    x1: Math.round(x1),
                    y1: Math.round(y1),
                    x2: Math.round(x2),
                    y2: Math.round(y2),
                  }
                  updateActiveSys((prev) => ({
                    ...prev,
                    viewOffsets: {
                      ...(prev.viewOffsets || {}),
                      sheet: nextSheet,
                    },
                  }))
                  return
                }
                if (dragViewRef.current?.active && !isFinalLocked) {
                  const dv = dragViewRef.current
                  const pt = screenToDxf(e.clientX, e.clientY, false)
                  if (Math.hypot(pt.rawX - dv.startDxfX, pt.rawY - dv.startDxfY) >= 25) {
                    dv.moved = true
                  }
                  const ndx = dv.origDx + Math.round((pt.rawX - dv.startDxfX) / 25) * 25
                  const ndy = dv.origDy + Math.round((pt.rawY - dv.startDxfY) / 25) * 25
                  updateActiveSys((prev) => ({
                    ...prev,
                    viewOffsets: {
                      ...(prev.viewOffsets || {}),
                      [dv.viewKey]: { dx: ndx, dy: ndy },
                    },
                  }))
                  return
                }
                if (dragDpRef.current?.active && chosen && chosen.hasRoom && !isFinalLocked) {
                  const dp = dragDpRef.current
                  const pt = screenToDxf(e.clientX, e.clientY, false)
                  const dx = Math.round((pt.rawX - dp.startDxfX) / 10) * 10
                  const dy = Math.round((pt.rawY - dp.startDxfY) / 10) * 10
                  if (dp.kind === 'pillar') {
                    updateActiveSys((prev) => ({
                      ...prev,
                      pillars: (prev.pillars || []).map((p, idx) => {
                        if (idx !== dp.index) return p
                        const pw = Number(p.w) || 300
                        const ph = Number(p.h) || 300
                        const nx = Math.max(0, Math.min(Math.max(0, chosen.roomWidthX - pw), dp.origX + dx))
                        const ny = Math.max(0, Math.min(Math.max(0, chosen.roomLengthY - ph), dp.origY + dy))
                        return { ...p, x: String(nx), y: String(ny) }
                      }),
                    }))
                  } else {
                    updateActiveSys((prev) => ({
                      ...prev,
                      doors: prev.doors.map((d, idx) => {
                        if (idx !== dp.index) return d
                        const dw = Number(d.width) || 900
                        const wallSpan = d.wall === 'left' || d.wall === 'right' ? chosen.roomLengthY : chosen.roomWidthX
                        const deltaAlong = d.wall === 'left' || d.wall === 'right' ? dy : dx
                        const nextOff = Math.max(0, Math.min(Math.max(0, wallSpan - dw), dp.origOffset + deltaAlong))
                        return { ...d, offset: String(nextOff) }
                      }),
                    }))
                  }
                  return
                }
                if (dragSketchRef.current?.active && !isFinalLocked) {
                  const ds = dragSketchRef.current
                  const pt = screenToDxf(e.clientX, e.clientY, false)
                  const dx = pt.rawX - ds.lastX
                  const dy = pt.rawY - ds.lastY
                  if (Math.abs(dx) >= 2 || Math.abs(dy) >= 2) {
                    ds.moved = true
                    ds.lastX = pt.rawX
                    ds.lastY = pt.rawY
                    updateActiveSys((prev) => ({
                      ...prev,
                      sketchEntities: (prev.sketchEntities || []).map((s) => (s.id === ds.id ? moveSketchEntity(s, dx, dy) : s)),
                    }))
                  }
                  return
                }
                if (dragRef.current.active) {
                  userPannedZoomedRef.current = true
                  camRef.current.ox += e.clientX - dragRef.current.lastX
                  camRef.current.oy += e.clientY - dragRef.current.lastY
                  dragRef.current.lastX = e.clientX
                  dragRef.current.lastY = e.clientY
                  drawCanvas()
                  return
                }
                if ((showDrawTools || sketchTool !== 'pan') && sketchTool !== 'pan' && sketchTool !== 'select' && sketchTool !== 'move_dp' && !isFinalLocked) {
                  hoverDxfRef.current = screenToDxf(e.clientX, e.clientY, true)
                  drawCanvas()
                }
              }}
            />
          </div>
          {importedFileName && (
            <div className="tiny muted font-mono">
              Viewing imported file: {importedFileName} ({parsed.entities.length} entities)
            </div>
          )}
        </div>
      </div>

      {/* CAD Studio Activity Log Modal */}
      {showActivityModal && (
        <div className="overlay" onMouseDown={() => setShowActivityModal(false)}>
          <div
            className="dialog"
            role="dialog"
            aria-label="CAD Activity Log"
            onMouseDown={(e) => e.stopPropagation()}
            style={{ maxWidth: 680, width: '94vw', maxHeight: '85vh', display: 'flex', flexDirection: 'column' }}
          >
            <div className="dialog-header" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <div>
                <h3 style={{ margin: 0, fontSize: 16 }}>CAD Studio Activity Log</h3>
                <span className="tiny muted">Tracks saved CAD layouts, `.DXF` downloads, and CAD `.PDF` exports</span>
              </div>
              <div style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
                <label className="tiny" style={{ display: 'inline-flex', alignItems: 'center', gap: 4, cursor: 'pointer' }}>
                  <input type="checkbox" checked={showAllOrgActivity} onChange={(e) => setShowAllOrgActivity(e.target.checked)} />
                  Show all org activity
                </label>
                <button type="button" className="btn ghost xs" onClick={loadCadActivity} disabled={activityLoading}>
                  {activityLoading ? 'Refreshing…' : '↻ Refresh'}
                </button>
                <button type="button" className="btn ghost sm" onClick={() => setShowActivityModal(false)}>✕</button>
              </div>
            </div>
            <div className="dialog-body" style={{ overflowY: 'auto', padding: '10px 16px', display: 'flex', flexDirection: 'column', gap: 8 }}>
              {activityLoading && visibleCadActivities.length === 0 ? (
                <div className="tiny muted" style={{ padding: 20, textAlign: 'center' }}>Loading activity log…</div>
              ) : visibleCadActivities.length === 0 ? (
                <div className="tiny muted" style={{ padding: 20, textAlign: 'center' }}>
                  No CAD saves or exports recorded yet. Save a layout or download `.DXF` / `PDF` to record an entry.
                </div>
              ) : (
                visibleCadActivities.map((item) => (
                  <div key={item.id} style={{ padding: '8px 10px', borderRadius: 8, border: '1px solid #e2e8f0', background: '#f8fafc' }}>
                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 8 }}>
                      <div style={{ fontSize: 12.5, fontWeight: 700, color: '#0f172a' }}>
                        @{item.user_name} · {item.details?.what || item.action.replace(/_/g, ' ')}
                      </div>
                      <span className="tiny muted font-mono">{timeAgo(item.created_at)}</span>
                    </div>
                    <div className="tiny" style={{ color: '#475569', marginTop: 2 }}>
                      {item.details?.name || item.details?.project_name || 'CAD Layout'}
                      {item.details?.buyer_name ? ` · ${item.details.buyer_name}` : ''}
                      {item.details?.file_name ? ` · File: ${item.details.file_name}` : ''}
                    </div>
                    {Array.isArray(item.details?.changes) && item.details.changes.length > 0 && (
                      <div className="font-mono" style={{ fontSize: 11, color: '#334155', marginTop: 4, display: 'flex', flexDirection: 'column', gap: 2 }}>
                        {item.details.changes.map((c: string, i: number) => (
                          <div key={i}>• {c}</div>
                        ))}
                      </div>
                    )}
                  </div>
                ))
              )}
            </div>
          </div>
        </div>
      )}

      {/* Create Quotation Directly from CAD Drawing Modal */}
      {showCreateQtnModal && (
        <div className="overlay" onMouseDown={() => !creatingQtn && setShowCreateQtnModal(false)}>
          <div
            className="dialog"
            role="dialog"
            aria-label="Create Quotation from CAD Drawing"
            onMouseDown={(e) => e.stopPropagation()}
            style={{ maxWidth: 560, width: '94vw' }}
          >
            <div className="dialog-header" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <div>
                <h3 style={{ margin: 0, fontSize: 16 }}>Create Quotation from CAD Drawing</h3>
                <span className="tiny muted">Automatically populates all {allSystemLayouts.length} {allSystemLayouts.length === 1 ? 'system' : 'systems'} directly into the Calculator</span>
              </div>
              <button type="button" className="btn ghost sm" disabled={creatingQtn} onClick={() => setShowCreateQtnModal(false)}>✕</button>
            </div>
            <div className="dialog-body" style={{ display: 'flex', flexDirection: 'column', gap: 10, padding: '10px 16px' }}>
              <label style={fieldLabelStyle}>
                <span style={captionStyle}>Quotation Name / No *</span>
                <input
                  className="cad-input font-mono"
                  type="text"
                  value={qtnNameInput}
                  onChange={(e) => setQtnNameInput(e.target.value)}
                  placeholder="e.g. QTN NO 101"
                  autoFocus
                />
              </label>

              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 8 }}>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Select Client (Directory)</span>
                  <select
                    className="cad-select"
                    value={qtnClientIdInput}
                    onChange={(e) => {
                      const cid = e.target.value
                      setQtnClientIdInput(cid)
                      const found = savedClients.find((c) => c.id === cid)
                      if (found) setQtnClientNameInput(found.name)
                    }}
                  >
                    <option value="">— Custom / Manual Client —</option>
                    {savedClients.map((c) => (
                      <option key={c.id} value={c.id}>
                        {c.name}
                      </option>
                    ))}
                  </select>
                </label>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Client Name</span>
                  <input
                    className="cad-input"
                    type="text"
                    value={qtnClientNameInput}
                    onChange={(e) => setQtnClientNameInput(e.target.value)}
                    placeholder="Client / Company Name"
                  />
                </label>
              </div>

              {templates.length > 0 && (
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Calculation Template</span>
                  <select
                    className="cad-select"
                    value={qtnTemplateIdInput}
                    onChange={(e) => setQtnTemplateIdInput(e.target.value)}
                  >
                    {templates.filter((t) => t.status === 'published' || t.is_default).map((t) => (
                      <option key={t.id} value={t.id}>
                        {t.name} (v{t.version_num}){t.is_default ? ' · Default' : ''}
                      </option>
                    ))}
                  </select>
                </label>
              )}

              <div style={{ padding: '8px 10px', borderRadius: 8, background: '#f8fafc', border: '1px solid #e2e8f0' }}>
                <div style={{ fontSize: 11.5, fontWeight: 700, color: '#0f172a', marginBottom: 6 }}>
                  CAD Systems to Insert ({allSystemLayouts.length})
                </div>
                <div style={{ display: 'flex', flexDirection: 'column', gap: 5 }}>
                  {allSystemLayouts.map((bundle, i) => {
                    const res = bundle.chosen
                    const counts = { dfmu: 0, sfmu: 0, sffu: 0, dfmud: 0 }
                    for (const u of res.units) {
                      if (u.type === 'DFMU') counts.dfmu++
                      else if (u.type === 'SFMU') counts.sfmu++
                      else if (u.type === 'SFFU') counts.sffu++
                      else if (u.type === 'DFMU-D') counts.dfmud++
                    }
                    return (
                      <div key={i} className="font-mono" style={{ fontSize: 11, color: '#334155', padding: '5px 7px', borderRadius: 6, background: '#ffffff', border: '1px solid #e2e8f0' }}>
                        <strong>{bundle.sys.systemName}</strong>: {res.bayWidths.length} Bay ({res.systemSpan}W) · {cadSetCount(bundle.sys.setCount)} sets · HT {res.heightMm} · {res.compartments} Comp · DFMU-D {parseNum(bundle.sys.dfmuDepth, 610)} · {res.trackCount} Trk · Qty [{counts.dfmu} DFMU, {counts.sfmu} SFMU, {counts.sffu} SFFU{counts.dfmud > 0 ? `, ${counts.dfmud} DFMU-D` : ''}]
                      </div>
                    )
                  })}
                </div>
              </div>
            </div>
            <div className="dialog-actions" style={{ padding: '8px 16px 14px', display: 'flex', justifyContent: 'flex-end', gap: 8 }}>
              <button type="button" className="btn ghost" disabled={creatingQtn} onClick={() => setShowCreateQtnModal(false)}>
                Cancel
              </button>
              <button type="button" className="btn primary" disabled={creatingQtn} onClick={handleConfirmCreateQtn}>
                {creatingQtn ? 'Creating Quotation…' : `✓ Create Quotation (${allSystemLayouts.length} ${allSystemLayouts.length === 1 ? 'System' : 'Systems'})`}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Multi-System Download Format Picker Modal (Single vs Multiple vs Current) */}
      {downloadChoiceModal && (
        <div className="overlay" onMouseDown={() => setDownloadChoiceModal(null)}>
          <div className="dialog" role="dialog" aria-label="Download Format" style={{ maxWidth: 460, width: '94vw' }} onMouseDown={(e) => e.stopPropagation()}>
            <div className="dialog-header" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <strong style={{ fontSize: 15 }}>
                {downloadChoiceModal === 'pdf'
                  ? `⬇ Download CAD PDF (${systems.length} Systems)`
                  : `⬇ Download AutoCAD .DXF (${systems.length} Systems)`}
              </strong>
              <button type="button" className="btn ghost sm" onClick={() => setDownloadChoiceModal(null)}>
                ✕
              </button>
            </div>
            <div className="dialog-body" style={{ display: 'flex', flexDirection: 'column', gap: 10 }}>
              <div style={{ fontSize: 12.5, color: '#475569' }}>
                This drawing has <strong>{systems.length} systems</strong>. Choose how you want to download:
              </div>
              <button
                type="button"
                className="btn primary"
                style={{ justifyContent: 'space-between', padding: '10px 14px', textAlign: 'left', height: 'auto' }}
                onClick={() =>
                  downloadChoiceModal === 'pdf'
                    ? executePdfDownload('single_combined')
                    : executeDxfDownload('single_combined')
                }
              >
                <div>
                  <div style={{ fontWeight: 700, fontSize: 13 }}>
                    {downloadChoiceModal === 'pdf' ? '📄 Single Combined PDF' : '📐 Single Combined .DXF'} (All Systems)
                  </div>
                  <div style={{ fontSize: 11, opacity: 0.9 }}>
                    {downloadChoiceModal === 'pdf'
                      ? `1 PDF file containing all ${systems.length} systems (1 sheet per system)`
                      : `1 .DXF file with all ${systems.length} systems placed side-by-side`}
                  </div>
                </div>
                <span className="font-mono" style={{ fontSize: 11 }}>1 FILE</span>
              </button>

              <button
                type="button"
                className="btn ghost"
                style={{ justifyContent: 'space-between', padding: '10px 14px', textAlign: 'left', height: 'auto', borderColor: '#cbd5e1' }}
                onClick={() =>
                  downloadChoiceModal === 'pdf'
                    ? executePdfDownload('multiple')
                    : executeDxfDownload('multiple')
                }
              >
                <div>
                  <div style={{ fontWeight: 700, fontSize: 13, color: '#0f172a' }}>
                    {downloadChoiceModal === 'pdf' ? '📚 Multiple PDFs' : '📁 Multiple .DXFs'} (System-wise)
                  </div>
                  <div style={{ fontSize: 11, color: '#64748b' }}>
                    {systems.length} separate files — one {downloadChoiceModal === 'pdf' ? '.pdf' : '.dxf'} for each system
                  </div>
                </div>
                <span className="font-mono" style={{ fontSize: 11, color: '#1d4ed8' }}>{systems.length} FILES</span>
              </button>

              <button
                type="button"
                className="btn ghost"
                style={{ justifyContent: 'space-between', padding: '10px 14px', textAlign: 'left', height: 'auto', borderColor: '#e2e8f0' }}
                onClick={() =>
                  downloadChoiceModal === 'pdf'
                    ? executePdfDownload('current')
                    : executeDxfDownload('current')
                }
              >
                <div>
                  <div style={{ fontWeight: 700, fontSize: 12.5, color: '#334155' }}>
                    This System Only — {activeSys.systemName}
                  </div>
                  <div style={{ fontSize: 11, color: '#64748b' }}>
                    Export only the currently selected system tab
                  </div>
                </div>
                <span className="font-mono" style={{ fontSize: 11, color: '#64748b' }}>1 SYS</span>
              </button>

              {downloadChoiceModal === 'pdf' && acadBridgeOnline && (
                <button
                  type="button"
                  className="btn ghost"
                  disabled={acadConverting !== null}
                  style={{ justifyContent: 'space-between', padding: '10px 14px', textAlign: 'left', height: 'auto', borderColor: '#059669', background: '#ecfdf5' }}
                  onClick={() => {
                    setDownloadChoiceModal(null)
                    void executeAutoCadBridgeExport('pdf')
                  }}
                >
                  <div>
                    <div style={{ fontWeight: 700, fontSize: 12.5, color: '#047857' }}>
                      ● AutoCAD 2024 Vector .PDF (DWG To PDF.pc3)
                    </div>
                    <div style={{ fontSize: 11, color: '#065f46' }}>
                      Plotted natively on ISO A3 via local AutoCAD 2024 Bridge
                    </div>
                  </div>
                  <span className="font-mono" style={{ fontSize: 11, color: '#047857' }}>A3 CAD</span>
                </button>
              )}
            </div>
          </div>
        </div>
      )}

      {/* Load Quotation / Import DXF Modal */}
      {showLoadQtnModal && (
        <div className="overlay" onMouseDown={() => setShowLoadQtnModal(false)}>
          <div className="dialog" role="dialog" aria-label="Load Quotation or CAD File" style={{ maxWidth: 460, width: '94vw' }} onMouseDown={(e) => e.stopPropagation()}>
            <div className="dialog-header" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <strong style={{ fontSize: 15 }}>⬇ Load Quotation / CAD File</strong>
              <button type="button" className="btn ghost sm" onClick={() => setShowLoadQtnModal(false)}>
                ✕
              </button>
            </div>
            <div className="dialog-body" style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
              <label style={fieldLabelStyle}>
                <span style={captionStyle}>Select Existing Quotation</span>
                <select
                  className="cad-select"
                  value={importQtnId}
                  onChange={(e) => setImportQtnId(e.target.value)}
                >
                  <option value="">Select Quotation...</option>
                  {projects.slice(0, 100).map((p) => {
                    const cLabel = resolveProjectClientName(p)
                    const qLabel = p.summary?.client_info?.qtn_no || p.name
                    const sysCnt = Array.isArray(p.summary?.systems) ? p.summary.systems.length : 1
                    return (
                      <option key={p.id} value={p.id}>
                        {qLabel}
                        {cLabel ? ` (${cLabel})` : ''}
                        {sysCnt > 1 ? ` · ${sysCnt} Sys` : ''}
                      </option>
                    )
                  })}
                </select>
              </label>

              <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
                <button
                  type="button"
                  className="btn primary"
                  disabled={!importQtnId || loadingQtn}
                  onClick={() => {
                    const targetQtn = importQtnId
                    setShowLoadQtnModal(false)
                    requestProtectedAction('loading a quotation into CAD Studio', () => {
                      void handleImportFromQtn(targetQtn, false)
                    })
                  }}
                >
                  {loadingQtn ? 'Loading…' : '⬇ Load Selected QTN'}
                </button>
                {importQtnId && (
                  <button
                    type="button"
                    className="btn ghost"
                    disabled={loadingQtn || isFinalLocked}
                    onClick={() => {
                      const targetQtn = importQtnId
                      setShowLoadQtnModal(false)
                      requestProtectedAction('re-extracting fresh QTN values', () => {
                        void handleImportFromQtn(targetQtn, true)
                      })
                    }}
                  >
                    ↻ Re-extract Fresh from QTN
                  </button>
                )}
              </div>

              <div style={{ borderTop: '1px solid #e2e8f0', paddingTop: 10, display: 'flex', gap: 8, flexWrap: 'wrap' }}>
                <button
                  type="button"
                  className="btn ghost sm"
                  onClick={() => {
                    setShowLoadQtnModal(false)
                    requestProtectedAction('starting a blank CAD drawing', () => handleStartNewBlankDrawing())
                  }}
                >
                  + Start New Blank Drawing
                </button>
                <button
                  type="button"
                  className="btn ghost sm"
                  disabled={isFinalLocked}
                  onClick={() => fileInputRef.current?.click()}
                >
                  Open External .DXF
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Edit Schedule Table, Technical Specifications & Sheet Block Modal */}
      {showTableSpecsModal && (
        <div className="overlay" onMouseDown={() => setShowTableSpecsModal(false)}>
          <div
            className="dialog"
            role="dialog"
            aria-label="Edit Schedule Table & Technical Specifications"
            style={{ maxWidth: 680, width: '95vw', maxHeight: '88vh', display: 'flex', flexDirection: 'column' }}
            onMouseDown={(e) => e.stopPropagation()}
          >
            <div className="dialog-header" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <div>
                <strong style={{ fontSize: 15 }}>📋 Edit Schedule Table &amp; Technical Specifications</strong>
                <div className="tiny muted">Changes update live on sheet preview, PDF export, and `.DXF`</div>
              </div>
              <button type="button" className="btn ghost sm" onClick={() => setShowTableSpecsModal(false)}>
                ✕
              </button>
            </div>
            <div className="dialog-body" style={{ overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: 12 }}>
              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr 1fr', gap: 8 }}>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Table Header Note</span>
                  <input
                    className="cad-input"
                    placeholder="ALL DIMENSION ARE IN MM"
                    value={tableSpecsDraft.headerNote ?? ''}
                    onChange={(e) => setTableSpecsDraft((d) => ({ ...d, headerNote: e.target.value }))}
                  />
                </label>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Bodies Summary (blank for auto)</span>
                  <input
                    className="cad-input font-mono"
                    placeholder={schedule.bodiesText}
                    value={tableSpecsDraft.bodiesText ?? ''}
                    onChange={(e) => setTableSpecsDraft((d) => ({ ...d, bodiesText: e.target.value }))}
                  />
                </label>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Shelves Summary</span>
                  <input
                    className="cad-input font-mono"
                    placeholder={schedule.shelvesText}
                    value={tableSpecsDraft.shelvesText ?? ''}
                    onChange={(e) => setTableSpecsDraft((d) => ({ ...d, shelvesText: e.target.value }))}
                  />
                </label>
              </div>

              <label style={fieldLabelStyle}>
                <span style={captionStyle}>Schedule Footer Note (Box Files Line)</span>
                <input
                  className="cad-input font-mono"
                  placeholder={schedule.filesText}
                  value={tableSpecsDraft.footerLeft ?? ''}
                  onChange={(e) => setTableSpecsDraft((d) => ({ ...d, footerLeft: e.target.value }))}
                />
              </label>

              {chosen && (() => {
                const autoRows = cadScheduleRows(scheduleSystems).map((r, idx) => ({
                  sr: idx + 1, description: r.desc, size: r.size, qty: r.qty,
                }))
                return (
                  <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                      <span style={captionStyle}>Schedule Table Rows</span>
                      <button
                        type="button"
                        className="btn ghost xs"
                        onClick={() =>
                          setTableSpecsDraft((d) => ({
                            ...d,
                            extraRows: [...(d.extraRows || []), { description: '', size: '', qty: '1' }],
                          }))
                        }
                      >
                        + Add Row
                      </button>
                    </div>
                    {autoRows.map((ar) => {
                      const ov = tableSpecsDraft.rowOverrides?.[ar.sr] || {}
                      return (
                        <div key={ar.sr} style={{ display: 'grid', gridTemplateColumns: '32px 1fr 150px 56px', gap: 5, alignItems: 'center' }}>
                          <span className="font-mono tiny" style={{ textAlign: 'center', fontWeight: 700 }}>{ar.sr}</span>
                          <input
                            className="cad-input"
                            placeholder={ar.description}
                            value={ov.description ?? ''}
                            onChange={(e) =>
                              setTableSpecsDraft((d) => ({
                                ...d,
                                rowOverrides: { ...(d.rowOverrides || {}), [ar.sr]: { ...(d.rowOverrides?.[ar.sr] || {}), description: e.target.value } },
                              }))
                            }
                          />
                          <input
                            className="cad-input font-mono"
                            placeholder={ar.size}
                            value={ov.size ?? ''}
                            onChange={(e) =>
                              setTableSpecsDraft((d) => ({
                                ...d,
                                rowOverrides: { ...(d.rowOverrides || {}), [ar.sr]: { ...(d.rowOverrides?.[ar.sr] || {}), size: e.target.value } },
                              }))
                            }
                          />
                          <input
                            className="cad-input font-mono"
                            placeholder={ar.qty}
                            value={ov.qty ?? ''}
                            onChange={(e) =>
                              setTableSpecsDraft((d) => ({
                                ...d,
                                rowOverrides: { ...(d.rowOverrides || {}), [ar.sr]: { ...(d.rowOverrides?.[ar.sr] || {}), qty: e.target.value } },
                              }))
                            }
                          />
                        </div>
                      )
                    })}
                    {(tableSpecsDraft.extraRows || []).map((er, eIdx) => (
                      <div key={`extra_${eIdx}`} style={{ display: 'grid', gridTemplateColumns: '32px 1fr 150px 56px 26px', gap: 5, alignItems: 'center' }}>
                        <span className="font-mono tiny" style={{ textAlign: 'center' }}>+{eIdx + 1}</span>
                        <input
                          className="cad-input"
                          placeholder="Custom Item Description"
                          value={er.description}
                          onChange={(e) =>
                            setTableSpecsDraft((d) => ({
                              ...d,
                              extraRows: (d.extraRows || []).map((r, i) => (i === eIdx ? { ...r, description: e.target.value } : r)),
                            }))
                          }
                        />
                        <input
                          className="cad-input font-mono"
                          placeholder="HT X W X D"
                          value={er.size}
                          onChange={(e) =>
                            setTableSpecsDraft((d) => ({
                              ...d,
                              extraRows: (d.extraRows || []).map((r, i) => (i === eIdx ? { ...r, size: e.target.value } : r)),
                            }))
                          }
                        />
                        <input
                          className="cad-input font-mono"
                          placeholder="1"
                          value={er.qty}
                          onChange={(e) =>
                            setTableSpecsDraft((d) => ({
                              ...d,
                              extraRows: (d.extraRows || []).map((r, i) => (i === eIdx ? { ...r, qty: e.target.value } : r)),
                            }))
                          }
                        />
                        <button
                          type="button"
                          className="btn ghost xs"
                          style={{ color: '#dc2626', padding: 0 }}
                          onClick={() =>
                            setTableSpecsDraft((d) => ({
                              ...d,
                              extraRows: (d.extraRows || []).filter((_, i) => i !== eIdx),
                            }))
                          }
                        >
                          ✕
                        </button>
                      </div>
                    ))}
                  </div>
                )
              })()}

              <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                  <span style={captionStyle}>Technical Specification Lines</span>
                  {chosen && (
                    <button
                      type="button"
                      className="btn ghost xs"
                      onClick={() => setTableSpecsDraft((d) => ({ ...d, techSpecsText: getDefaultTechSpecLines(chosen).join('\n') }))}
                    >
                      ↺ Reset Specs to Auto
                    </button>
                  )}
                </div>
                <textarea
                  className="cad-input font-mono"
                  rows={8}
                  style={{ height: 'auto', padding: 7, fontSize: 11.5, resize: 'vertical' }}
                  value={tableSpecsDraft.techSpecsText ?? ''}
                  onChange={(e) => setTableSpecsDraft((d) => ({ ...d, techSpecsText: e.target.value }))}
                />
              </div>

              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 8 }}>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Flooring Important Note Lines</span>
                  <textarea
                    className="cad-input font-mono"
                    rows={4}
                    style={{ height: 'auto', padding: 7, fontSize: 11, resize: 'vertical' }}
                    placeholder={'WE REQUIRED MINIMUM 4" (100 MM) CLEARANCE ABOVE SYSTEM HEIGHT\nLOAD BEARING CAPACITY BY THE CUSTOMER, NOT OUR RESPONSIBILITY'}
                    value={tableSpecsDraft.importantNotesText ?? ''}
                    onChange={(e) => setTableSpecsDraft((d) => ({ ...d, importantNotesText: e.target.value }))}
                  />
                </label>
                <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
                  <label style={fieldLabelStyle}>
                    <span style={captionStyle}>Company Name</span>
                    <input
                      className="cad-input"
                      placeholder="MYRIAD STORAGE SYSTEM LLP"
                      value={tableSpecsDraft.companyName ?? ''}
                      onChange={(e) => setTableSpecsDraft((d) => ({ ...d, companyName: e.target.value }))}
                    />
                  </label>
                  <label style={fieldLabelStyle}>
                    <span style={captionStyle}>Company Address (up to 4 lines)</span>
                    <textarea
                      className="cad-input font-mono"
                      rows={3}
                      style={{ height: 'auto', padding: 6, fontSize: 11 }}
                      placeholder={'Gala No. 5, Vakan Compound,\nVasai (E), Dist. Palghar - 401208'}
                      value={tableSpecsDraft.companyAddress ?? ''}
                      onChange={(e) => setTableSpecsDraft((d) => ({ ...d, companyAddress: e.target.value }))}
                    />
                  </label>
                  <label style={fieldLabelStyle}>
                    <span style={captionStyle}>Project Title Line</span>
                    <input
                      className="cad-input"
                      placeholder={`PROJECT: ${schedule.rows.map(r => r.name.toUpperCase()).join(' + ')}`}
                      value={tableSpecsDraft.projectText ?? ''}
                      onChange={(e) => setTableSpecsDraft((d) => ({ ...d, projectText: e.target.value }))}
                    />
                  </label>
                </div>
              </div>
            </div>
            <div className="dialog-footer" style={{ display: 'flex', justifyContent: 'space-between', padding: '10px 16px', borderTop: '1px solid #e2e8f0' }}>
              <button
                type="button"
                className="btn ghost sm"
                onClick={() => {
                  updateActiveSys({ tableOverrides: undefined })
                  setShowTableSpecsModal(false)
                  toast('Reset Schedule Table & Technical Specs to default.')
                }}
              >
                ↺ Reset All to Auto
              </button>
              <div style={{ display: 'flex', gap: 8 }}>
                <button type="button" className="btn ghost sm" onClick={() => setShowTableSpecsModal(false)}>
                  Cancel
                </button>
                <button
                  type="button"
                  className="btn primary sm"
                  onClick={() => {
                    const cleanedRows: NonNullable<CadTableOverrides['rowOverrides']> = {}
                    if (tableSpecsDraft.rowOverrides) {
                      Object.entries(tableSpecsDraft.rowOverrides).forEach(([k, v]) => {
                        if (v.description?.trim() || v.size?.trim() || v.qty?.trim()) {
                          cleanedRows[Number(k)] = {
                            ...(v.description?.trim() ? { description: v.description.trim() } : {}),
                            ...(v.size?.trim() ? { size: v.size.trim() } : {}),
                            ...(v.qty?.trim() ? { qty: v.qty.trim() } : {}),
                          }
                        }
                      })
                    }
                    const nextOv: CadTableOverrides = {
                      ...tableSpecsDraft,
                      rowOverrides: Object.keys(cleanedRows).length ? cleanedRows : undefined,
                    }
                    updateActiveSys({ tableOverrides: nextOv })
                    setShowTableSpecsModal(false)
                    toast('Updated Schedule Table & Technical Specifications on drawing.')
                  }}
                >
                  Apply to Drawing
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Unsaved CAD Changes Guard Modal (on ← Drawings / New / Revise / Copy / Load) */}
      {cadLeaveGuard && (
        <div className="overlay" style={{ zIndex: 1150 }} onMouseDown={() => !savingLeaveGuard && setCadLeaveGuard(null)}>
          <div className="dialog" role="dialog" aria-modal="true" onMouseDown={(e) => e.stopPropagation()} style={{ maxWidth: 480, width: '94vw' }}>
            <div className="dialog-header" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <div>
                <h3 style={{ margin: 0, fontSize: 15, color: '#0f172a' }}>Unsaved CAD Drawing Changes</h3>
                <div className="tiny muted">Save your work before {cadLeaveGuard.label}?</div>
              </div>
              <button type="button" className="btn ghost xs" disabled={savingLeaveGuard} onClick={() => setCadLeaveGuard(null)}>✕</button>
            </div>
            <div className="dialog-body" style={{ display: 'flex', flexDirection: 'column', gap: 8, fontSize: 12.5, color: '#334155' }}>
              <div>You have unsaved changes in this CAD drawing.</div>
              {cadUnsavedDiffs.length > 0 && (
                <div style={{ maxHeight: 150, overflowY: 'auto', border: '1px solid #e2e8f0', borderRadius: 6, background: '#f8fafc', padding: '6px 10px', fontSize: 11.5 }}>
                  {cadUnsavedDiffs.map((d) => (
                    <div key={d.key} style={{ padding: '2px 0', borderBottom: '1px solid #eef2f7' }}>
                      <strong>{d.label}:</strong> <span className="muted">{String(d.oldVal)}</span> → <strong>{String(d.newVal)}</strong>
                    </div>
                  ))}
                </div>
              )}
            </div>
            <div className="dialog-footer" style={{ display: 'flex', justifyContent: 'flex-end', gap: 8, padding: '10px 16px', borderTop: '1px solid #e2e8f0' }}>
              <button type="button" className="btn ghost sm" disabled={savingLeaveGuard} onClick={() => setCadLeaveGuard(null)}>
                Cancel
              </button>
              <button
                type="button"
                className="btn ghost sm"
                disabled={savingLeaveGuard}
                style={{ borderColor: '#cbd5e1', color: '#334155' }}
                onClick={() => {
                  const nextAct = cadLeaveGuard.action
                  discardUnsavedCadChanges()
                  setCadLeaveGuard(null)
                  nextAct()
                }}
              >
                Leave Without Saving
              </button>
              <button
                type="button"
                className="btn primary sm"
                disabled={savingLeaveGuard}
                onClick={async () => {
                  setSavingLeaveGuard(true)
                  try {
                    const ok = await handleSaveCadLayout(false)
                    if (ok) {
                      const nextAct = cadLeaveGuard.action
                      setCadLeaveGuard(null)
                      nextAct()
                    }
                  } finally {
                    setSavingLeaveGuard(false)
                  }
                }}
              >
                {savingLeaveGuard ? 'Saving…' : '💾 Save & Continue'}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Create New CAD Drawing Modal (like Create Project) */}
      {showNewCadModal && (
        <div className="overlay" onMouseDown={() => setShowNewCadModal(false)}>
          <div className="dialog" role="dialog" onMouseDown={(e) => e.stopPropagation()} style={{ maxWidth: 480, width: '94vw' }}>
            <div className="dialog-header" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <div>
                <h3 style={{ margin: 0, fontSize: 15 }}>Create New CAD Drawing</h3>
                <span className="tiny muted">Saves immediately to CAD Drawings for your team</span>
              </div>
              <button type="button" className="btn ghost sm" onClick={() => setShowNewCadModal(false)}>✕</button>
            </div>
            <div className="dialog-body" style={{ display: 'flex', flexDirection: 'column', gap: 10 }}>
              <label style={fieldLabelStyle}>
                <span style={captionStyle}>Drawing Name *</span>
                <input
                  type="text"
                  autoFocus
                  className="cad-input"
                  placeholder="e.g. QTN NO 4200 or Acme Basement"
                  value={newCadName}
                  onChange={(e) => {
                    const v = e.target.value
                    setNewCadName(v)
                    if (!newCadNoTouched && v.trim()) setNewCadNo(buildOfficialQtnNo(v))
                    else if (!newCadNoTouched && !v.trim()) setNewCadNo('')
                  }}
                  onKeyDown={(e) => e.key === 'Enter' && void handleConfirmCreateNewInStudio()}
                />
              </label>
              <div style={{ position: 'relative' }}>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Client Name (Directory or New)</span>
                  <input
                    type="text"
                    className="cad-input"
                    placeholder="Search client or type name..."
                    value={newCadClientSearch}
                    onFocus={() => setNewCadClientOpen(true)}
                    onBlur={() => setTimeout(() => setNewCadClientOpen(false), 160)}
                    onChange={(e) => {
                      setNewCadClientSearch(e.target.value)
                      setNewCadClientId('')
                      setNewCadClientOpen(true)
                    }}
                  />
                </label>
                {newCadClientOpen && (
                  <div style={{ position: 'absolute', top: '100%', left: 0, right: 0, zIndex: 30, maxHeight: 160, overflowY: 'auto', background: '#fff', border: '1px solid #cbd5e1', borderRadius: 8, boxShadow: '0 8px 20px rgba(15,23,42,0.12)', marginTop: 2 }}>
                    {savedClients
                      .filter((c) => !newCadClientSearch.trim() || c.name.toLowerCase().includes(newCadClientSearch.trim().toLowerCase()))
                      .slice(0, 20)
                      .map((c) => (
                        <button
                          key={c.id}
                          type="button"
                          onMouseDown={(e) => {
                            e.preventDefault()
                            setNewCadClientId(c.id)
                            setNewCadClientSearch(c.name)
                            setNewCadClientOpen(false)
                          }}
                          style={{ width: '100%', textAlign: 'left', padding: '6px 10px', border: 'none', borderBottom: '1px solid #f1f5f9', background: '#fff', cursor: 'pointer', fontSize: 12 }}
                        >
                          <strong>{c.name}</strong>
                        </button>
                      ))}
                  </div>
                )}
              </div>
              <label style={fieldLabelStyle}>
                <span style={captionStyle}>Drawing No / Reference</span>
                <input
                  type="text"
                  className="cad-input font-mono"
                  placeholder="e.g. MSSLP/26-27/MT-SL/4200"
                  value={newCadNo}
                  onChange={(e) => {
                    setNewCadNoTouched(true)
                    setNewCadNo(e.target.value)
                  }}
                />
              </label>
            </div>
            <div className="dialog-footer" style={{ display: 'flex', justifyContent: 'flex-end', gap: 8, padding: '10px 16px', borderTop: '1px solid #e2e8f0' }}>
              <button type="button" className="btn ghost sm" onClick={() => setShowNewCadModal(false)}>Cancel</button>
              <button type="button" className="btn primary sm" disabled={!newCadName.trim()} onClick={() => void handleConfirmCreateNewInStudio()}>
                Create CAD Drawing
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Revise CAD Drawing Modal */}
      {showReviseModal && (
        <div className="overlay" onMouseDown={() => setShowReviseModal(false)}>
          <div className="dialog" role="dialog" onMouseDown={(e) => e.stopPropagation()} style={{ maxWidth: 460, width: '94vw' }}>
            <div className="dialog-header">
              <div>
                <h3 style={{ margin: 0, fontSize: 15 }}>↻ Create Drawing Revision {parseRevision(drawingName.trim() || dwgNo.trim() || 'CAD Drawing').nextRev}</h3>
                <div className="tiny muted">Keeps the current drawing preserved and opens an unlocked revision</div>
              </div>
              <button type="button" className="btn ghost sm" onClick={() => setShowReviseModal(false)}>✕</button>
            </div>
            <div className="dialog-body" style={{ display: 'flex', flexDirection: 'column', gap: 10 }}>
              <label style={fieldLabelStyle}>
                <span style={captionStyle}>Revision Drawing Name *</span>
                <input
                  type="text"
                  autoFocus
                  className="cad-input"
                  value={revNameInput}
                  onChange={(e) => setRevNameInput(e.target.value)}
                  onKeyDown={(e) => e.key === 'Enter' && void handleConfirmStudioRevise()}
                />
              </label>
              <label style={fieldLabelStyle}>
                <span style={captionStyle}>Drawing No / Reference</span>
                <input
                  type="text"
                  className="cad-input font-mono"
                  value={revDwgNoInput}
                  onChange={(e) => setRevDwgNoInput(e.target.value)}
                />
              </label>
            </div>
            <div className="dialog-footer" style={{ display: 'flex', justifyContent: 'flex-end', gap: 8, padding: '10px 16px', borderTop: '1px solid #e2e8f0' }}>
              <button type="button" className="btn ghost sm" onClick={() => setShowReviseModal(false)}>Cancel</button>
              <button type="button" className="btn primary sm" disabled={!revNameInput.trim()} onClick={() => void handleConfirmStudioRevise()}>
                ↻ Create Revision
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Copy CAD Drawing Modal */}
      {showCopyModal && (
        <div className="overlay" onMouseDown={() => setShowCopyModal(false)}>
          <div className="dialog" role="dialog" onMouseDown={(e) => e.stopPropagation()} style={{ maxWidth: 460, width: '94vw' }}>
            <div className="dialog-header">
              <div>
                <h3 style={{ margin: 0, fontSize: 15 }}>📋 Copy CAD Drawing</h3>
                <div className="tiny muted">Creates an independent editable copy of all systems &amp; rooms</div>
              </div>
              <button type="button" className="btn ghost sm" onClick={() => setShowCopyModal(false)}>✕</button>
            </div>
            <div className="dialog-body" style={{ display: 'flex', flexDirection: 'column', gap: 10 }}>
              <label style={fieldLabelStyle}>
                <span style={captionStyle}>New Drawing Name *</span>
                <input
                  type="text"
                  autoFocus
                  className="cad-input"
                  value={copyNameInput}
                  onChange={(e) => setCopyNameInput(e.target.value)}
                  onKeyDown={(e) => e.key === 'Enter' && void handleConfirmStudioCopy()}
                />
              </label>
              <div style={{ position: 'relative' }}>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Client Name (Optional)</span>
                  <input
                    type="text"
                    className="cad-input"
                    value={copyClientSearchInput}
                    onFocus={() => setCopyClientOpen(true)}
                    onBlur={() => setTimeout(() => setCopyClientOpen(false), 160)}
                    onChange={(e) => {
                      setCopyClientSearchInput(e.target.value)
                      setCopyClientIdInput('')
                      setCopyClientOpen(true)
                    }}
                  />
                </label>
                {copyClientOpen && (
                  <div style={{ position: 'absolute', top: '100%', left: 0, right: 0, zIndex: 30, maxHeight: 150, overflowY: 'auto', background: '#fff', border: '1px solid #cbd5e1', borderRadius: 8, boxShadow: '0 8px 20px rgba(15,23,42,0.12)', marginTop: 2 }}>
                    {savedClients
                      .filter((c) => !copyClientSearchInput.trim() || c.name.toLowerCase().includes(copyClientSearchInput.trim().toLowerCase()))
                      .slice(0, 20)
                      .map((c) => (
                        <button
                          key={c.id}
                          type="button"
                          onMouseDown={(e) => {
                            e.preventDefault()
                            setCopyClientIdInput(c.id)
                            setCopyClientSearchInput(c.name)
                            setCopyClientOpen(false)
                          }}
                          style={{ width: '100%', textAlign: 'left', padding: '6px 10px', border: 'none', borderBottom: '1px solid #f1f5f9', background: '#fff', cursor: 'pointer', fontSize: 12 }}
                        >
                          <strong>{c.name}</strong>
                        </button>
                      ))}
                  </div>
                )}
              </div>
              <label style={fieldLabelStyle}>
                <span style={captionStyle}>Drawing No / Reference</span>
                <input
                  type="text"
                  className="cad-input font-mono"
                  value={copyDwgNoInput}
                  onChange={(e) => setCopyDwgNoInput(e.target.value)}
                />
              </label>
            </div>
            <div className="dialog-footer" style={{ display: 'flex', justifyContent: 'flex-end', gap: 8, padding: '10px 16px', borderTop: '1px solid #e2e8f0' }}>
              <button type="button" className="btn ghost sm" onClick={() => setShowCopyModal(false)}>Cancel</button>
              <button type="button" className="btn primary sm" disabled={!copyNameInput.trim()} onClick={() => void handleConfirmStudioCopy()}>
                📋 Create Copy
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  )
}
