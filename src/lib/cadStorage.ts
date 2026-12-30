import type { Project } from './api'
import type { SavedClient } from './clientDirectory'
import type { CadSketchEntity, CadTableOverrides, CadViewOffsets, DoorSwing, DoorWall, EndUnitPref, OrientationPref, SidePref } from './cadLayoutEngine'

export interface EditableDoorSpec {
  wall: DoorWall
  swing: DoorSwing
  hingeSide?: 'start' | 'end'
  offset: string
  width: string
  gap: string
}

export interface EditablePillarSpec {
  x: string
  y: string
  w: string
  h: string
  label?: string
}

export interface RoomZoneRect {
  x: number
  y: number
  w: number
  h: number
}

export interface CadSystemState {
  systemName: string
  roomX: string
  roomY: string
  roomH: string
  roomPolygon?: Array<{ x: number; y: number }>
  zoneRect?: RoomZoneRect
  zoneUnplaced?: boolean
  systemHeightMm: string
  topClearMm: string
  baseTrackMm: string
  totalWidthInput: string
  doors: EditableDoorSpec[]
  pillars?: EditablePillarSpec[]
  autoBays: boolean
  allowedBays: number[]
  manualBayWidths: string[]
  autoUnits: boolean
  includeStartSffu: boolean
  orientationPref: OrientationPref
  aisleSidePref: SidePref
  aisleGapMode?: 'auto' | 'end' | 'before_last'
  splitParts?: string
  splitAtPillarAsDffu?: boolean
  usePostPillarSpace?: boolean
  maxBaysPref?: string
  handleSidePref: SidePref
  handleDepthMm: string
  handleGapMm: string
  backGapMm: string
  sffuDepth: string
  dfmuDepth: string
  sfmuDepth: string
  unitFaceDepths?: Record<string, { f1?: number; f2?: number }>
  endUnitPref: EndUnitPref
  manualDfmuQty: string
  compartmentsPref: string
  walkingMm: string
  trackCount: string
  trackSideOffset: string
  trackBarWidthMm?: string
  trackLengthExtraMm?: string
  dashedElevation?: boolean
  selectedRankIdx: number
  qtnFacesSummary?: string
  sketchEntities?: CadSketchEntity[]
  extraNotes?: string[]
  viewOffsets?: CadViewOffsets
  tableOverrides?: CadTableOverrides
}

export interface SavedCadSnapshot {
  id: string
  title: string
  drawingName?: string
  qtnId?: string
  qtnNo?: string
  clientId?: string
  clientName: string
  dwgNo: string
  systemCount: number
  totalBodies: number
  systems: CadSystemState[]
  sameRoomMode?: boolean
  isFinal?: boolean
  finalizedAt?: string
  finalizedBy?: string
  savedAt: string
  savedBy: string
}

export const CAD_STORE_PREFIX = 'examcalc_saved_cad_layouts:'
export const CAD_ACTIVE_SESSION_PREFIX = 'examcalc_active_cad_session:'
export const CAD_CONSUMED_SEQ_PREFIX = 'examcalc_cad_consumed_seq:'

export interface ActiveCadSessionState {
  clientName: string
  dwgNo: string
  drawingName: string
  activeSavedId: string | null
  importQtnId: string
  isFinalLocked: boolean
  systems: CadSystemState[]
  activeSysIdx: number
  sameRoomMode?: boolean
  darkCad?: boolean
  updatedAt: string
}

export function loadActiveCadSession(orgKey: string): ActiveCadSessionState | null {
  if (typeof window === 'undefined') return null
  try {
    const raw = localStorage.getItem(`${CAD_ACTIVE_SESSION_PREFIX}${orgKey}`)
    if (!raw) return null
    const parsed = JSON.parse(raw)
    if (!parsed || typeof parsed !== 'object' || !Array.isArray(parsed.systems) || parsed.systems.length === 0) {
      return null
    }
    return parsed as ActiveCadSessionState
  } catch {
    return null
  }
}

export function saveActiveCadSession(orgKey: string, state: ActiveCadSessionState): void {
  if (typeof window === 'undefined') return
  try {
    localStorage.setItem(`${CAD_ACTIVE_SESSION_PREFIX}${orgKey}`, JSON.stringify(state))
  } catch {
    /* ignore quota errors */
  }
}

export function clearActiveCadSession(orgKey: string): void {
  if (typeof window === 'undefined') return
  try {
    localStorage.removeItem(`${CAD_ACTIVE_SESSION_PREFIX}${orgKey}`)
  } catch {
    /* ignore storage errors */
  }
}

export function getLastConsumedCadLaunchSeq(orgKey: string): number {
  if (typeof window === 'undefined') return 0
  try {
    return Number(sessionStorage.getItem(`${CAD_CONSUMED_SEQ_PREFIX}${orgKey}`) || 0) || 0
  } catch {
    return 0
  }
}

export function markCadLaunchSeqConsumed(orgKey: string, seq: number): void {
  if (typeof window === 'undefined') return
  try {
    sessionStorage.setItem(`${CAD_CONSUMED_SEQ_PREFIX}${orgKey}`, String(seq))
  } catch {
    /* ignore storage errors */
  }
}

export function findLocalCadForProject(orgKey: string, projectId: string): SavedCadSnapshot | undefined {
  if (!projectId) return undefined
  const local = loadLocalSavedCad(orgKey)
  return local.find((s) => s.id === `qtn_${projectId}` || s.qtnId === projectId)
}

/**
 * Rotates a CAD system layout by 90 deg clockwise or 180 deg (flip Up <-> Down / Left <-> Right)
 * cleanly preserving room walls, door coordinates, pillars, handles, and orientation.
 */
export function rotateCadSystemState(
  sys: CadSystemState,
  degrees: 90 | 180,
  resolvedCurrent?: {
    orientation?: 'horizontal' | 'vertical'
    aisleSide?: 'start' | 'end'
    handleSide?: 'start' | 'end'
  },
): CadSystemState {
  const rx = Math.max(0, Number(sys.roomX) || 0)
  const ry = Math.max(0, Number(sys.roomY) || 0)
  const hasRoom = rx > 0 && ry > 0

  const effOrient =
    sys.orientationPref !== 'auto'
      ? sys.orientationPref
      : resolvedCurrent?.orientation || 'horizontal'
  const effAisle =
    sys.aisleSidePref !== 'auto'
      ? sys.aisleSidePref
      : resolvedCurrent?.aisleSide || 'start'
  const effHandle =
    sys.handleSidePref !== 'auto'
      ? sys.handleSidePref
      : resolvedCurrent?.handleSide || 'start'

  const flipSide = (s: SidePref): SidePref => (s === 'start' ? 'end' : s === 'end' ? 'start' : 'auto')

  if (degrees === 180) {
    const nextDoors: EditableDoorSpec[] = (sys.doors || []).map((d) => {
      const off = Math.max(0, Number(d.offset) || 0)
      const w = Math.max(300, Number(d.width) || 900)
      let wall: DoorWall = d.wall
      let newOff = off
      if (d.wall === 'left') {
        wall = 'right'
        newOff = ry > 0 ? Math.max(0, Math.round(ry - off - w)) : off
      } else if (d.wall === 'right') {
        wall = 'left'
        newOff = ry > 0 ? Math.max(0, Math.round(ry - off - w)) : off
      } else if (d.wall === 'top') {
        wall = 'bottom'
        newOff = rx > 0 ? Math.max(0, Math.round(rx - off - w)) : off
      } else {
        wall = 'top'
        newOff = rx > 0 ? Math.max(0, Math.round(rx - off - w)) : off
      }
      const curH: 'start' | 'end' = d.hingeSide ?? (d.wall === 'right' ? 'end' : 'start')
      return { ...d, wall, hingeSide: curH === 'start' ? 'end' : 'start', offset: String(newOff) }
    })

    const nextPillars: EditablePillarSpec[] = (sys.pillars || []).map((p) => {
      const px = Math.max(0, Number(p.x) || 0)
      const py = Math.max(0, Number(p.y) || 0)
      const pw = Math.max(50, Number(p.w) || 300)
      const ph = Math.max(50, Number(p.h) || 300)
      return {
        ...p,
        x: String(rx > 0 ? Math.max(0, Math.round(rx - px - pw)) : px),
        y: String(ry > 0 ? Math.max(0, Math.round(ry - py - ph)) : py),
      }
    })

    const nextPolygon =
      Array.isArray(sys.roomPolygon) && sys.roomPolygon.length >= 3
        ? sys.roomPolygon.map((pt) => ({
            x: rx > 0 ? Math.max(0, Math.round(rx - pt.x)) : pt.x,
            y: ry > 0 ? Math.max(0, Math.round(ry - pt.y)) : pt.y,
          }))
        : undefined

    return {
      ...sys,
      ...(nextPolygon ? { roomPolygon: nextPolygon } : {}),
      doors: nextDoors,
      pillars: nextPillars,
      orientationPref: effOrient,
      aisleSidePref: flipSide(effAisle),
      handleSidePref: flipSide(effHandle),
      selectedRankIdx: 0,
    }
  }

  // 90 deg Clockwise: (x, y) -> (y, rx - x)
  const nextDoors: EditableDoorSpec[] = (sys.doors || []).map((d) => {
    const off = Math.max(0, Number(d.offset) || 0)
    const w = Math.max(300, Number(d.width) || 900)
    const curHinge: 'start' | 'end' = d.hingeSide ?? (d.wall === 'right' ? 'end' : 'start')
    let wall: DoorWall = d.wall
    let newOff = off
    let nextHinge: 'start' | 'end' = curHinge
    if (d.wall === 'left') {
      wall = 'top'
      newOff = off
      nextHinge = curHinge
    } else if (d.wall === 'top') {
      wall = 'right'
      newOff = rx > 0 ? Math.max(0, Math.round(rx - off - w)) : off
      nextHinge = curHinge === 'start' ? 'end' : 'start'
    } else if (d.wall === 'right') {
      wall = 'bottom'
      newOff = off
      nextHinge = curHinge
    } else {
      wall = 'left'
      newOff = rx > 0 ? Math.max(0, Math.round(rx - off - w)) : off
      nextHinge = curHinge === 'start' ? 'end' : 'start'
    }
    return { ...d, wall, hingeSide: nextHinge, offset: String(newOff) }
  })

  const nextPillars: EditablePillarSpec[] = (sys.pillars || []).map((p) => {
    const px = Math.max(0, Number(p.x) || 0)
    const py = Math.max(0, Number(p.y) || 0)
    const pw = Math.max(50, Number(p.w) || 300)
    const ph = Math.max(50, Number(p.h) || 300)
    return {
      ...p,
      x: String(py),
      y: String(rx > 0 ? Math.max(0, Math.round(rx - px - pw)) : px),
      w: String(ph),
      h: String(pw),
    }
  })

  const nextOrient: OrientationPref = effOrient === 'horizontal' ? 'vertical' : 'horizontal'
  const nextAisle = effOrient === 'horizontal' ? effAisle : flipSide(effAisle)
  const nextHandle = effOrient === 'horizontal' ? flipSide(effHandle) : effHandle

  const nextPolygon =
    Array.isArray(sys.roomPolygon) && sys.roomPolygon.length >= 3
      ? sys.roomPolygon.map((pt) => ({
          x: Math.round(pt.y),
          y: rx > 0 ? Math.max(0, Math.round(rx - pt.x)) : Math.round(pt.x),
        }))
      : undefined

  return {
    ...sys,
    roomX: hasRoom ? String(ry) : sys.roomY,
    roomY: hasRoom ? String(rx) : sys.roomX,
    ...(nextPolygon ? { roomPolygon: nextPolygon } : {}),
    doors: nextDoors,
    pillars: nextPillars,
    orientationPref: nextOrient,
    aisleSidePref: nextAisle,
    handleSidePref: nextHandle,
    selectedRankIdx: 0,
  }
}

export function loadLocalSavedCad(orgKey: string): SavedCadSnapshot[] {
  if (typeof window === 'undefined') return []
  try {
    const raw = localStorage.getItem(`${CAD_STORE_PREFIX}${orgKey}`)
    const parsed = raw ? JSON.parse(raw) : []
    if (!Array.isArray(parsed)) return []
    return parsed
      .filter((item): item is SavedCadSnapshot => Boolean(item && typeof item === 'object'))
      .map((item) => ({
        ...item,
        systems: Array.isArray(item.systems) ? item.systems : [],
      }))
  } catch {
    return []
  }
}

export function saveLocalSavedCad(orgKey: string, items: SavedCadSnapshot[]): void {
  if (typeof window === 'undefined') return
  try {
    localStorage.setItem(`${CAD_STORE_PREFIX}${orgKey}`, JSON.stringify(items.slice(0, 100)))
  } catch {
    /* ignore quota errors */
  }
}

/**
 * Merges locally saved CAD drawings with any `summary.cad_layout` snapshots stored on server projects
 * so Workspace CAD Drawings stays synchronized across sessions and devices.
 */
export function getMergedCadDrawings(
  orgKey: string,
  projects: Project[],
  savedClients: SavedClient[] = [],
): SavedCadSnapshot[] {
  const local = loadLocalSavedCad(orgKey)
  const byId = new Map<string, SavedCadSnapshot>()
  for (const item of local) {
    byId.set(item.id, item)
  }

  for (const p of projects || []) {
    const cl = p.summary?.cad_layout
    if (!cl || !Array.isArray(cl.systems) || cl.systems.length === 0) continue
    const snapId = `qtn_${p.id}`
    const existing = byId.get(snapId)
    const dirClient =
      p.summary?.client_id ? savedClients.find((c) => c.id === p.summary.client_id) : undefined
    const clientName = String(
      cl.clientName || p.summary?.client_info?.buyer_name || p.summary?.client_name || dirClient?.name || '',
    ).trim()
    const dwgNo = String(cl.dwgNo || p.summary?.client_info?.qtn_no || p.name || '').trim()
    const drawingName = String(cl.drawingName || existing?.drawingName || p.name || dwgNo || 'CAD Drawing').trim()
    const totalBodies =
      existing?.totalBodies ||
      Number(p.summary?.total_combined_bodies || p.summary?.bodies || 0)
    const serverTime = new Date(cl.savedAt || p.updated_at || 0).getTime()
    const localTime = existing ? new Date(existing.savedAt || 0).getTime() : -1

    if (!existing || serverTime > localTime || (cl.isFinal && !existing.isFinal)) {
      byId.set(snapId, {
        id: snapId,
        title: drawingName || dwgNo || clientName || 'CAD Drawing',
        drawingName,
        qtnId: p.id,
        qtnNo: p.summary?.client_info?.qtn_no || p.name,
        clientId: p.summary?.client_id || p.summary?.client_info?.client_id,
        clientName,
        dwgNo,
        systemCount: cl.systems.length,
        totalBodies,
        systems: cl.systems,
        isFinal: Boolean(cl.isFinal || existing?.isFinal),
        finalizedAt: cl.finalizedAt || existing?.finalizedAt,
        finalizedBy: cl.finalizedBy || existing?.finalizedBy,
        savedAt: String(cl.savedAt || p.updated_at || new Date().toISOString()),
        savedBy: String(cl.savedBy || p.updated_by || p.created_by || 'Admin'),
      })
    }
  }

  return Array.from(byId.values()).sort(
    (a, b) => new Date(b.savedAt || 0).getTime() - new Date(a.savedAt || 0).getTime(),
  )
}
