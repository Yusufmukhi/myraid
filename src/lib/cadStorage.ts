import type { Project } from './api'
import type { SavedClient } from './clientDirectory'
import type { DoorSwing, DoorWall, EndUnitPref, OrientationPref, SidePref } from './cadLayoutEngine'

export interface EditableDoorSpec {
  wall: DoorWall
  swing: DoorSwing
  offset: string
  width: string
  gap: string
}

export interface CadSystemState {
  systemName: string
  roomX: string
  roomY: string
  roomH: string
  systemHeightMm: string
  topClearMm: string
  baseTrackMm: string
  totalWidthInput: string
  doors: EditableDoorSpec[]
  autoBays: boolean
  allowedBays: number[]
  manualBayWidths: string[]
  autoUnits: boolean
  includeStartSffu: boolean
  orientationPref: OrientationPref
  aisleSidePref: SidePref
  handleSidePref: SidePref
  handleDepthMm: string
  handleGapMm: string
  backGapMm: string
  sffuDepth: string
  dfmuDepth: string
  sfmuDepth: string
  endUnitPref: EndUnitPref
  manualDfmuQty: string
  compartmentsPref: string
  walkingMm: string
  trackCount: string
  trackSideOffset: string
  selectedRankIdx: number
  qtnFacesSummary?: string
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
  isFinal?: boolean
  finalizedAt?: string
  finalizedBy?: string
  savedAt: string
  savedBy: string
}

export const CAD_STORE_PREFIX = 'examcalc_saved_cad_layouts:'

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
