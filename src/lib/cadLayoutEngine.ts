/**
 * Parametric AutoCAD DXF (AC1009 / R12) Compactor Layout Solver & Generator
 * Admin/Owner CAD Studio engine for Myriad Storage System LLP.
 */

import type { Project } from './api'
import { ELEVATION_MAN_POLYS } from '../assets/cadManProfile'
import { calculateSystemBodies, detectSystemBayCount } from './calculatorCore'
import { parseAddr, type Overrides, type Workbook } from './engine'
import { extractTemplateDefaults } from './model'

export function cadSetCount(value: unknown): number {
  const qty = Math.trunc(Number(value))
  return Number.isSafeInteger(qty) && qty > 0 ? qty : 1
}

export function cadDrawingTitle(value = '') {
  return value.trim().replace(/^Q(?:TY|TN)(?=\b|\d|_)[\s:._/-]*(?:(?:NUMBER|NUM|NO)(?=\b|\d|_)[\s:._/-]*)?/i, '').trim()
}

export function cadSetSummary(systems: CompactorCadResult[]) {
  const rows = systems.map((s, i) => ({
    name: s.systemLabel?.trim() || `System ${String.fromCharCode(65 + i)}`,
    sets: cadSetCount(s.setCount), bodies: s.bodies, shelves: s.totalShelves, files: s.approxFiles, units: s.units.length,
  }))
  const total = (key: 'bodies' | 'shelves' | 'files' | 'units') =>
    rows.reduce((sum, row) => sum + row[key] * row.sets, 0)
  const multiple = rows.some(r => r.sets > 1)
  const formula = (key: 'bodies' | 'shelves' | 'files', label: string) =>
    rows.length === 1 && multiple
      ? `${rows[0][key]} ${key.toUpperCase()} x ${rows[0].sets} SETS = ${total(key)} ${label}`
      : `${total(key)} ${label}`
  return {
    rows, multiple, units: total('units'),
    bodiesText: formula('bodies', 'BODIES'),
    shelvesText: (multiple ? '' : 'TOTAL ') + formula('shelves', 'SHELVES'),
    filesText: multiple ? formula('files', 'APPROX FILES (85MM)') : `${total('files')} APPROX BOX FILE 85MM STORE IN SYSTEM`,
  }
}

export function cadScheduleRows(allPlanSystems: CompactorCadResult[]) {
  const isSharedMulti = allPlanSystems.length > 1
  const grouped = new Map<string, { sysTag: string; type: UnitType; depth: number; span: number; h: number; count: number }>()
  allPlanSystems.forEach((sCfg, sIdx) => {
    const sTag = isSharedMulti ? (sCfg.systemLabel?.trim() || `System ${String.fromCharCode(65 + sIdx)}`).replace(/^system ([a-z])$/i, 'SYS $1') + ': ' : ''
    for (const u of sCfg.units) {
      const k = `${sIdx}_${u.type}_${u.depth}`
      grouped.set(k, {
        sysTag: sTag,
        type: u.type,
        depth: u.depth,
        span: sCfg.systemSpan,
        h: sCfg.heightMm,
        count: (grouped.get(k)?.count || 0) + cadSetCount(sCfg.setCount),
      })
    }
  })
  const descMap: Record<UnitType, string> = {
    DFMU: 'DOUBLE FACE MOVABLE UNIT(DFMU)',
    DFFU: 'DOUBLE FACE FIX UNIT(DFFU)',
    'DFMU-D': 'DOUBLE FACE WITH DOOR(DFMU-D)',
    SFMU: 'SINGLE FACE MOVABLE UNIT(SFMU)',
    SFFU: 'SINGLE FACE FIX UNIT(SFFU)',
  }
  return Array.from(grouped.values(), g => ({
    desc: `${g.sysTag}${descMap[g.type] || g.type}`,
    size: `${g.h} X ${g.span} X ${g.depth}`,
    qty: String(g.count),
  }))
}

export type DoorWall = 'left' | 'right' | 'top' | 'bottom'
export type DoorSwing = 'inward' | 'double_inward' | 'outward' | 'double_outward'
export type UnitType = 'SFFU' | 'DFMU' | 'DFFU' | 'SFMU' | 'DFMU-D'
export type EndUnitPref = 'auto' | 'sfmu' | 'dual_sfmu' | 'dfmu_door' | 'dual_sffu' | 'none'
export type OrientationPref = 'auto' | 'horizontal' | 'vertical'
export type SidePref = 'auto' | 'start' | 'end'
export type AisleGapMode = 'auto' | 'end' | 'before_last'

export interface RoomVertex {
  x: number
  y: number
}

export interface DoorSpec {
  wall: DoorWall
  offset: number
  width: number
  swing: DoorSwing
  hingeSide?: 'start' | 'end'
  gap: number
}

export interface PillarSpec {
  x: number
  y: number
  w: number
  h: number
  label?: string
}

export interface RoomZoneRect {
  x: number
  y: number
  w: number
  h: number
}

export function getDxfRoomOrigin(roomWidthX: number, roomLengthY: number, viewOffsets?: CadViewOffsets): { rx1: number; ry1: number } {
  const widePlan = roomWidthX > 5200 && roomLengthY < 3200
  const rx1 = 1850 + Math.round(viewOffsets?.plan?.dx ?? 0)
  const ry1 = (widePlan ? Math.max(7600, 10800 - roomLengthY) : 2850) + Math.round(viewOffsets?.plan?.dy ?? 0)
  return { rx1, ry1 }
}

export function computePillarZonePresets(
  roomX: number,
  roomY: number,
  pillar?: PillarSpec,
  padMm = 10,
): { left: RoomZoneRect; right: RoomZoneRect; below: RoomZoneRect; above: RoomZoneRect } | null {
  if (!pillar || roomX <= 0 || roomY <= 0) return null
  const px1 = Math.max(0, pillar.x)
  const py1 = Math.max(0, pillar.y)
  const px2 = Math.min(roomX, pillar.x + pillar.w)
  const py2 = Math.min(roomY, pillar.y + pillar.h)
  return {
    left: { x: 0, y: 0, w: Math.max(900, Math.round(px1 - padMm)), h: roomY },
    right: { x: Math.min(roomX - 900, Math.round(px2 + padMm)), y: 0, w: Math.max(900, Math.round(roomX - (px2 + padMm))), h: roomY },
    below: { x: 0, y: 0, w: roomX, h: Math.max(900, Math.round(py1 - padMm)) },
    above: { x: 0, y: Math.min(roomY - 900, Math.round(py2 + padMm)), w: roomX, h: Math.max(900, Math.round(roomY - (py2 + padMm))) },
  }
}

/**
 * Finds the largest clean empty rectangle inside (roomX x roomY) that avoids already-occupied
 * system zones, structural pillars, and optional door swing zones.
 */
export function findLargestRemainingRoomRect(
  roomX: number,
  roomY: number,
  occupiedZones: RoomZoneRect[],
  pillars: PillarSpec[] = [],
  doors: DoorSpec[] = [],
  roomPolygon?: RoomVertex[],
): RoomZoneRect | null {
  if (roomX < 400 || roomY < 400) return null
  const cleanPoly = normalizeRoomPolygon(roomPolygon)
  const makeObstacles = (gapMm: number, pilPad: number) => {
    const obs: Array<{ x1: number; y1: number; x2: number; y2: number }> = []
    for (const z of occupiedZones) {
      if (z.w <= 0 || z.h <= 0) continue
      obs.push({
        x1: Math.max(0, z.x - gapMm),
        y1: Math.max(0, z.y - gapMm),
        x2: Math.min(roomX, z.x + z.w + gapMm),
        y2: Math.min(roomY, z.y + z.h + gapMm),
      })
    }
    for (const p of pillars) {
      if (p.w <= 0 || p.h <= 0) continue
      obs.push({
        x1: Math.max(0, p.x - pilPad),
        y1: Math.max(0, p.y - pilPad),
        x2: Math.min(roomX, p.x + p.w + pilPad),
        y2: Math.min(roomY, p.y + p.h + pilPad),
      })
    }
    for (const d of doors) {
      const z = getDoorSwingZone(d, roomX, roomY)
      if (z.x2 > z.x1 && z.y2 > z.y1) obs.push(z)
    }
    return obs
  }

  for (const [minShort, minLong, gaps] of [
    [1100, 1100, [[800, 50], [300, 50], [50, 0], [10, 0]] as const],
    [480, 1000, [[50, 0], [10, 0]] as const],
  ] as const) {
    for (const [gapMm, pilPad] of gaps) {
      const obs = makeObstacles(gapMm, pilPad)
      const xs = Array.from(
        new Set([0, roomX, ...(cleanPoly ? cleanPoly.map((v) => v.x) : []), ...obs.flatMap((o) => [o.x1, o.x2])]),
      )
        .map((v) => Math.max(0, Math.min(roomX, Math.round(v))))
        .sort((a, b) => a - b)
      const ys = Array.from(
        new Set([0, roomY, ...(cleanPoly ? cleanPoly.map((v) => v.y) : []), ...obs.flatMap((o) => [o.y1, o.y2])]),
      )
        .map((v) => Math.max(0, Math.min(roomY, Math.round(v))))
        .sort((a, b) => a - b)

      let best: { rect: RoomZoneRect; area: number } | null = null
      for (let i = 0; i < xs.length; i++) {
        for (let j = i + 1; j < xs.length; j++) {
          const w = xs[j] - xs[i]
          if (w < minShort) continue
          for (let a = 0; a < ys.length; a++) {
            for (let b = a + 1; b < ys.length; b++) {
              const h = ys[b] - ys[a]
              if (h < minShort || Math.max(w, h) < minLong) continue
              const x1 = xs[i]
              const x2 = xs[j]
              const y1 = ys[a]
              const y2 = ys[b]
              const blocked = obs.some((o) => x1 < o.x2 - 2 && x2 > o.x1 + 2 && y1 < o.y2 - 2 && y2 > o.y1 + 2)
              if (blocked) continue
              if (cleanPoly && !isRectInsideRoomPolygon(x1 + 2, y1 + 2, x2 - 2, y2 - 2, cleanPoly)) continue
              const area = w * h
              if (!best || area > best.area) best = { rect: { x: x1, y: y1, w, h }, area }
            }
          }
        }
      }
      if (best) return best.rect
    }
  }
  return null
}

/**
 * Slices a dragged/entered RoomZoneRect cleanly clear of already-placed peer systems inside
 * the same room so two compactor systems never overlap each other.
 */
export function trimZoneClearOfObstacles(
  draft: RoomZoneRect,
  roomX: number,
  roomY: number,
  occupiedZones: RoomZoneRect[],
  gapMm = 50,
): RoomZoneRect | null {
  const dx1 = Math.max(0, Math.min(roomX, Math.round(draft.x)))
  const dy1 = Math.max(0, Math.min(roomY, Math.round(draft.y)))
  const dx2 = Math.max(0, Math.min(roomX, Math.round(draft.x + draft.w)))
  const dy2 = Math.max(0, Math.min(roomY, Math.round(draft.y + draft.h)))
  if (Math.min(dx2 - dx1, dy2 - dy1) < 280 || Math.max(dx2 - dx1, dy2 - dy1) < 800) return null

  let candidates: RoomZoneRect[] = [{ x: dx1, y: dy1, w: dx2 - dx1, h: dy2 - dy1 }]
  for (const oz of occupiedZones) {
    if (oz.w <= 0 || oz.h <= 0) continue
    const ox1 = Math.max(0, oz.x - gapMm)
    const oy1 = Math.max(0, oz.y - gapMm)
    const ox2 = Math.min(roomX, oz.x + oz.w + gapMm)
    const oy2 = Math.min(roomY, oz.y + oz.h + gapMm)
    const nextCands: RoomZoneRect[] = []
    for (const c of candidates) {
      const cx2 = c.x + c.w
      const cy2 = c.y + c.h
      const overlaps = c.x < ox2 - 2 && cx2 > ox1 + 2 && c.y < oy2 - 2 && cy2 > oy1 + 2
      if (!overlaps) {
        nextCands.push(c)
        continue
      }
      if (ox1 - c.x >= 800) nextCands.push({ x: c.x, y: c.y, w: Math.round(ox1 - c.x), h: c.h })
      if (cx2 - ox2 >= 800) nextCands.push({ x: Math.round(ox2), y: c.y, w: Math.round(cx2 - ox2), h: c.h })
      if (oy1 - c.y >= 800) nextCands.push({ x: c.x, y: c.y, w: c.w, h: Math.round(oy1 - c.y) })
      if (cy2 - oy2 >= 800) nextCands.push({ x: c.x, y: Math.round(oy2), w: c.w, h: Math.round(cy2 - oy2) })
    }
    candidates = nextCands
  }
  candidates.sort((a, b) => b.w * b.h - a.w * a.h)
  return candidates[0] || null
}

/**
 * Checks pairwise bounding-box intersections across ALL placed compactor systems sharing the same room.
 * Guarantees two systems are flagged immediately if units or handles ever overlap each other.
 */
export function checkSharedRoomSystemOverlaps(
  results: Array<{ label: string; result?: CompactorCadResult | null }>,
): Record<number, string[]> {
  const out: Record<number, string[]> = {}
  const boxes = results.map((item, idx) => {
    const r = item.result
    if (!r || r.zoneUnplaced || r.positionedUnits.length === 0) return null
    const ux1 = Math.min(...r.positionedUnits.map((u) => u.x1))
    const uy1 = Math.min(...r.positionedUnits.map((u) => u.y1))
    const ux2 = Math.max(...r.positionedUnits.map((u) => u.x2))
    const uy2 = Math.max(...r.positionedUnits.map((u) => u.y2))
    return { idx, label: item.label || r.systemLabel || `System ${String.fromCharCode(65 + idx)}`, x1: ux1, y1: uy1, x2: ux2, y2: uy2 }
  })

  for (let i = 0; i < boxes.length; i++) {
    const a = boxes[i]
    if (!a) continue
    for (let j = i + 1; j < boxes.length; j++) {
      const b = boxes[j]
      if (!b) continue
      const ix1 = Math.max(a.x1, b.x1)
      const iy1 = Math.max(a.y1, b.y1)
      const ix2 = Math.min(a.x2, b.x2)
      const iy2 = Math.min(a.y2, b.y2)
      if (ix2 - ix1 > 5 && iy2 - iy1 > 5) {
        const msgA = `Overlaps ${b.label} (${Math.round(ix2 - ix1)}×${Math.round(iy2 - iy1)} mm)`
        const msgB = `Overlaps ${a.label} (${Math.round(ix2 - ix1)}×${Math.round(iy2 - iy1)} mm)`
        out[i] = [...(out[i] || []), msgA]
        out[j] = [...(out[j] || []), msgB]
      }
    }
  }
  return out
}

export interface CompactorUnitSpec {
  label: string
  type: UnitType
  depth: number
  faces: number
  faceDepths?: number[]
}

export interface PositionedUnitBox {
  x1: number
  y1: number
  x2: number
  y2: number
  unit: CompactorUnitSpec
  label: string
  type: UnitType
  depth: number
}

export interface AisleBox {
  x1: number
  y1: number
  x2: number
  y2: number
  width: number
}

export interface CompactorCadParams {
  roomX: number
  roomY: number
  roomH: number
  roomPolygon?: RoomVertex[]
  zoneRect?: RoomZoneRect
  zoneUnplaced?: boolean
  doors: DoorSpec[]
  pillars?: PillarSpec[]
  otherSystemBoxes?: PillarSpec[]
  allowedBays: number[]
  autoBays: boolean
  manualBayWidths: number[]
  autoUnits: boolean
  orientationPref: OrientationPref
  aisleSidePref: SidePref
  aisleGapMode?: AisleGapMode
  splitParts?: number
  splitAtPillarAsDffu?: boolean
  usePostPillarSpace?: boolean
  maxBaysPref?: number
  handleSidePref: SidePref
  handleGapMm: number
  backGapMm: number
  sffuDepth: number
  dfmuDepth: number
  sfmuDepth?: number
  unitFaceDepths?: Record<string, { f1?: number; f2?: number }>
  unitTextSizes?: Record<string, number>
  planLabelSizeMm?: number
  includeStartSffu?: boolean
  endUnitPref: EndUnitPref
  manualDfmuQty: number
  compartmentsPref: 'auto' | number
  walkingMm: number
  trackCount: number
  trackSideOffset: number
  trackBarWidthMm?: number
  trackLengthExtraMm?: number
  dashedElevation?: boolean
  systemHeightMm?: number
  topClearMm?: number
  baseTrackMm?: number
  handleDepthMm?: number
  handleAfterMm?: number
  systemLabel?: string
  setCount?: number
  clientName: string
  dwgNo: string
  drawingName?: string
  sketchEntities?: CadSketchEntity[]
  extraNotes?: string[]
  viewOffsets?: CadViewOffsets
  tableOverrides?: CadTableOverrides
}

export interface CadViewOffsetXY {
  dx: number
  dy: number
}

export interface CadSheetBorderRect {
  x1: number
  y1: number
  x2: number
  y2: number
}

export interface CadViewOffsets {
  plan?: CadViewOffsetXY
  elev?: CadViewOffsetXY
  iso?: CadViewOffsetXY
  boxFile?: CadViewOffsetXY
  table?: CadViewOffsetXY
  sheet?: CadSheetBorderRect
}

export interface CadTableRowOverride {
  description?: string
  size?: string
  qty?: string
}

export interface CadTableOverrides {
  headerNote?: string
  rowOverrides?: Record<number, CadTableRowOverride>
  extraRows?: Array<{ description: string; size: string; qty: string }>
  footerLeft?: string
  bodiesText?: string
  shelvesText?: string
  techSpecsText?: string
  importantNotesText?: string
  companyName?: string
  companyAddress?: string
  projectText?: string
}

export type CadSketchEntity =
  | { id: string; kind: 'line'; x1: number; y1: number; x2: number; y2: number; color: number; dashed?: boolean }
  | { id: string; kind: 'rect'; x1: number; y1: number; x2: number; y2: number; color: number; dashed?: boolean }
  | { id: string; kind: 'circle'; cx: number; cy: number; r: number; color: number; dashed?: boolean }
  | { id: string; kind: 'text'; x: number; y: number; text: string; height: number; color: number }
  | { id: string; kind: 'dim'; x1: number; y1: number; x2: number; y2: number; offsetMm?: number; color: number }

export interface CadValidationItem {
  key: 'room_width' | 'room_length' | 'room_height' | 'slanted_wall' | 'doors' | 'pillars' | 'system_overlap' | 'handle_side' | 'aisle' | 'bays' | 'compartments' | 'tracks'
  label: string
  status: 'ok' | 'warn' | 'error'
  message: string
}

export interface CompactorCadResult {
  optionTitle: string
  systemLabel?: string
  setCount?: number
  topClearMm: number
  baseTrackMm: number
  handleDepthMm: number
  handleAfterMm: number
  backGapMm?: number
  orientation: 'horizontal' | 'vertical'
  endTypeMode: Exclude<EndUnitPref, 'auto'>
  aisleSide: 'start' | 'end'
  aisleGapMode: 'end' | 'before_last'
  splitParts: number
  splitAtPillarAsDffu: boolean
  usePostPillarSpace: boolean
  handleSide: 'start' | 'end'
  handleClearMm: number
  clientName: string
  projectName: string
  date: string
  drawingNo: string
  drawingName?: string
  roomWidthX: number
  roomLengthY: number
  roomHeightH: number
  roomPolygon?: RoomVertex[]
  zoneRect?: RoomZoneRect
  zoneUnplaced?: boolean
  hasRoom: boolean
  hasRoomHeight: boolean
  bayWidths: number[]
  systemSpan: number
  bayStartOffset: number
  maxAvailableBaySpanMm?: number
  compartments: number
  heightMm: number
  bodyHeightMm: number
  baseHeightMm: number
  trackHeightMm: number
  compartmentPitchMm: number
  aisleWidthMm: number
  walkingMinMm: number
  dfmuCount: number
  units: CompactorUnitSpec[]
  positionedUnits: PositionedUnitBox[]
  aisleBox: AisleBox
  aisleBoxes: AisleBox[]
  blockZones?: Array<{ depthStart: number; depthEnd: number; bayStart: number; baySpan: number; label?: string }>
  totalFaces: number
  bodies: number
  totalShelves: number
  approxFiles: number
  doors: DoorSpec[]
  pillars: PillarSpec[]
  clashes: string[]
  validations: CadValidationItem[]
  recommendedHandleSide?: 'start' | 'end' | null
  trackCount: number
  trackSideOffset: number
  trackBarWidthMm?: number
  trackLengthExtraMm?: number
  dashedElevation?: boolean
  trackOffsets: number[]
  unitTextSizes?: Record<string, number>
  planLabelSizeMm?: number
  sketchEntities?: CadSketchEntity[]
  extraNotes?: string[]
  viewOffsets?: CadViewOffsets
  tableOverrides?: CadTableOverrides
}

export interface DxfEntity {
  isometric?: boolean
  type: 'LINE' | 'CIRCLE' | 'ARC' | 'SOLID' | 'TEXT' | 'POLYLINE'
  layer: string
  color: number
  ltype?: string
  pts: Array<[number, number]>
  closed?: boolean
  x1?: number
  y1?: number
  x2?: number
  y2?: number
  x3?: number
  y3?: number
  h?: number
  a1?: number
  a2?: number
  str?: string
  hAlign?: number
}

// Keep the emblem on the drawing side of the sheet, anchored in drawing coordinates.
export function cadWatermarkRect(entities: DxfEntity[]) {
  const border = entities.find(e => e.layer === 'BORDER' && e.pts.length === 4)
  if (!border) return null
  const xs = border.pts.map(p => p[0])
  const ys = border.pts.map(p => p[1])
  const left = Math.min(...xs)
  const top = Math.max(...ys)
  const span = top - Math.min(...ys)
  const table = entities.find(e => e.layer === 'TABLE' && e.pts.length === 4)
  const right = table ? Math.min(...table.pts.map(p => p[0])) : Math.max(...xs)
  const aspect = 256 / 273
  const height = Math.min(span * 0.86, (right - left) * 0.88 / aspect)
  if (height <= 0) return null
  const width = height * aspect
  return { left: (left + right - width) / 2, top: top - (span - height) / 2, width, height, opacity: 0.1 }
}

export interface ParsedDxf {
  entities: DxfEntity[]
  layers: string[]
}

export const ACI_DARK: Record<number, string> = {
  1: '#ff4d4d',
  2: '#facc15',
  3: '#22c55e',
  4: '#22d3ee',
  5: '#60a5fa',
  6: '#e879f9',
  7: '#f8fafc',
  8: '#94a3b8',
  9: '#64748b',
  23: '#f5a88e',
  30: '#f97316',
  252: '#475569',
}

export const ACI_LIGHT: Record<number, string> = {
  1: '#dc0000',
  2: '#b45309',
  3: '#127334',
  4: '#0891b2',
  5: '#0000cc',
  6: '#a21caf',
  7: '#000000',
  8: '#475569',
  9: '#334155',
  23: '#f39c82',
  30: '#f15a24',
  252: '#cbd5e1',
}

export function filesPerShelfForBay(bayW: number): number {
  return Math.max(1, Math.floor((bayW - 25) / 85))
}

export function computeTrackPositions(systemSpan: number, trackCount = 2, sideOffset = 400): number[] {
  const count = Math.max(2, trackCount)
  // Keep at least ~300mm track spread on 1-bay systems so default 400mm edge offset stays realistic (>=250mm spacing)
  const minSpread = Math.max(300, (count - 1) * 260)
  const maxSafeSide = Math.max(100, Math.floor((systemSpan - minSpread) / 2))
  const safeSide = Math.min(Math.max(100, sideOffset), maxSafeSide)
  const first = safeSide
  const last = Math.max(first + 100, systemSpan - safeSide)
  const out: number[] = []
  for (let i = 0; i < count; i++) {
    out.push(Math.round(first + ((last - first) * i) / (count - 1)))
  }
  return out
}

export function getDoorSwingDepth(door: DoorSpec): number {
  const w = Math.max(500, door.width)
  if (door.swing === 'inward') return w
  if (door.swing === 'double_inward') return Math.ceil(w * 0.5)
  return 0
}

export function getDoorClearDepth(door: DoorSpec): number {
  return getDoorSwingDepth(door) + Math.max(0, Number(door.gap) || 0)
}

export function getDoorSwingZone(door: DoorSpec, roomX: number, roomY: number) {
  const w = Math.max(500, door.width)
  const off = Math.max(0, door.offset)
  const gap = Math.max(0, Number(door.gap) || 0)
  const dDepth = getDoorSwingDepth(door) + gap
  if (door.wall === 'left') return { x1: 0, y1: Math.max(0, off - gap), x2: dDepth, y2: Math.min(roomY, off + w + gap) }
  if (door.wall === 'right') return { x1: roomX - dDepth, y1: Math.max(0, off - gap), x2: roomX, y2: Math.min(roomY, off + w + gap) }
  if (door.wall === 'top') return { x1: Math.max(0, off - gap), y1: roomY - dDepth, x2: Math.min(roomX, off + w + gap), y2: roomY }
  return { x1: Math.max(0, off - gap), y1: 0, x2: Math.min(roomX, off + w + gap), y2: dDepth }
}

function orient2d(ax: number, ay: number, bx: number, by: number, cx: number, cy: number): number {
  return (bx - ax) * (cy - ay) - (by - ay) * (cx - ax)
}

/**
 * Validates and normalizes an optional arbitrary 2D room boundary polygon into
 * clean CCW winding order so outward wall normals always point exterior to the room.
 */
export function normalizeRoomPolygon(poly?: RoomVertex[]): RoomVertex[] | undefined {
  if (!Array.isArray(poly) || poly.length < 3) return undefined
  const pts: RoomVertex[] = []
  for (const raw of poly) {
    const x = Math.round(Number(raw?.x))
    const y = Math.round(Number(raw?.y))
    if (!Number.isFinite(x) || !Number.isFinite(y)) continue
    const prev = pts[pts.length - 1]
    if (!prev || Math.hypot(x - prev.x, y - prev.y) > 5) {
      pts.push({ x, y })
    }
  }
  if (pts.length >= 2 && Math.hypot(pts[0].x - pts[pts.length - 1].x, pts[0].y - pts[pts.length - 1].y) <= 5) {
    pts.pop()
  }
  if (pts.length < 3) return undefined
  let area2 = 0
  for (let i = 0; i < pts.length; i++) {
    const p1 = pts[i]
    const p2 = pts[(i + 1) % pts.length]
    area2 += p1.x * p2.y - p2.x * p1.y
  }
  if (Math.abs(area2) < 1000) return undefined
  return area2 < 0 ? [...pts].reverse() : pts
}

export function pointInRoomPolygon(px: number, py: number, poly: RoomVertex[], eps = 3): boolean {
  const n = poly.length
  if (n < 3) return false
  for (let i = 0; i < n; i++) {
    const a = poly[i]
    const b = poly[(i + 1) % n]
    const dx = b.x - a.x
    const dy = b.y - a.y
    const lenSq = dx * dx + dy * dy
    if (lenSq > 0) {
      const t = Math.max(0, Math.min(1, ((px - a.x) * dx + (py - a.y) * dy) / lenSq))
      const projX = a.x + t * dx
      const projY = a.y + t * dy
      if (Math.hypot(px - projX, py - projY) <= eps) return true
    }
  }
  let inside = false
  for (let i = 0, j = n - 1; i < n; j = i++) {
    const xi = poly[i].x
    const yi = poly[i].y
    const xj = poly[j].x
    const yj = poly[j].y
    const intersect = yi > py !== yj > py && px < ((xj - xi) * (py - yi)) / (yj - yi) + xi
    if (intersect) inside = !inside
  }
  return inside
}

function segmentsCrossStrict(a1: RoomVertex, a2: RoomVertex, b1: RoomVertex, b2: RoomVertex, eps = 3): boolean {
  if (
    Math.max(a1.x, a2.x) <= Math.min(b1.x, b2.x) + eps ||
    Math.max(b1.x, b2.x) <= Math.min(a1.x, a2.x) + eps ||
    Math.max(a1.y, a2.y) <= Math.min(b1.y, b2.y) + eps ||
    Math.max(b1.y, b2.y) <= Math.min(a1.y, a2.y) + eps
  ) {
    return false
  }
  const o1 = orient2d(a1.x, a1.y, a2.x, a2.y, b1.x, b1.y)
  const o2 = orient2d(a1.x, a1.y, a2.x, a2.y, b2.x, b2.y)
  const o3 = orient2d(b1.x, b1.y, b2.x, b2.y, a1.x, a1.y)
  const o4 = orient2d(b1.x, b1.y, b2.x, b2.y, a2.x, a2.y)
  return o1 * o2 < 0 && o3 * o4 < 0
}

/**
 * Checks whether an axis-aligned rectangle [x1..x2, y1..y2] fits strictly inside a room polygon
 * (handles sloped diagonal ceilings, corner chamfers, and inward L/stepped notches).
 */
export function isRectInsideRoomPolygon(x1: number, y1: number, x2: number, y2: number, poly: RoomVertex[]): boolean {
  if (x2 <= x1 || y2 <= y1 || poly.length < 3) return false
  const mx = (x1 + x2) * 0.5
  const my = (y1 + y2) * 0.5
  const probes: Array<[number, number]> = [
    [x1, y1],
    [x2, y1],
    [x2, y2],
    [x1, y2],
    [mx, y1],
    [mx, y2],
    [x1, my],
    [x2, my],
    [mx, my],
  ]
  for (const [px, py] of probes) {
    if (!pointInRoomPolygon(px, py, poly, 3)) return false
  }
  const eps = 4
  for (const v of poly) {
    if (v.x > x1 + eps && v.x < x2 - eps && v.y > y1 + eps && v.y < y2 - eps) return false
  }
  const boxEdges: Array<[RoomVertex, RoomVertex]> = [
    [{ x: x1, y: y1 }, { x: x2, y: y1 }],
    [{ x: x2, y: y1 }, { x: x2, y: y2 }],
    [{ x: x2, y: y2 }, { x: x1, y: y2 }],
    [{ x: x1, y: y2 }, { x: x1, y: y1 }],
  ]
  for (let i = 0; i < poly.length; i++) {
    const p1 = poly[i]
    const p2 = poly[(i + 1) % poly.length]
    for (const [e1, e2] of boxEdges) {
      if (segmentsCrossStrict(p1, p2, e1, e2)) return false
    }
  }
  return true
}

function getPolygonVerticalSpanAtX(poly: RoomVertex[], x: number): [number, number] | null {
  const ys: number[] = []
  for (let i = 0; i < poly.length; i++) {
    const a = poly[i]
    const b = poly[(i + 1) % poly.length]
    if (Math.abs(a.x - b.x) < 1) {
      if (Math.abs(a.x - x) <= 2) {
        ys.push(a.y, b.y)
      }
      continue
    }
    const minX = Math.min(a.x, b.x)
    const maxX = Math.max(a.x, b.x)
    if (x >= minX - 1 && x <= maxX + 1) {
      const t = Math.max(0, Math.min(1, (x - a.x) / (b.x - a.x)))
      ys.push(a.y + t * (b.y - a.y))
    }
  }
  if (ys.length < 2) return null
  return [Math.round(Math.min(...ys)), Math.round(Math.max(...ys))]
}

/**
 * Generates maximal axis-aligned clear candidate sub-zones strictly inside a sloped/polygonal room
 * (ignoring narrow cutouts/slope wings) while clearing door swing zones & pillars.
 */
export function findLargestClearPolygonRects(
  roomX: number,
  roomY: number,
  poly: RoomVertex[],
  pillars: PillarSpec[] = [],
  doors: DoorSpec[] = [],
  otherBoxes: PillarSpec[] = [],
): RoomZoneRect[] {
  const xs = new Set<number>([0, roomX])
  for (const v of poly) xs.add(Math.max(0, Math.min(roomX, Math.round(v.x))))
  for (const p of [...pillars, ...otherBoxes]) {
    if (p.w <= 0 || p.h <= 0) continue
    xs.add(Math.max(0, Math.round(p.x)))
    xs.add(Math.min(roomX, Math.round(p.x + p.w)))
  }
  for (const d of doors) {
    const clearD = getDoorClearDepth(d)
    if (clearD > 0) {
      const z = getDoorSwingZone(d, roomX, roomY)
      xs.add(Math.max(0, Math.round(z.x1)))
      xs.add(Math.min(roomX, Math.round(z.x2)))
    }
  }
  for (const frac of [0.35, 0.5, 0.65, 0.78, 0.88]) xs.add(Math.round(roomX * frac))

  const xList = Array.from(xs).sort((a, b) => a - b)
  const yCandidates = new Set<number>([0, roomY])
  for (const v of poly) yCandidates.add(Math.max(0, Math.min(roomY, Math.round(v.y))))
  for (const p of [...pillars, ...otherBoxes]) {
    if (p.w <= 0 || p.h <= 0) continue
    yCandidates.add(Math.max(0, Math.round(p.y)))
    yCandidates.add(Math.min(roomY, Math.round(p.y + p.h)))
  }
  for (const d of doors) {
    const clearD = getDoorClearDepth(d)
    if (clearD > 0) {
      const z = getDoorSwingZone(d, roomX, roomY)
      yCandidates.add(Math.max(0, Math.round(z.y1)))
      yCandidates.add(Math.min(roomY, Math.round(z.y2)))
    }
  }

  const obstacles: Array<{ x1: number; y1: number; x2: number; y2: number }> = [
    ...pillars.filter((p) => p.w > 0 && p.h > 0).map((p) => ({ x1: p.x, y1: p.y, x2: p.x + p.w, y2: p.y + p.h })),
    ...otherBoxes.filter((p) => p.w > 0 && p.h > 0).map((p) => ({ x1: p.x, y1: p.y, x2: p.x + p.w, y2: p.y + p.h })),
    ...doors.filter((d) => getDoorClearDepth(d) > 0).map((d) => getDoorSwingZone(d, roomX, roomY)),
  ]

  const found: RoomZoneRect[] = []
  const seen = new Set<string>()
  for (let i = 0; i < xList.length; i++) {
    for (let j = i + 1; j < xList.length; j++) {
      const x1 = xList[i]
      const x2 = xList[j]
      if (x2 - x1 < 1400) continue
      const ySamps = [x1 + 10, (x1 + x2) * 0.5, x2 - 10]
      let minTop = roomY
      let maxBot = 0
      let validSpan = true
      for (const sx of ySamps) {
        const sp = getPolygonVerticalSpanAtX(poly, sx)
        if (!sp) {
          validSpan = false
          break
        }
        maxBot = Math.max(maxBot, sp[0])
        minTop = Math.min(minTop, sp[1])
      }
      if (!validSpan) continue
      for (const v of poly) {
        if (v.x > x1 + 5 && v.x < x2 - 5) {
          const sp = getPolygonVerticalSpanAtX(poly, v.x)
          if (sp) {
            maxBot = Math.max(maxBot, sp[0])
            minTop = Math.min(minTop, sp[1])
          }
        }
      }
      const ysHere = Array.from(new Set([maxBot, minTop, ...Array.from(yCandidates).filter((y) => y >= maxBot && y <= minTop)])).sort((a, b) => a - b)
      for (let yi = 0; yi < ysHere.length; yi++) {
        for (let yj = yi + 1; yj < ysHere.length; yj++) {
          const y1 = ysHere[yi]
          const y2 = ysHere[yj]
          if (y2 - y1 < 1400) continue
          const box = { x1: x1 + 2, y1: y1 + 2, x2: x2 - 2, y2: y2 - 2 }
          if (obstacles.some((ob) => rectsOverlap(box, ob))) continue
          if (!isRectInsideRoomPolygon(box.x1, box.y1, box.x2, box.y2, poly)) continue
          const zr: RoomZoneRect = { x: Math.round(x1), y: Math.round(y1), w: Math.round(x2 - x1), h: Math.round(y2 - y1) }
          const k = `${zr.x}|${zr.y}|${zr.w}|${zr.h}`
          if (!seen.has(k)) {
            seen.add(k)
            found.push(zr)
          }
        }
      }
    }
  }
  found.sort((a, b) => b.w * b.h - a.w * a.h)
  const picked: RoomZoneRect[] = []
  for (const r of found) {
    const dup = picked.some(
      (p) => Math.abs(p.x - r.x) <= 250 && Math.abs(p.y - r.y) <= 250 && Math.abs(p.w - r.w) <= 350 && Math.abs(p.h - r.h) <= 350,
    )
    if (!dup) picked.push(r)
    if (picked.length >= 6) break
  }
  return picked
}

function rectsOverlap(a: { x1: number; y1: number; x2: number; y2: number }, b: { x1: number; y1: number; x2: number; y2: number }): boolean {
  const eps = 2
  return a.x1 + eps < b.x2 && a.x2 - eps > b.x1 && a.y1 + eps < b.y2 && a.y2 - eps > b.y1
}

function checkAllDoorCollisions(
  roomX: number,
  roomY: number,
  unitRects: Array<{ x1: number; y1: number; x2: number; y2: number; label: string }>,
  doors: DoorSpec[],
  pillars: PillarSpec[] = [],
  trackRects: Array<{ x1: number; y1: number; x2: number; y2: number; label: string }> = [],
): string[] {
  const clashes: string[] = []
  for (let i = 0; i < doors.length; i++) {
    const d = doors[i]
    if (getDoorClearDepth(d) <= 0) continue
    const z = getDoorSwingZone(d, roomX, roomY)
    for (const r of unitRects) {
      if (rectsOverlap(z, r)) {
        clashes.push(`Door ${i + 1} (${d.wall}, ${d.width} mm + ${Number(d.gap) || 0} mm gap) interferes with ${r.label}!`)
        break
      }
    }
  }
  const pillarTargets = [...unitRects, ...trackRects]
  for (let i = 0; i < pillars.length; i++) {
    const p = pillars[i]
    if (p.w <= 0 || p.h <= 0) continue
    const pz = { x1: p.x, y1: p.y, x2: p.x + p.w, y2: p.y + p.h }
    for (const r of pillarTargets) {
      if (rectsOverlap(pz, r)) {
        clashes.push(`Pillar ${p.label || `P${i + 1}`} (${p.w}×${p.h}) interferes with ${r.label}!`)
        break
      }
    }
  }
  return clashes
}

export function enumerateBayCombinations(maxBodySpan: number, allowedBays: number[], maxBays = 16) {
  const results: Array<{ bayWidths: number[]; span: number; filesPerShelfRow: number; distinctCount: number; isPure915: boolean }> = []
  const sizes = [...allowedBays].sort((a, b) => b - a)
  if (sizes.length === 0) sizes.push(915)
  const safeMaxBays = Math.max(1, Math.min(16, Math.round(maxBays || 16)))
  const has1170 = sizes.includes(1170) ? Math.min(safeMaxBays, Math.floor(maxBodySpan / 1170)) : 0
  const has915 = sizes.includes(915) ? Math.min(safeMaxBays, Math.floor(maxBodySpan / 915)) : 0
  const has750 = sizes.includes(750) ? Math.min(safeMaxBays, Math.floor(maxBodySpan / 750)) : 0
  for (let c1 = 0; c1 <= has1170; c1++) {
    for (let c2 = 0; c2 <= has915; c2++) {
      for (let c3 = 0; c3 <= has750; c3++) {
        const totalBays = c1 + c2 + c3
        if (totalBays < 1 || totalBays > safeMaxBays) continue
        const span = c1 * 1170 + c2 * 915 + c3 * 750
        if (span > maxBodySpan) continue
        const arr = [...Array(c1).fill(1170), ...Array(c2).fill(915), ...Array(c3).fill(750)]
        const distinctCount = (c1 > 0 ? 1 : 0) + (c2 > 0 ? 1 : 0) + (c3 > 0 ? 1 : 0)
        results.push({
          bayWidths: arr,
          span,
          filesPerShelfRow: c1 * filesPerShelfForBay(1170) + c2 * filesPerShelfForBay(915) + c3 * filesPerShelfForBay(750),
          distinctCount,
          isPure915: c2 === totalBays,
        })
      }
    }
  }
  results.sort(
    (a, b) =>
      b.filesPerShelfRow - a.filesPerShelfRow ||
      b.span - a.span ||
      a.distinctCount - b.distinctCount ||
      (b.isPure915 ? 1 : 0) - (a.isPure915 ? 1 : 0),
  )
  return results
}

export interface BayScenarioOption {
  bayWidths: number[]
  span: number
  bayCount: number
  diffMm: number
  filesPerShelfRow: number
  label: string
}

/**
 * Finds the best possible bay-width breakdown scenarios from standard widths (1170, 915, 750 mm)
 * for any given Total System Width, optionally preferring a target bay count.
 */
export interface BayCountFitResult {
  ok: boolean
  bayWidths: number[]
  span: number
  minPossibleSpan: number
  maxFittingBays: number
  error?: string
}

/**
 * Splits a target width into an exact `bayCount` using allowed standard bay sizes (1170 / 915 / 750).
 * Returns `ok: false` with a clear error message if `bayCount` cannot fit within `targetWidthMm`.
 */
export function solveBaysForCountAndWidth(
  bayCount: number,
  targetWidthMm: number,
  allowedBays: number[] = [1170, 915, 750],
): BayCountFitResult {
  const count = Math.max(1, Math.min(16, Math.round(bayCount || 1)))
  const validSizes = [...(allowedBays.length > 0 ? allowedBays : [1170, 915, 750])]
    .filter((n) => Number.isFinite(n) && n > 0)
    .sort((a, b) => b - a)
  const sizes = validSizes.length > 0 ? validSizes : [1170, 915, 750]
  const minBay = Math.min(...sizes)
  const minPossibleSpan = count * minBay
  const limit = Math.max(0, Math.round(targetWidthMm || 0))
  const maxFittingBays = limit > 0 ? Math.floor(limit / minBay) : count

  if (limit <= 0) {
    const defSize = sizes.includes(915) ? 915 : minBay
    const fallback = Array.from({ length: count }, () => defSize)
    return {
      ok: true,
      bayWidths: fallback,
      span: count * defSize,
      minPossibleSpan,
      maxFittingBays: count,
    }
  }

  if (minPossibleSpan > limit) {
    return {
      ok: false,
      bayWidths: [],
      span: 0,
      minPossibleSpan,
      maxFittingBays,
      error: `${count} bays require at least ${minPossibleSpan} mm (${count} × ${minBay} mm), which exceeds width ${limit} mm (max ${maxFittingBays} ${maxFittingBays === 1 ? 'bay fits' : 'bays fit'}).`,
    }
  }

  const matches = enumerateBayCombinations(limit, sizes).filter((c) => c.bayWidths.length === count && c.span <= limit)
  if (matches.length === 0) {
    return {
      ok: false,
      bayWidths: [],
      span: 0,
      minPossibleSpan,
      maxFittingBays,
      error: `Cannot fit ${count} bays within ${limit} mm using allowed bay sizes (${sizes.join('/')}).`,
    }
  }

  matches.sort((a, b) => {
    const aExact = a.span === limit ? 1 : 0
    const bExact = b.span === limit ? 1 : 0
    if (aExact !== bExact) return bExact - aExact
    if (a.span !== b.span) return b.span - a.span
    if (a.filesPerShelfRow !== b.filesPerShelfRow) return b.filesPerShelfRow - a.filesPerShelfRow
    if (a.distinctCount !== b.distinctCount) return a.distinctCount - b.distinctCount
    return (b.isPure915 ? 1 : 0) - (a.isPure915 ? 1 : 0)
  })

  const best = matches[0]
  return {
    ok: true,
    bayWidths: best.bayWidths,
    span: best.span,
    minPossibleSpan,
    maxFittingBays,
  }
}

export function findBestBayScenarios(
  totalWidthMm: number,
  allowedBays: number[] = [1170, 915, 750],
  preferredBayCount?: number,
): BayScenarioOption[] {
  const safeTarget = Math.max(750, Math.round(totalWidthMm || 0))
  const validSizes = allowedBays.length > 0 ? allowedBays : [1170, 915, 750]
  const rawCombos = enumerateBayCombinations(safeTarget, validSizes)
  const sorted = [...rawCombos].sort((a, b) => {
    const aExact = a.span === safeTarget ? 1 : 0
    const bExact = b.span === safeTarget ? 1 : 0
    if (aExact !== bExact) return bExact - aExact
    const aPref = preferredBayCount && a.bayWidths.length === preferredBayCount ? 1 : 0
    const bPref = preferredBayCount && b.bayWidths.length === preferredBayCount ? 1 : 0
    if (aPref !== bPref) return bPref - aPref
    const aDiff = safeTarget - a.span
    const bDiff = safeTarget - b.span
    if (aDiff !== bDiff) return aDiff - bDiff
    if (a.distinctCount !== b.distinctCount) return a.distinctCount - b.distinctCount
    return b.filesPerShelfRow - a.filesPerShelfRow
  })

  const seen = new Set<string>()
  const out: BayScenarioOption[] = []
  for (const c of sorted) {
    const key = c.bayWidths.join('+')
    if (seen.has(key)) continue
    seen.add(key)
    out.push({
      bayWidths: c.bayWidths,
      span: c.span,
      bayCount: c.bayWidths.length,
      diffMm: safeTarget - c.span,
      filesPerShelfRow: c.filesPerShelfRow,
      label: `${c.bayWidths.join(' + ')} = ${c.span} mm (${c.bayWidths.length}B)`,
    })
    if (out.length >= 6) break
  }

  if (preferredBayCount && preferredBayCount >= 1) {
    const equalBay = Math.max(450, Math.round(safeTarget / preferredBayCount))
    const equalArr = Array.from({ length: preferredBayCount }, () => equalBay)
    const equalKey = equalArr.join('+')
    if (!seen.has(equalKey)) {
      out.push({
        bayWidths: equalArr,
        span: equalBay * preferredBayCount,
        bayCount: preferredBayCount,
        diffMm: safeTarget - equalBay * preferredBayCount,
        filesPerShelfRow: equalArr.reduce((acc, w) => acc + filesPerShelfForBay(w), 0),
        label: `Even Split (${preferredBayCount} × ${equalBay} mm = ${equalBay * preferredBayCount} mm)`,
      })
    }
  }
  return out
}

function computePlacementAlongBayAxis(
  roomX: number,
  roomY: number,
  orientation: 'horizontal' | 'vertical',
  unitMinDepthCoord: number,
  unitMaxDepthCoord: number,
  handleSide: 'start' | 'end',
  totalHandleSpaceMm: number,
  backGapMm: number,
  doors: DoorSpec[],
  handleDepthMm = 200,
  pillars: PillarSpec[] = [],
) {
  const zones = doors.map((d) => ({ door: d, zone: getDoorSwingZone(d, roomX, roomY), depth: getDoorClearDepth(d) }))
  const wallSpan = orientation === 'vertical' ? roomY : roomX
  let doorStartReserve = 0
  let doorEndReserve = 0

  if (orientation === 'horizontal') {
    doorStartReserve = zones
      .filter((z) => z.door.wall === 'left' && z.depth > 0 && z.zone.y2 > unitMinDepthCoord + 5 && z.zone.y1 < unitMaxDepthCoord - 5)
      .reduce((mx, z) => Math.max(mx, z.depth), 0)
    doorEndReserve = zones
      .filter((z) => z.door.wall === 'right' && z.depth > 0 && z.zone.y2 > unitMinDepthCoord + 5 && z.zone.y1 < unitMaxDepthCoord - 5)
      .reduce((mx, z) => Math.max(mx, z.depth), 0)
  } else {
    doorStartReserve = zones
      .filter((z) => z.door.wall === 'bottom' && z.depth > 0 && z.zone.x2 > unitMinDepthCoord + 5 && z.zone.x1 < unitMaxDepthCoord - 5)
      .reduce((mx, z) => Math.max(mx, z.depth), 0)
    doorEndReserve = zones
      .filter((z) => z.door.wall === 'top' && z.depth > 0 && z.zone.x2 > unitMinDepthCoord + 5 && z.zone.x1 < unitMaxDepthCoord - 5)
      .reduce((mx, z) => Math.max(mx, z.depth), 0)
  }

  // Respect any pillar obstructing the unit band along the bay axis (left/right or bottom/top side pillars)
  for (const pil of pillars) {
    if (pil.w <= 0 || pil.h <= 0) continue
    const pilDepth1 = orientation === 'horizontal' ? pil.y : pil.x
    const pilDepth2 = orientation === 'horizontal' ? pil.y + pil.h : pil.x + pil.w
    if (pilDepth2 <= unitMinDepthCoord + 5 || pilDepth1 >= unitMaxDepthCoord - 5) continue
    const pilBay1 = orientation === 'horizontal' ? pil.x : pil.y
    const pilBay2 = orientation === 'horizontal' ? pil.x + pil.w : pil.y + pil.h
    const pilMid = (pilBay1 + pilBay2) * 0.5
    if (pilMid <= wallSpan * 0.5) doorStartReserve = Math.max(doorStartReserve, pilBay2)
    else doorEndReserve = Math.max(doorEndReserve, wallSpan - pilBay1)
  }

  const userBackFloor = Math.max(0, Number.isFinite(backGapMm) ? backGapMm : 100)
  const backMin = Math.max(0, userBackFloor)
  const handleFloorMin = handleDepthMm <= 0 ? Math.min(100, backMin) : 200
  const baseStartGap = handleSide === 'start' ? Math.max(handleFloorMin, totalHandleSpaceMm) : backMin
  const baseEndGap = handleSide === 'end' ? Math.max(handleFloorMin, totalHandleSpaceMm) : backMin
  const startHandleClear = handleSide === 'start' ? Math.max(100, handleDepthMm) : Math.min(100, backMin)
  const endHandleClear = handleSide === 'end' ? Math.max(100, handleDepthMm) : Math.min(100, backMin)
  const bayStartOffset = Math.max(baseStartGap, doorStartReserve > 0 ? doorStartReserve + startHandleClear : backMin)
  const bayEndClear = Math.max(baseEndGap, doorEndReserve > 0 ? doorEndReserve + endHandleClear : backMin)
  const bayEndLimit = wallSpan - bayEndClear
  return { bayStartOffset, bayEndLimit }
}

function packDepthSegments(
  depthLen: number,
  units: CompactorUnitSpec[],
  endMode: Exclude<EndUnitPref, 'auto'>,
  actualAisle: number,
  flipAisle: boolean,
  hasStartSffu = true,
  aisleBeforeLast = false,
  offsetStart = 0,
) {
  const segs: Array<{ unit: CompactorUnitSpec; d1: number; d2: number }> = []
  let aisleInterval: [number, number] = [0, actualAisle]
  let pos = depthLen
  if (units.length === 0) {
    return {
      segs,
      aisleIntervals: [[offsetStart, Math.round(offsetStart + depthLen)] as [number, number]],
      aisleInterval: [offsetStart, Math.round(offsetStart + depthLen)] as [number, number],
      unitMinD: offsetStart,
      unitMaxD: offsetStart + depthLen,
    }
  }
  const hasSeparateEndUnit = endMode !== 'none' && (hasStartSffu ? units.length >= 2 : units.length >= 1)
  const movEndIdx = hasSeparateEndUnit ? units.length - 1 : units.length
  const startIdx = hasStartSffu ? 1 : 0

  if (hasStartSffu) {
    const sffu1 = units[0]
    segs.push({ unit: sffu1, d1: pos - sffu1.depth, d2: pos })
    pos -= sffu1.depth
  }
  for (let i = startIdx; i < movEndIdx; i++) {
    const u = units[i]
    segs.push({ unit: u, d1: pos - u.depth, d2: pos })
    pos -= u.depth
  }
  if (hasSeparateEndUnit) {
    const endU = units[units.length - 1]
    if (aisleBeforeLast) {
      // Aisle sits BETWEEN second-last unit (e.g. DFMU 09) and last unit (e.g. DFMU WITH DOOR 01 / SFMU)
      aisleInterval = [endU.depth, Math.max(endU.depth, pos)]
      segs.push({ unit: endU, d1: 0, d2: endU.depth })
    } else {
      // Outer End / After End: pack end unit adjacent to DFMUs and place AISLE SPACE after the end unit
      segs.push({ unit: endU, d1: pos - endU.depth, d2: pos })
      pos -= endU.depth
      aisleInterval = [0, Math.max(0, pos)]
    }
  } else {
    aisleInterval = [0, Math.max(0, pos)]
  }

  if (flipAisle) {
    for (const s of segs) {
      const nd1 = depthLen - s.d2
      const nd2 = depthLen - s.d1
      s.d1 = nd1
      s.d2 = nd2
    }
    aisleInterval = [depthLen - aisleInterval[1], depthLen - aisleInterval[0]]
  }
  if (offsetStart !== 0) {
    for (const s of segs) {
      s.d1 += offsetStart
      s.d2 += offsetStart
    }
    aisleInterval = [aisleInterval[0] + offsetStart, aisleInterval[1] + offsetStart]
  }
  const unitMinD = Math.min(...segs.map((s) => s.d1))
  const unitMaxD = Math.max(...segs.map((s) => s.d2))
  return { segs, aisleIntervals: [aisleInterval], aisleInterval, unitMinD, unitMaxD }
}

function applyFaceOverrides(
  u: CompactorUnitSpec,
  overrides?: Record<string, { f1?: number; f2?: number }>,
): CompactorUnitSpec {
  const ov = overrides?.[u.label]
  if (u.faces <= 1) {
    const f1 = ov?.f1 && Number.isFinite(ov.f1) && ov.f1 >= 150 && ov.f1 <= 1500 ? Math.round(ov.f1) : u.depth
    return { ...u, depth: f1, faceDepths: [f1] }
  }
  // A standard door unit includes one 30 mm door outside the two usable faces.
  const door = u.type === 'DFMU-D' && u.depth >= 530 ? 30 : 0
  const half1 = Math.round((u.depth - door) / 2)
  const half2 = u.depth - door - half1
  const f1 = ov?.f1 && Number.isFinite(ov.f1) && ov.f1 >= 150 && ov.f1 <= 1500 ? Math.round(ov.f1) : half1
  const f2 = ov?.f2 && Number.isFinite(ov.f2) && ov.f2 >= 150 && ov.f2 <= 1500 ? Math.round(ov.f2) : half2
  return { ...u, depth: f1 + f2 + door, faceDepths: [f1, f2] }
}

/**
 * Splits a long depth run into `partCount` (>= 2) compactor sub-trains separated by fixed
 * Double-Face Fixed Units (`DFFU`) in the middle, with walking aisle space on BOTH sides of every DFFU.
 */
function packMultiPartSegments(
  depthLen: number,
  partCount: number,
  hasStartSffu: boolean,
  sffuDepth: number,
  dfmuDepth: number,
  sfmuDepth: number,
  dfmuDoorDepth: number,
  endMode: Exclude<EndUnitPref, 'auto'>,
  walkingMm: number,
  manualDfmuPerTotal: number | null,
  flipAisle: boolean,
  offsetStart = 0,
  unitFaceDepths?: Record<string, { f1?: number; f2?: number }>,
  openFloor = false,
  aisleGapMode: AisleGapMode = 'auto',
) {
  const k = Math.max(2, Math.min(8, Math.round(partCount)))
  const dffuCount = k - 1
  const aisleCount = 2 * dffuCount
  const isDualSfmu = endMode === 'dual_sfmu'
  const outerEndAisle = aisleGapMode === 'end' && endMode !== 'none'
  const effectiveStartConsume = isDualSfmu ? sfmuDepth : (hasStartSffu ? sffuDepth : 0)
  const endConsume =
    endMode === 'sfmu' || isDualSfmu ? sfmuDepth : endMode === 'dfmu_door' ? dfmuDoorDepth : endMode === 'dual_sffu' ? sffuDepth : 0
  const fixedConsume = effectiveStartConsume + dffuCount * dfmuDepth + endConsume
  const minAislesConsume = aisleCount * walkingMm
  const availDfmuDepth = Math.max(0, depthLen - fixedConsume - minAislesConsume)
  const totalDfmu =
    manualDfmuPerTotal !== null
      ? Math.max(0, manualDfmuPerTotal)
      : Math.max(0, Math.floor(availDfmuDepth / dfmuDepth))

  const partDfmus: number[] = Array.from({ length: k }, (_, idx) => {
    const base = Math.floor(totalDfmu / k)
    const rem = totalDfmu % k
    return base + (idx < rem ? 1 : 0)
  })

  const units: CompactorUnitSpec[] = []
  let dfmuIdx = 1
  const preTokens: Array<{ kind: 'unit'; u: CompactorUnitSpec } | { kind: 'aisle' }> = []

  if (isDualSfmu) {
    // Dual SFMU close doors on outer ends:
    // - standard / before_last: SFMU 02 -> AISLE 1 -> DFMUs -> DFFU -> DFMUs -> AISLE 2 -> SFMU 01
    // - outer end ('end'):       AISLE 1 -> SFMU 02 -> DFMUs -> DFFU -> DFMUs -> SFMU 01 -> AISLE 2
    if (outerEndAisle) preTokens.push({ kind: 'aisle' })
    const uStart = applyFaceOverrides({ label: 'SFMU 02', type: 'SFMU', depth: sfmuDepth, faces: 1 }, unitFaceDepths)
    units.push(uStart)
    preTokens.push({ kind: 'unit', u: uStart })
    if (!outerEndAisle) preTokens.push({ kind: 'aisle' })
  } else if (hasStartSffu) {
    const u = applyFaceOverrides({ label: 'SFFU 01', type: 'SFFU', depth: sffuDepth, faces: 1 }, unitFaceDepths)
    units.push(u)
    preTokens.push({ kind: 'unit', u })
  }

  for (let pIdx = 0; pIdx < k; pIdx++) {
    const countP = partDfmus[pIdx]
    if (!isDualSfmu && pIdx > 0 && !(outerEndAisle && pIdx === k - 1)) preTokens.push({ kind: 'aisle' })
    for (let m = 0; m < countP; m++) {
      const u = applyFaceOverrides({ label: `DFMU ${dfmuIdx < 10 ? `0${dfmuIdx}` : dfmuIdx}`, type: 'DFMU', depth: dfmuDepth, faces: 2 }, unitFaceDepths)
      dfmuIdx++
      units.push(u)
      preTokens.push({ kind: 'unit', u })
    }
    if (pIdx < k - 1) {
      if (!isDualSfmu) preTokens.push({ kind: 'aisle' })
      const dffuU = applyFaceOverrides({ label: `DFFU 0${pIdx + 1} (FIX)`, type: 'DFFU', depth: dfmuDepth, faces: 2 }, unitFaceDepths)
      units.push(dffuU)
      preTokens.push({ kind: 'unit', u: dffuU })
      if (isDualSfmu && pIdx > 0) preTokens.push({ kind: 'aisle' })
    }
  }

  if (isDualSfmu) {
    if (!outerEndAisle) preTokens.push({ kind: 'aisle' })
    const u = applyFaceOverrides({ label: 'SFMU 01', type: 'SFMU', depth: sfmuDepth, faces: 1 }, unitFaceDepths)
    units.push(u)
    preTokens.push({ kind: 'unit', u })
    if (outerEndAisle) preTokens.push({ kind: 'aisle' })
  } else if (endMode === 'sfmu') {
    const u = applyFaceOverrides({ label: 'SFMU 01', type: 'SFMU', depth: sfmuDepth, faces: 1 }, unitFaceDepths)
    units.push(u)
    preTokens.push({ kind: 'unit', u })
    if (outerEndAisle) preTokens.push({ kind: 'aisle' })
  } else if (endMode === 'dfmu_door') {
    const u = applyFaceOverrides({ label: 'DFMU WITH DOOR 01', type: 'DFMU-D', depth: dfmuDoorDepth, faces: 2 }, unitFaceDepths)
    units.push(u)
    preTokens.push({ kind: 'unit', u })
    if (outerEndAisle) preTokens.push({ kind: 'aisle' })
  } else if (endMode === 'dual_sffu') {
    const u = applyFaceOverrides({ label: hasStartSffu ? 'SFFU 02 (FIX)' : 'SFFU 01 (FIX)', type: 'SFFU', depth: sffuDepth, faces: 1 }, unitFaceDepths)
    units.push(u)
    preTokens.push({ kind: 'unit', u })
    if (outerEndAisle) preTokens.push({ kind: 'aisle' })
  }

  const actualAisleCount = Math.max(1, preTokens.filter((tk) => tk.kind === 'aisle').length)
  const spareDepth = Math.max(0, depthLen - units.reduce((a, u) => a + u.depth, 0))
  const perAisle = openFloor ? walkingMm : Math.max(200, Math.round(spareDepth / actualAisleCount))
  const segs: Array<{ unit: CompactorUnitSpec; d1: number; d2: number }> = []
  const aisleIntervals: Array<[number, number]> = []
  let cursor = offsetStart
  for (const tk of preTokens) {
    if (tk.kind === 'aisle') {
      aisleIntervals.push([cursor, cursor + perAisle])
      cursor += perAisle
    } else {
      segs.push({ unit: tk.u, d1: cursor, d2: cursor + tk.u.depth })
      cursor += tk.u.depth
    }
  }

  if (flipAisle) {
    const totalEnd = offsetStart + depthLen
    for (const s of segs) {
      const nd1 = offsetStart + (totalEnd - s.d2)
      const nd2 = offsetStart + (totalEnd - s.d1)
      s.d1 = nd1
      s.d2 = nd2
    }
    for (let a = 0; a < aisleIntervals.length; a++) {
      const [a1, a2] = aisleIntervals[a]
      aisleIntervals[a] = [offsetStart + (totalEnd - a2), offsetStart + (totalEnd - a1)]
    }
  }

  const unitMinD = segs.length ? Math.min(...segs.map((s) => s.d1)) : offsetStart
  const unitMaxD = segs.length ? Math.max(...segs.map((s) => s.d2)) : offsetStart + depthLen
  return {
    segs,
    units,
    dfmuCount: totalDfmu,
    aisleIntervals,
    aisleInterval: aisleIntervals[0] || ([offsetStart, offsetStart] as [number, number]),
    unitMinD,
    unitMaxD,
  }
}

/**
 * Splits a room run into 2 movable/fixed parts around a pillar-aligned fixed DFFU 01 (FIX),
 * placing walkable AISLE SPACE on BOTH sides of the DFFU while keeping units clear on each side.
 */
function packPillarAsDffuSegments(
  offsetStart: number,
  depthLen: number,
  pilD1: number,
  pilD2: number,
  hasStartSffu: boolean,
  sffuDepth: number,
  dfmuDepth: number,
  sfmuDepth: number,
  dfmuDoorDepth: number,
  endMode: Exclude<EndUnitPref, 'auto'>,
  walkingMm: number,
  manualTotalDfmu: number | null,
  flipOrder: boolean,
  unitFaceDepths?: Record<string, { f1?: number; f2?: number }>,
) {
  const isDualSfmu = endMode === 'dual_sfmu'
  const startUnitSpec: CompactorUnitSpec | null = isDualSfmu
    ? applyFaceOverrides({ label: 'SFMU 02', type: 'SFMU', depth: sfmuDepth, faces: 1 }, unitFaceDepths)
    : hasStartSffu
      ? applyFaceOverrides({ label: 'SFFU 01', type: 'SFFU', depth: sffuDepth, faces: 1 }, unitFaceDepths)
      : null
  const endUnitSpec: CompactorUnitSpec | null =
    endMode === 'sfmu' || isDualSfmu
      ? applyFaceOverrides({ label: 'SFMU 01', type: 'SFMU', depth: sfmuDepth, faces: 1 }, unitFaceDepths)
      : endMode === 'dfmu_door'
        ? applyFaceOverrides({ label: 'DFMU WITH DOOR 01', type: 'DFMU-D', depth: dfmuDoorDepth, faces: 2 }, unitFaceDepths)
        : endMode === 'dual_sffu'
          ? applyFaceOverrides({ label: hasStartSffu ? 'SFFU 02 (FIX)' : 'SFFU 01 (FIX)', type: 'SFFU', depth: sffuDepth, faces: 1 }, unitFaceDepths)
          : null

  const rawDffuSpec = applyFaceOverrides({ label: 'DFFU 01 (FIX)', type: 'DFFU', depth: dfmuDepth, faces: 2 }, unitFaceDepths)
  const firstFixedSpec = flipOrder ? endUnitSpec : startUnitSpec
  const lastFixedSpec = flipOrder ? startUnitSpec : endUnitSpec
  const firstFixedD = firstFixedSpec ? firstFixedSpec.depth : 0
  const lastFixedD = lastFixedSpec ? lastFixedSpec.depth : 0

  const zStart = offsetStart
  const zEnd = offsetStart + depthLen
  const minDffu1 = zStart + firstFixedD + Math.min(walkingMm, 400)
  const maxDffu1 = Math.max(minDffu1, zEnd - rawDffuSpec.depth - Math.min(walkingMm, 400) - lastFixedD)
  const rawCenterDffu1 = Math.round((pilD1 + pilD2 - rawDffuSpec.depth) * 0.5)
  const dDffu1 = Math.max(minDffu1, Math.min(maxDffu1, rawCenterDffu1))
  const dDffu2 = Math.min(zEnd - lastFixedD, dDffu1 + rawDffuSpec.depth)
  const dffuUnit: CompactorUnitSpec = { ...rawDffuSpec, depth: Math.max(200, dDffu2 - dDffu1) }

  const part1Avail = Math.max(0, dDffu1 - zStart - firstFixedD)
  const part2Avail = Math.max(0, zEnd - lastFixedD - dDffu2)

  let dfmu1 = 0
  let dfmu2 = 0
  if (manualTotalDfmu !== null) {
    const tot = Math.max(0, manualTotalDfmu)
    const max1 = Math.floor(Math.max(0, part1Avail - 200) / dfmuDepth)
    const max2 = Math.floor(Math.max(0, part2Avail - 200) / dfmuDepth)
    const weight1 = part1Avail + part2Avail > 0 ? part1Avail / (part1Avail + part2Avail) : 0.5
    dfmu1 = Math.min(max1, Math.round(tot * weight1))
    dfmu2 = Math.min(max2, Math.max(0, tot - dfmu1))
    let rem = Math.max(0, tot - dfmu1 - dfmu2)
    while (rem > 0 && dfmu1 < max1) {
      dfmu1++
      rem--
    }
    while (rem > 0 && dfmu2 < max2) {
      dfmu2++
      rem--
    }
  } else {
    dfmu1 = Math.max(0, Math.floor(Math.max(0, part1Avail - walkingMm) / dfmuDepth))
    dfmu2 = Math.max(0, Math.floor(Math.max(0, part2Avail - walkingMm) / dfmuDepth))
  }

  const units: CompactorUnitSpec[] = []
  const segs: Array<{ unit: CompactorUnitSpec; d1: number; d2: number }> = []
  const aisleIntervals: Array<[number, number]> = []

  let cursor = zStart
  let dfmuIdx = 1

  if (firstFixedSpec) {
    units.push(firstFixedSpec)
    segs.push({ unit: firstFixedSpec, d1: cursor, d2: cursor + firstFixedSpec.depth })
    cursor += firstFixedSpec.depth
  }
  const part1Specs: CompactorUnitSpec[] = []
  for (let i = 0; i < dfmu1; i++) {
    const u = applyFaceOverrides({ label: `DFMU ${dfmuIdx < 10 ? `0${dfmuIdx}` : dfmuIdx}`, type: 'DFMU', depth: dfmuDepth, faces: 2 }, unitFaceDepths)
    dfmuIdx++
    part1Specs.push(u)
  }
  const part2Specs: CompactorUnitSpec[] = []
  for (let i = 0; i < dfmu2; i++) {
    const u = applyFaceOverrides({ label: `DFMU ${dfmuIdx < 10 ? `0${dfmuIdx}` : dfmuIdx}`, type: 'DFMU', depth: dfmuDepth, faces: 2 }, unitFaceDepths)
    dfmuIdx++
    part2Specs.push(u)
  }

  if (isDualSfmu) {
    // Dual SFMU closing doors: Part 1 SFMU 02 -> AISLE 1 -> Part 1 DFMUs -> DFFU 01 (FIX) -> Part 2 DFMUs -> AISLE 2 -> SFMU 01
    const p1DfmuSum = part1Specs.reduce((a, u) => a + u.depth, 0)
    const aisle1End = Math.max(cursor + 200, dDffu1 - p1DfmuSum)
    aisleIntervals.push([cursor, aisle1End])
    cursor = aisle1End
    for (const u of part1Specs) {
      units.push(u)
      segs.push({ unit: u, d1: cursor, d2: cursor + u.depth })
      cursor += u.depth
    }
    units.push(dffuUnit)
    segs.push({ unit: dffuUnit, d1: dDffu1, d2: dDffu2 })

    const part2DfmuSum = part2Specs.reduce((a, u) => a + u.depth, 0)
    const aisle2Start = dDffu2 + part2DfmuSum
    const aisle2W = Math.max(200, part2Avail - part2DfmuSum)
    cursor = dDffu2
    for (const u of part2Specs) {
      units.push(u)
      segs.push({ unit: u, d1: cursor, d2: cursor + u.depth })
      cursor += u.depth
    }
    aisleIntervals.push([aisle2Start, aisle2Start + aisle2W])
    cursor = aisle2Start + aisle2W
    if (lastFixedSpec) {
      units.push(lastFixedSpec)
      segs.push({ unit: lastFixedSpec, d1: cursor, d2: cursor + lastFixedSpec.depth })
    }
    const aisle1W = Math.max(200, aisle1End - (firstFixedD + zStart))
    return {
      segs,
      units,
      dfmuCount: dfmu1 + dfmu2,
      aisleIntervals,
      aisleInterval: [firstFixedD + zStart, aisle1End] as [number, number],
      unitMinD: segs.length ? Math.min(...segs.map((s) => s.d1)) : zStart,
      unitMaxD: segs.length ? Math.max(...segs.map((s) => s.d2)) : zEnd,
    }
  }

  for (const u of part1Specs) {
    units.push(u)
    segs.push({ unit: u, d1: cursor, d2: cursor + u.depth })
    cursor += u.depth
  }
  aisleIntervals.push([cursor, Math.max(cursor + 200, dDffu1)])

  units.push(dffuUnit)
  segs.push({ unit: dffuUnit, d1: dDffu1, d2: dDffu2 })

  const part2DfmuSum = part2Specs.reduce((a, u) => a + u.depth, 0)
  const aisle2W = Math.max(200, part2Avail - part2DfmuSum)
  aisleIntervals.push([dDffu2, dDffu2 + aisle2W])
  cursor = dDffu2 + aisle2W
  for (const u of part2Specs) {
    units.push(u)
    segs.push({ unit: u, d1: cursor, d2: cursor + u.depth })
    cursor += u.depth
  }
  const aisle1W = Math.max(200, dDffu1 - (firstFixedD + part1Specs.reduce((a, u) => a + u.depth, 0) + zStart))
  if (lastFixedSpec) {
    units.push(lastFixedSpec)
    segs.push({ unit: lastFixedSpec, d1: cursor, d2: cursor + lastFixedSpec.depth })
  }

  return {
    segs,
    units,
    dfmuCount: dfmu1 + dfmu2,
    aisleIntervals,
    aisleInterval: [dDffu1 - aisle1W, dDffu1] as [number, number],
    unitMinD: segs.length ? Math.min(...segs.map((s) => s.d1)) : zStart,
    unitMaxD: segs.length ? Math.max(...segs.map((s) => s.d2)) : zEnd,
  }
}

function solveCandidate(
  params: CompactorCadParams,
  orientation: 'horizontal' | 'vertical',
  endTypeMode: Exclude<EndUnitPref, 'auto'>,
  aisleSide: 'start' | 'end',
  handleSide: 'start' | 'end',
  labelPrefix: string,
  walkingOverride: number | null = null,
  ignoreDepthPillarClip = false,
): CompactorCadResult {
  if (
    params.roomX > 0 &&
    params.roomY > 0 &&
    params.zoneRect &&
    params.zoneRect.w >= 600 &&
    params.zoneRect.h >= 600
  ) {
    const masterX = params.roomX
    const masterY = params.roomY
    const zx1 = Math.max(0, Math.min(masterX - 600, Math.round(params.zoneRect.x)))
    const zy1 = Math.max(0, Math.min(masterY - 600, Math.round(params.zoneRect.y)))
    const zw = Math.max(600, Math.min(masterX - zx1, Math.round(params.zoneRect.w)))
    const zh = Math.max(600, Math.min(masterY - zy1, Math.round(params.zoneRect.h)))
    const zx2 = zx1 + zw
    const zy2 = zy1 + zh

    const localPillars: PillarSpec[] = (params.pillars || [])
      .filter((p) => p.w > 0 && p.h > 0 && p.x + p.w > zx1 + 5 && p.x < zx2 - 5 && p.y + p.h > zy1 + 5 && p.y < zy2 - 5)
      .map((p) => {
        const lx1 = Math.max(0, p.x - zx1)
        const ly1 = Math.max(0, p.y - zy1)
        const lx2 = Math.min(zw, p.x + p.w - zx1)
        const ly2 = Math.min(zh, p.y + p.h - zy1)
        return { x: lx1, y: ly1, w: Math.max(10, lx2 - lx1), h: Math.max(10, ly2 - ly1), label: p.label }
      })

    const localOtherSys: PillarSpec[] = (params.otherSystemBoxes || [])
      .filter((p) => p.w > 0 && p.h > 0 && p.x + p.w > zx1 + 5 && p.x < zx2 - 5 && p.y + p.h > zy1 + 5 && p.y < zy2 - 5)
      .map((p) => {
        const lx1 = Math.max(0, p.x - zx1)
        const ly1 = Math.max(0, p.y - zy1)
        const lx2 = Math.min(zw, p.x + p.w - zx1)
        const ly2 = Math.min(zh, p.y + p.h - zy1)
        return { x: lx1, y: ly1, w: Math.max(10, lx2 - lx1), h: Math.max(10, ly2 - ly1), label: p.label || 'Other System' }
      })

    const localDoors: DoorSpec[] = []
    for (const d of params.doors || []) {
      const z = getDoorSwingZone(d, masterX, masterY)
      const touchesEdge =
        (d.wall === 'left' && zx1 <= 50 && d.offset + d.width > zy1 && d.offset < zy2) ||
        (d.wall === 'right' && zx2 >= masterX - 50 && d.offset + d.width > zy1 && d.offset < zy2) ||
        (d.wall === 'bottom' && zy1 <= 50 && d.offset + d.width > zx1 && d.offset < zx2) ||
        (d.wall === 'top' && zy2 >= masterY - 50 && d.offset + d.width > zx1 && d.offset < zx2)
      if (touchesEdge) {
        const axisStart = d.wall === 'left' || d.wall === 'right' ? zy1 : zx1
        const axisMax = d.wall === 'left' || d.wall === 'right' ? zh : zw
        const lo = Math.max(0, d.offset - axisStart)
        const hi = Math.min(axisMax, d.offset + d.width - axisStart)
        if (hi - lo >= 100) {
          localDoors.push({ ...d, offset: lo, width: hi - lo })
        }
      } else if (z.x2 > zx1 + 5 && z.x1 < zx2 - 5 && z.y2 > zy1 + 5 && z.y1 < zy2 - 5) {
        const lx1 = Math.max(0, z.x1 - zx1)
        const ly1 = Math.max(0, z.y1 - zy1)
        const lx2 = Math.min(zw, z.x2 - zx1)
        const ly2 = Math.min(zh, z.y2 - zy1)
        localPillars.push({ x: lx1, y: ly1, w: Math.max(10, lx2 - lx1), h: Math.max(10, ly2 - ly1), label: 'Door Swing' })
      }
    }

    // Exterior open-room space adjacent to the handle side lets handles/walking clearance use room outside zoneRect
    // (clamped against any pillars, peer systems, or door swing zones sitting outside the handle edge).
    const effHandleDepthZ = Math.max(0, Number(params.handleDepthMm ?? (params.handleAfterMm !== undefined ? 200 : 100)))
    const effHandleNeedZ =
      params.handleAfterMm !== undefined
        ? Math.max(effHandleDepthZ, effHandleDepthZ + Math.max(0, Number(params.handleAfterMm)))
        : Math.max(effHandleDepthZ, params.handleGapMm || 800)
    let outsideHandleGap =
      orientation === 'horizontal'
        ? (handleSide === 'start' ? zx1 : masterX - zx2)
        : (handleSide === 'start' ? zy1 : masterY - zy2)
    const extObstacles: Array<{ x1: number; y1: number; x2: number; y2: number }> = [
      ...(params.pillars || [])
        .filter((p) => p.w > 0 && p.h > 0)
        .map((p) => ({ x1: p.x, y1: p.y, x2: p.x + p.w, y2: p.y + p.h })),
      ...(params.otherSystemBoxes || [])
        .filter((p) => p.w > 0 && p.h > 0)
        .map((p) => ({ x1: p.x, y1: p.y, x2: p.x + p.w, y2: p.y + p.h })),
      ...(params.doors || [])
        .map((d) => getDoorSwingZone(d, masterX, masterY))
        .filter((z) => z.x2 > z.x1 && z.y2 > z.y1),
    ]
    for (const obs of extObstacles) {
      if (orientation === 'horizontal') {
        if (obs.y2 <= zy1 + 5 || obs.y1 >= zy2 - 5) continue
        if (handleSide === 'start' && obs.x2 <= zx1 + 20) outsideHandleGap = Math.min(outsideHandleGap, Math.max(0, zx1 - obs.x2))
        if (handleSide === 'end' && obs.x1 >= zx2 - 20) outsideHandleGap = Math.min(outsideHandleGap, Math.max(0, obs.x1 - zx2))
      } else {
        if (obs.x2 <= zx1 + 5 || obs.x1 >= zx2 - 5) continue
        if (handleSide === 'start' && obs.y2 <= zy1 + 20) outsideHandleGap = Math.min(outsideHandleGap, Math.max(0, zy1 - obs.y2))
        if (handleSide === 'end' && obs.y1 >= zy2 - 20) outsideHandleGap = Math.min(outsideHandleGap, Math.max(0, obs.y1 - zy2))
      }
    }
    const userBackZ = Math.max(0, Number.isFinite(params.backGapMm) ? params.backGapMm : 100)
    const minZoneHdlTrack = userBackZ < 100 ? userBackZ : 100
    const localHandleGap =
      outsideHandleGap >= effHandleNeedZ
        ? minZoneHdlTrack
        : outsideHandleGap >= 20
          ? Math.max(minZoneHdlTrack, effHandleNeedZ - outsideHandleGap)
          : effHandleNeedZ
    const localHandleDepth = outsideHandleGap >= effHandleDepthZ + 100 ? 0 : Math.max(0, effHandleDepthZ - outsideHandleGap)

    const cleanPolyZ = normalizeRoomPolygon(params.roomPolygon)
    const localPolyZ = cleanPolyZ ? cleanPolyZ.map((pt) => ({ x: pt.x - zx1, y: pt.y - zy1 })) : undefined

    const localRes = solveCandidate(
      {
        ...params,
        roomX: zw,
        roomY: zh,
        roomPolygon: localPolyZ,
        zoneRect: undefined,
        doors: localDoors,
        pillars: localPillars,
        otherSystemBoxes: localOtherSys,
        handleDepthMm: localHandleDepth,
        handleAfterMm: Math.max(0, localHandleGap - localHandleDepth),
        handleGapMm: localHandleGap,
      },
      orientation,
      endTypeMode,
      aisleSide,
      handleSide,
      labelPrefix,
      walkingOverride,
      ignoreDepthPillarClip,
    )

    const shiftedUnits = localRes.positionedUnits.map((u) => ({
      ...u,
      x1: u.x1 + zx1,
      x2: u.x2 + zx1,
      y1: u.y1 + zy1,
      y2: u.y2 + zy1,
    }))
    const shiftedAisles = localRes.aisleBoxes.map((a) => ({
      ...a,
      x1: a.x1 + zx1,
      x2: a.x2 + zx1,
      y1: a.y1 + zy1,
      y2: a.y2 + zy1,
    }))
    const shiftedBlocks = localRes.blockZones?.map((bz) => ({
      ...bz,
      bayStart: bz.bayStart + (localRes.orientation === 'horizontal' ? zx1 : zy1),
      depthStart: bz.depthStart + (localRes.orientation === 'horizontal' ? zy1 : zx1),
      depthEnd: bz.depthEnd + (localRes.orientation === 'horizontal' ? zy1 : zx1),
    }))
    const shiftedBayOffset = localRes.bayStartOffset + (localRes.orientation === 'horizontal' ? zx1 : zy1)
    const shiftedBayEnd = shiftedBayOffset + localRes.systemSpan
    const shiftedMinD = shiftedUnits.length
      ? Math.min(...shiftedUnits.map((u) => (localRes.orientation === 'horizontal' ? u.y1 : u.x1)))
      : (localRes.orientation === 'horizontal' ? zy1 : zx1)
    const shiftedMaxD = shiftedUnits.length
      ? Math.max(...shiftedUnits.map((u) => (localRes.orientation === 'horizontal' ? u.y2 : u.x2)))
      : (localRes.orientation === 'horizontal' ? zy2 : zx2)
    const actualHandleDepthZ = localRes.handleDepthMm <= 0 ? 0 : effHandleDepthZ
    const masterHandleBox =
      actualHandleDepthZ <= 0
        ? { x1: 0, y1: 0, x2: 0, y2: 0, label: 'Handle Swing' }
        : localRes.orientation === 'horizontal'
          ? handleSide === 'start'
            ? { x1: Math.max(0, shiftedBayOffset - actualHandleDepthZ), y1: shiftedMinD, x2: shiftedBayOffset, y2: shiftedMaxD, label: 'Handle Swing' }
            : { x1: shiftedBayEnd, y1: shiftedMinD, x2: Math.min(masterX, shiftedBayEnd + actualHandleDepthZ), y2: shiftedMaxD, label: 'Handle Swing' }
          : handleSide === 'start'
            ? { x1: shiftedMinD, y1: Math.max(0, shiftedBayOffset - actualHandleDepthZ), x2: shiftedMaxD, y2: shiftedBayOffset, label: 'Handle Swing' }
            : { x1: shiftedMinD, y1: shiftedBayEnd, x2: shiftedMaxD, y2: Math.min(masterY, shiftedBayEnd + actualHandleDepthZ), label: 'Handle Swing' }
    const masterTargetsZ = actualHandleDepthZ > 0 ? [...shiftedUnits, masterHandleBox] : shiftedUnits
    const masterClashes = checkAllDoorCollisions(
      masterX,
      masterY,
      masterTargetsZ,
      params.doors || [],
      [...(params.pillars || []), ...(params.otherSystemBoxes || [])].filter((p) => p.w > 0 && p.h > 0),
    )

    const masterClearMm = actualHandleDepthZ > 0 && outsideHandleGap >= 20 ? Math.round(localRes.handleClearMm + outsideHandleGap) : localRes.handleClearMm
    const masterAfterMm = actualHandleDepthZ > 0 ? Math.max(0, masterClearMm - actualHandleDepthZ) : 0
    const expAfterZ = params.handleAfterMm !== undefined ? Math.max(0, Number(params.handleAfterMm)) : undefined
    const hardMinZ = actualHandleDepthZ + (expAfterZ !== undefined ? Math.min(250, expAfterZ) : 250)
    const walkMinZ = Math.max(hardMinZ, actualHandleDepthZ + (expAfterZ !== undefined ? Math.min(400, Math.max(100, expAfterZ)) : 400))
    const patchedValidations = localRes.validations.map((v) =>
      v.key === 'handle_side' && actualHandleDepthZ > 0 && outsideHandleGap >= 20
        ? {
            ...v,
            status: (masterClearMm < hardMinZ ? 'error' : masterClearMm < walkMinZ && (expAfterZ === undefined || masterAfterMm < expAfterZ) ? 'warn' : 'ok') as 'ok' | 'warn' | 'error',
            message:
              masterClearMm < hardMinZ
                ? `Only ${masterClearMm} mm on ${handleSide === 'start' ? (localRes.orientation === 'horizontal' ? 'Left' : 'Bottom') : (localRes.orientation === 'horizontal' ? 'Right' : 'Top')} side — need ≥ ${hardMinZ} mm.`
                : `${handleSide === 'start' ? (localRes.orientation === 'horizontal' ? 'Left' : 'Bottom') : (localRes.orientation === 'horizontal' ? 'Right' : 'Top')} handles (${actualHandleDepthZ} mm + ${masterAfterMm} mm corridor = ${masterClearMm} mm clear).`,
          }
        : v,
    )

    return {
      ...localRes,
      handleDepthMm: actualHandleDepthZ,
      handleClearMm: masterClearMm,
      handleAfterMm: masterAfterMm,
      roomWidthX: masterX,
      roomLengthY: masterY,
      ...(cleanPolyZ ? { roomPolygon: cleanPolyZ } : {}),
      zoneRect: { x: zx1, y: zy1, w: zw, h: zh },
      positionedUnits: shiftedUnits,
      aisleBoxes: shiftedAisles,
      aisleBox: shiftedAisles[0] || localRes.aisleBox,
      blockZones: shiftedBlocks,
      bayStartOffset: shiftedBayOffset,
      doors: params.doors || [],
      pillars: (params.pillars || []).filter((p) => p.w > 0 && p.h > 0),
      clashes: Array.from(new Set([...localRes.clashes, ...masterClashes])),
      validations: patchedValidations,
    }
  }

  const {
    roomX,
    roomY,
    roomH,
    doors,
    allowedBays,
    autoBays,
    manualBayWidths,
    autoUnits,
    sffuDepth,
    dfmuDepth,
    manualDfmuQty,
    walkingMm: baseWalkingMm,
    handleGapMm,
    backGapMm,
    trackCount,
    trackSideOffset,
    clientName,
    dwgNo,
  } = params
  const walkingMm = walkingOverride !== null ? walkingOverride : baseWalkingMm
  const hasRoom = roomX > 0 && roomY > 0
  const topClearMm = Math.max(0, Number(params.topClearMm ?? 40))
  const baseTrackMm = Math.max(0, Number(params.baseTrackMm ?? 60))
  const handleDepthMm = Math.max(0, Number(params.handleDepthMm ?? (params.handleAfterMm !== undefined ? 200 : 100)))
  const directSysH = Number(params.systemHeightMm || 0)
  const hasRoomHeight = roomH > 0 || directSysH > 0
  const safeRoomH = directSysH > 0
    ? (roomH > 0 ? Math.max(directSysH, roomH) : directSysH + topClearMm)
    : (roomH > 0 ? Math.max(1200 + topClearMm, roomH) : 2200 + topClearMm)

  const dfmuDoorDepth = dfmuDepth < 500 ? dfmuDepth : dfmuDepth + 30
  const sfmuDepth = Math.max(150, Number(params.sfmuDepth ?? 475))
  const hasStartSffu = params.includeStartSffu !== false
  const effectiveAutoUnits = hasRoom ? autoUnits : false
  const effectiveAutoBays = hasRoom ? autoBays : false

  // Build units & bays cleanly; when hasRoom is false (0x0 open floor), envelope mirrors exact footprint!
  const bayWidthsTemp = !effectiveAutoBays
    ? (manualBayWidths.length > 0 ? manualBayWidths : [915])
    : null

  let dfmuCount = manualDfmuQty
  const maxRealisticBays = Math.max(1, Math.min(16, Math.round(Number(params.maxBaysPref ?? 6))))
  const splitParts = Math.max(1, Math.min(8, Math.round(Number(params.splitParts) || 1)))
  const activePillars = (params.pillars || []).filter((p) => p.w > 0 && p.h > 0)
  const peerSysObstacles = (params.otherSystemBoxes || []).filter((p) => p.w > 0 && p.h > 0)
  const allLayoutObstacles = [...activePillars, ...peerSysObstacles]
  if (params.zoneUnplaced && hasRoom) {
    const heightMmEmpty = directSysH > 0 ? Math.max(600, Math.round(directSysH)) : Math.max(1200, safeRoomH - topClearMm)
    const trackHEmpty = Math.round(baseTrackMm * (25 / 60))
    const baseHEmpty = Math.max(0, baseTrackMm - trackHEmpty)
    const bodyHEmpty = Math.max(400, heightMmEmpty - (trackHEmpty + baseHEmpty))
    const netShelfEmpty = Math.max(200, bodyHEmpty - topClearMm)
    const nowEmpty = new Date()
    const dateEmpty = `${String(nowEmpty.getDate()).padStart(2, '0')}-${String(nowEmpty.getMonth() + 1).padStart(2, '0')}-${nowEmpty.getFullYear()}`
    return {
      optionTitle: 'Empty Room (Ready for Area Select)',
      systemLabel: params.systemLabel || '',
      setCount: cadSetCount(params.setCount),
      topClearMm,
      baseTrackMm,
      handleDepthMm,
      handleAfterMm: 0,
      orientation: orientation,
      endTypeMode,
      aisleSide,
      aisleGapMode: 'end',
      splitParts: 1,
      splitAtPillarAsDffu: false,
      usePostPillarSpace: false,
      handleSide,
      handleClearMm: 0,
      clientName,
      projectName: 'COMPACTOR STORAGE SYSTEM',
      date: dateEmpty,
      drawingNo: dwgNo,
      drawingName: (params.drawingName || '').trim(),
      roomWidthX: roomX,
      roomLengthY: roomY,
      roomHeightH: safeRoomH,
      zoneUnplaced: true,
      hasRoom: true,
      hasRoomHeight,
      bayWidths: [],
      systemSpan: 0,
      bayStartOffset: 0,
      maxAvailableBaySpanMm: Math.max(0, roomX - 200),
      compartments: 5,
      heightMm: heightMmEmpty,
      bodyHeightMm: bodyHEmpty,
      baseHeightMm: baseHEmpty,
      trackHeightMm: trackHEmpty,
      compartmentPitchMm: netShelfEmpty / 5,
      aisleWidthMm: 0,
      walkingMinMm: walkingMm,
      dfmuCount: 0,
      units: [],
      positionedUnits: [],
      aisleBox: { x1: 0, y1: 0, x2: 0, y2: 0, width: 0 },
      aisleBoxes: [],
      totalFaces: 0,
      bodies: 0,
      totalShelves: 0,
      approxFiles: 0,
      doors: doors || [],
      pillars: activePillars,
      clashes: [],
      validations: [
        {
          key: 'room_width',
          label: 'Room Ready',
          status: 'ok',
          message: `Empty room ${roomX} × ${roomY} mm with ${doors.length} door(s) & ${activePillars.length} pillar(s) — select an area to place system.`,
        },
      ],
      recommendedHandleSide: null,
      trackCount,
      trackSideOffset,
      trackBarWidthMm: params.trackBarWidthMm ?? 28,
      trackLengthExtraMm: params.trackLengthExtraMm ?? 0,
      dashedElevation: params.dashedElevation,
      trackOffsets: [],
      unitTextSizes: params.unitTextSizes,
      planLabelSizeMm: params.planLabelSizeMm,
      sketchEntities: params.sketchEntities,
      extraNotes: params.extraNotes,
      viewOffsets: params.viewOffsets,
      tableOverrides: params.tableOverrides,
    }
  }
  const bayWallRaw = orientation === 'vertical' ? roomY : roomX
  const depthRunRaw = orientation === 'vertical' ? roomX : roomY
  const divPil = hasRoom && activePillars.length > 0
    ? (activePillars.find((p) => {
        const b1 = orientation === 'vertical' ? p.y : p.x
        const b2 = orientation === 'vertical' ? p.y + p.h : p.x + p.w
        return b2 > 400 && b1 < bayWallRaw - 400
      }) || activePillars[0])
    : undefined
  const usePillarAsDffu = Boolean(hasRoom && params.splitAtPillarAsDffu && divPil && depthRunRaw >= sffuDepth + dfmuDepth + 2 * Math.min(walkingMm, 600))
  const effAisleGapMode: 'end' | 'before_last' =
    params.aisleGapMode === 'end'
      ? 'end'
      : params.aisleGapMode === 'before_last'
        ? 'before_last'
        : endTypeMode === 'dfmu_door'
          ? (activePillars.length > 0 ? 'before_last' : 'end')
          : 'before_last'
  const usePostPillar = Boolean(hasRoom && params.usePostPillarSpace && activePillars.length > 0 && !usePillarAsDffu)
  const fallbackBaySpan = (bayWidthsTemp || [915]).reduce((a, b) => a + b, 0)

  // Detect if any non-divider pillar restricts the primary depth run before/after it along the unit track zone
  const depthBlockingPillars = ignoreDepthPillarClip || (usePillarAsDffu && divPil)
    ? (ignoreDepthPillarClip ? [] : activePillars.filter((p) => p !== divPil))
    : activePillars
  const blockingEndPillar = hasRoom
    ? depthBlockingPillars
        .filter((p) => {
          const d1 = orientation === 'vertical' ? p.x : p.y
          const b1 = orientation === 'vertical' ? p.y : p.x
          const b2 = orientation === 'vertical' ? p.y + p.h : p.x + p.w
          return b2 > 400 && b1 < bayWallRaw - 400 && d1 > depthRunRaw * 0.4
        })
        .sort((a, b) => (orientation === 'vertical' ? a.x - b.x : a.y - b.y))[0]
    : undefined
  const blockingStartPillar = hasRoom
    ? depthBlockingPillars
        .filter((p) => {
          const d2 = orientation === 'vertical' ? p.x + p.w : p.y + p.h
          const b1 = orientation === 'vertical' ? p.y : p.x
          const b2 = orientation === 'vertical' ? p.y + p.h : p.x + p.w
          return b2 > 400 && b1 < bayWallRaw - 400 && d2 < depthRunRaw * 0.4
        })
        .sort((a, b) => (orientation === 'vertical' ? b.x + b.w - (a.x + a.w) : b.y + b.h - (a.y + a.h)))[0]
    : undefined

  const z1Start = blockingStartPillar
    ? (orientation === 'vertical' ? blockingStartPillar.x + blockingStartPillar.w : blockingStartPillar.y + blockingStartPillar.h) + 40
    : 0
  const z1End = blockingEndPillar
    ? (orientation === 'vertical' ? blockingEndPillar.x : blockingEndPillar.y) - 40
    : depthRunRaw
  const z1DepthLen = Math.max(250, z1End - z1Start)

  let units: CompactorUnitSpec[] = []
  let packed: ReturnType<typeof packDepthSegments> & { dfmuCount?: number; units?: CompactorUnitSpec[] }

  if (usePillarAsDffu && divPil) {
    const pilD1 = orientation === 'vertical' ? divPil.x : divPil.y
    const pilD2 = pilD1 + (orientation === 'vertical' ? divPil.w : divPil.h)
    const pd = packPillarAsDffuSegments(
      z1Start,
      z1DepthLen,
      pilD1,
      pilD2,
      hasStartSffu,
      sffuDepth,
      dfmuDepth,
      sfmuDepth,
      dfmuDoorDepth,
      endTypeMode,
      walkingMm,
      effectiveAutoUnits ? null : manualDfmuQty,
      aisleSide === 'end',
      params.unitFaceDepths,
    )
    units = pd.units
    dfmuCount = pd.dfmuCount
    packed = pd
  } else if (splitParts >= 2) {
    const mp = packMultiPartSegments(
      z1DepthLen,
      splitParts,
      hasStartSffu,
      sffuDepth,
      dfmuDepth,
      sfmuDepth,
      dfmuDoorDepth,
      endTypeMode,
      walkingMm,
      effectiveAutoUnits ? null : manualDfmuQty,
      aisleSide === 'end',
      z1Start,
      params.unitFaceDepths,
      !hasRoom,
      params.aisleGapMode || 'auto',
    )
    units = mp.units
    dfmuCount = mp.dfmuCount
    packed = mp
  } else {
    if (effectiveAutoUnits) {
      const avail = Math.max(900, z1DepthLen - walkingMm)
      const startConsume = endTypeMode === 'dual_sfmu' ? sfmuDepth : (hasStartSffu ? sffuDepth : 0)
      if (endTypeMode === 'sfmu' || endTypeMode === 'dual_sfmu') dfmuCount = Math.max(0, Math.floor((avail - startConsume - sfmuDepth) / dfmuDepth))
      else if (endTypeMode === 'dfmu_door') dfmuCount = Math.max(0, Math.floor((avail - startConsume - dfmuDoorDepth) / dfmuDepth))
      else if (endTypeMode === 'dual_sffu') dfmuCount = Math.max(0, Math.floor((avail - startConsume - sffuDepth) / dfmuDepth))
      else dfmuCount = Math.max(0, Math.floor((avail - startConsume) / dfmuDepth))
    }

    if (endTypeMode === 'dual_sfmu') {
      units.push(applyFaceOverrides({ label: 'SFMU 02', type: 'SFMU', depth: sfmuDepth, faces: 1 }, params.unitFaceDepths))
    } else if (hasStartSffu) {
      units.push(applyFaceOverrides({ label: 'SFFU 01', type: 'SFFU', depth: sffuDepth, faces: 1 }, params.unitFaceDepths))
    }
    for (let i = 1; i <= dfmuCount; i++) {
      units.push(applyFaceOverrides({ label: `DFMU ${i < 10 ? `0${i}` : i}`, type: 'DFMU', depth: dfmuDepth, faces: 2 }, params.unitFaceDepths))
    }
    if (endTypeMode === 'sfmu' || endTypeMode === 'dual_sfmu') {
      units.push(applyFaceOverrides({ label: 'SFMU 01', type: 'SFMU', depth: sfmuDepth, faces: 1 }, params.unitFaceDepths))
    } else if (endTypeMode === 'dfmu_door') units.push(applyFaceOverrides({ label: 'DFMU WITH DOOR 01', type: 'DFMU-D', depth: dfmuDoorDepth, faces: 2 }, params.unitFaceDepths))
    else if (endTypeMode === 'dual_sffu') units.push(applyFaceOverrides({ label: hasStartSffu ? 'SFFU 02 (FIX)' : 'SFFU 01 (FIX)', type: 'SFFU', depth: sffuDepth, faces: 1 }, params.unitFaceDepths))

    // If autoUnits is active and customized deeper faces exceeded the room length, trim trailing DFMUs gracefully to keep walking aisle clear
    if (effectiveAutoUnits && params.unitFaceDepths) {
      while (dfmuCount > 0 && units.reduce((a, u) => a + u.depth, 0) > z1DepthLen - walkingMm) {
        const lastDfmuIdx = units.map((u) => u.type).lastIndexOf('DFMU')
        if (lastDfmuIdx < 0) break
        units.splice(lastDfmuIdx, 1)
        dfmuCount--
      }
    }

    const unitsDepthSumZ1 = units.reduce((a, u) => a + u.depth, 0)
    const isStaticSinglePre = units.length === 1 && !units.some((u) => u.type === 'DFMU' || u.type === 'SFMU')
    const openDepthNeed = unitsDepthSumZ1 + (isStaticSinglePre ? 0 : walkingMm)
    const packDepthLen = !hasRoom ? Math.max(z1DepthLen, openDepthNeed) : z1DepthLen
    const actualAisleZ1 = !hasRoom
      ? (isStaticSinglePre ? 0 : walkingMm)
      : (effectiveAutoUnits ? Math.max(walkingMm, z1DepthLen - unitsDepthSumZ1) : Math.max(0, z1DepthLen - unitsDepthSumZ1))
    packed = packDepthSegments(
      packDepthLen,
      units,
      endTypeMode,
      actualAisleZ1,
      aisleSide === 'end',
      endTypeMode === 'dual_sfmu' ? true : hasStartSffu,
      effAisleGapMode === 'before_last',
      z1Start,
    )
  }

  const isStaticSingleFixed = units.length === 1 && !units.some((u) => u.type === 'DFMU' || u.type === 'SFMU')
  if (isStaticSingleFixed && units[0].type === 'DFMU-D' && units[0].depth <= 450 && !params.unitFaceDepths?.[units[0].label]) {
    units[0] = { ...units[0], faces: 1, faceDepths: [units[0].depth] }
  }
  let unitsDepthSum = units.reduce((a, u) => a + u.depth, 0)
  const effHandleDepth = isStaticSingleFixed ? 0 : handleDepthMm
  const effHandleGap = isStaticSingleFixed
    ? Math.min(20, Math.max(0, Number.isFinite(backGapMm) ? backGapMm : 100))
    : params.handleAfterMm !== undefined
      ? Math.max(effHandleDepth, effHandleDepth + Math.max(0, Number(params.handleAfterMm)))
      : Math.max(effHandleDepth, handleGapMm || 800)
  const effBackGap = isStaticSingleFixed ? Math.min(20, Math.max(0, Number.isFinite(backGapMm) ? backGapMm : 100)) : Math.max(0, Number.isFinite(backGapMm) ? backGapMm : 100)
  const activeDoors = doors
  const doorBayStartExtra =
    !hasRoom && activeDoors.length > 0
      ? activeDoors
          .filter((d) => (orientation === 'horizontal' ? d.wall === 'left' : d.wall === 'bottom') && getDoorClearDepth(d) > 0)
          .reduce((mx, d) => Math.max(mx, getDoorClearDepth(d) + 100), 0)
      : 0
  const doorBayEndExtra =
    !hasRoom && activeDoors.length > 0
      ? activeDoors
          .filter((d) => (orientation === 'horizontal' ? d.wall === 'right' : d.wall === 'top') && getDoorClearDepth(d) > 0)
          .reduce((mx, d) => Math.max(mx, getDoorClearDepth(d) + 100), 0)
      : 0
  const startGapForOpen = handleSide === 'start' ? Math.max(effHandleGap, doorBayStartExtra) : Math.max(effBackGap, doorBayStartExtra)
  const endGapForOpen = handleSide === 'end' ? Math.max(effHandleGap, doorBayEndExtra) : Math.max(effBackGap, doorBayEndExtra)

  const openTotalDepth = !hasRoom
    ? Math.max(...packed.segs.map((s) => s.d2), ...packed.aisleIntervals.map((a) => a[1]), walkingMm)
    : 0
  const effRoomX = hasRoom
    ? roomX
    : (orientation === 'horizontal' ? fallbackBaySpan + startGapForOpen + endGapForOpen : openTotalDepth)
  const effRoomY = hasRoom
    ? roomY
    : (orientation === 'vertical' ? fallbackBaySpan + startGapForOpen + endGapForOpen : openTotalDepth)

  const depthRunMm = orientation === 'vertical' ? effRoomX : effRoomY
  const bayWallLen = orientation === 'vertical' ? effRoomY : effRoomX

  const mainBlockUnits = effAisleGapMode === 'end' || splitParts >= 2 || usePillarAsDffu ? packed.segs : packed.segs.slice(0, -1)
  const mainMinD = !hasRoom ? packed.unitMinD : (mainBlockUnits.length ? Math.min(...mainBlockUnits.map((s) => s.d1)) : packed.unitMinD)
  const mainMaxD = !hasRoom ? packed.unitMaxD : (mainBlockUnits.length ? Math.max(...mainBlockUnits.map((s) => s.d2)) : packed.unitMaxD)

  const env = computePlacementAlongBayAxis(effRoomX, effRoomY, orientation, mainMinD, mainMaxD, handleSide, effHandleGap, effBackGap, activeDoors, effHandleDepth, allLayoutObstacles)
  const safeBaySpan = Math.max(750, env.bayEndLimit - env.bayStartOffset)
  const bayWidths = effectiveAutoBays
    ? (enumerateBayCombinations(safeBaySpan, allowedBays, maxRealisticBays)[0]?.bayWidths || [allowedBays[0] || 915])
    : (bayWidthsTemp || [915])
  const systemSpan = bayWidths.reduce((a, b) => a + b, 0)
  const bayStart =
    handleSide === 'start' && effBackGap === 0 && env.bayEndLimit - systemSpan > env.bayStartOffset
      ? env.bayEndLimit - systemSpan
      : env.bayStartOffset
  const bayEnd = bayStart + systemSpan

  const positionedUnits: PositionedUnitBox[] = packed.segs.map((s) =>
    orientation === 'horizontal'
      ? { x1: bayStart, y1: s.d1, x2: bayEnd, y2: s.d2, unit: s.unit, label: s.unit.label, type: s.unit.type, depth: s.unit.depth }
      : { x1: s.d1, y1: bayStart, x2: s.d2, y2: bayEnd, unit: s.unit, label: s.unit.label, type: s.unit.type, depth: s.unit.depth },
  )
  const aisleBoxes: AisleBox[] = packed.aisleIntervals.map(([a1, a2]) =>
    orientation === 'horizontal'
      ? { x1: bayStart, y1: a1, x2: bayEnd, y2: a2, width: Math.round(a2 - a1) }
      : { x1: a1, y1: bayStart, x2: a2, y2: bayEnd, width: Math.round(a2 - a1) },
  )
  const blockZones: Array<{ depthStart: number; depthEnd: number; bayStart: number; baySpan: number; label?: string }> = [
    {
      depthStart: hasRoom ? z1Start : Math.max(0, Math.min(...packed.segs.map((s) => s.d1), ...packed.aisleIntervals.map((a) => a[0]), 0)),
      depthEnd: hasRoom ? Math.min(z1End, Math.max(z1Start + z1DepthLen, ...packed.segs.map((s) => s.d2), ...packed.aisleIntervals.map((a) => a[1]))) : Math.max(...packed.segs.map((s) => s.d2), ...packed.aisleIntervals.map((a) => a[1]), walkingMm),
      bayStart,
      baySpan: systemSpan,
      label: usePostPillar && blockingEndPillar ? 'ZONE A' : undefined,
    },
  ]

  // Optional Zone B using empty space before a blockingStartPillar or after a blockingEndPillar
  if (usePostPillar && (blockingEndPillar || blockingStartPillar)) {
    const useStartPocket = Boolean(
      blockingStartPillar && (!blockingEndPillar || blockingStartPillar.x + blockingStartPillar.y >= 1500),
    )
    const refPil = useStartPocket ? blockingStartPillar! : blockingEndPillar!
    let pocketStart = useStartPocket
      ? 0
      : (orientation === 'vertical' ? refPil.x + refPil.w : refPil.y + refPil.h) + 40
    let pocketEnd = useStartPocket
      ? (orientation === 'vertical' ? refPil.x : refPil.y) - 40
      : depthRunRaw

    let z2DoorReserveStart = 0
    let z2DoorReserveEnd = 0
    for (const d of activeDoors) {
      const clr = getDoorClearDepth(d)
      if (clr <= 0) continue
      const z = getDoorSwingZone(d, effRoomX, effRoomY)
      if (orientation === 'vertical') {
        if (d.wall === 'right' && z.y1 < bayEnd - 5 && z.y2 > bayStart + 5) z2DoorReserveEnd = Math.max(z2DoorReserveEnd, clr)
        if (d.wall === 'left' && z.y1 < bayEnd - 5 && z.y2 > bayStart + 5) z2DoorReserveStart = Math.max(z2DoorReserveStart, clr)
      } else {
        if (d.wall === 'top' && z.x1 < bayEnd - 5 && z.x2 > bayStart + 5) z2DoorReserveEnd = Math.max(z2DoorReserveEnd, clr)
        if (d.wall === 'bottom' && z.x1 < bayEnd - 5 && z.x2 > bayStart + 5) z2DoorReserveStart = Math.max(z2DoorReserveStart, clr)
      }
    }
    if (useStartPocket) pocketStart += z2DoorReserveStart
    else pocketEnd -= z2DoorReserveEnd

    const z2Start = pocketStart
    const z2End = pocketEnd
    const z2Len = z2End - z2Start
    if (z2Len >= sffuDepth + dfmuDepth + walkingMm) {
      const z2Avail = Math.max(0, z2Len - walkingMm - sffuDepth - sfmuDepth)
      const z2Dfmus = Math.max(1, Math.floor(z2Avail / dfmuDepth))
      const z2Units: CompactorUnitSpec[] = [
        applyFaceOverrides({ label: 'Z2-SFFU 01', type: 'SFFU', depth: sffuDepth, faces: 1 }, params.unitFaceDepths),
        ...Array.from({ length: z2Dfmus }, (_, idx) =>
          applyFaceOverrides({
            label: `Z2-DFMU 0${idx + 1}`,
            type: 'DFMU' as UnitType,
            depth: dfmuDepth,
            faces: 2,
          }, params.unitFaceDepths),
        ),
        applyFaceOverrides({ label: 'Z2-SFMU 01', type: 'SFMU', depth: sfmuDepth, faces: 1 }, params.unitFaceDepths),
      ]
      const z2Used = z2Units.reduce((a, u) => a + u.depth, 0)
      const z2Aisle = Math.max(walkingMm, z2Len - z2Used)
      const z2Packed = packDepthSegments(z2Len, z2Units, 'sfmu', z2Aisle, false, true, false, z2Start)
      units.push(...z2Units)
      unitsDepthSum += z2Used
      for (const s of z2Packed.segs) {
        positionedUnits.push(
          orientation === 'horizontal'
            ? { x1: bayStart, y1: s.d1, x2: bayEnd, y2: s.d2, unit: s.unit, label: s.unit.label, type: s.unit.type, depth: s.unit.depth }
            : { x1: s.d1, y1: bayStart, x2: s.d2, y2: bayEnd, unit: s.unit, label: s.unit.label, type: s.unit.type, depth: s.unit.depth },
        )
      }
      for (const [a1, a2] of z2Packed.aisleIntervals) {
        aisleBoxes.push(
          orientation === 'horizontal'
            ? { x1: bayStart, y1: a1, x2: bayEnd, y2: a2, width: Math.round(a2 - a1) }
            : { x1: a1, y1: bayStart, x2: a2, y2: bayEnd, width: Math.round(a2 - a1) },
        )
      }
      blockZones.push({
        depthStart: z2Start,
        depthEnd: z2End,
        bayStart,
        baySpan: systemSpan,
        label: 'ZONE B',
      })
    }
  }

  const aisleBox = aisleBoxes[0] || { x1: bayStart, y1: 0, x2: bayEnd, y2: 0, width: 0 }
  const totalFaces = units.reduce((a, u) => a + u.faces, 0)
  const numBays = bayWidths.length
  const bodies = totalFaces * numBays

  // Height formula: if direct System Height entered use it; else Room H - Top Space; Body H = Total H - Trolley+Track; Compartment H = (Body H - Top Space) / N
  const heightMm = directSysH > 0 ? Math.max(600, Math.round(directSysH)) : Math.max(1200, safeRoomH - topClearMm)
  const trackH = baseTrackMm >= 140 ? Math.round(baseTrackMm * 0.375) : Math.round(baseTrackMm * (25 / 60))
  const baseH = Math.max(0, baseTrackMm - trackH)
  const bodyH = Math.max(400, heightMm - (trackH + baseH))
  const netShelfH = Math.max(200, bodyH - topClearMm)
  const compartments =
    params.compartmentsPref === 'auto'
      ? Math.max(4, Math.min(9, Math.round(netShelfH / 400)))
      : Math.max(2, Math.min(12, Number(params.compartmentsPref) || 7))
  const pitch = netShelfH / compartments
  const totalShelves = bodies * compartments
  const filesPerRow = bayWidths.reduce((a, w) => a + filesPerShelfForBay(w), 0)
  const approxFiles = filesPerRow * totalFaces * compartments

  const handleBox =
    isStaticSingleFixed || effHandleDepth <= 0
      ? { x1: 0, y1: 0, x2: 0, y2: 0, label: 'Handle Swing' }
      : orientation === 'horizontal'
        ? handleSide === 'start'
          ? { x1: Math.max(0, bayStart - effHandleDepth), y1: mainMinD, x2: bayStart, y2: mainMaxD, label: 'Handle Swing' }
          : { x1: bayEnd, y1: mainMinD, x2: Math.min(effRoomX, bayEnd + effHandleDepth), y2: mainMaxD, label: 'Handle Swing' }
        : handleSide === 'start'
          ? { x1: mainMinD, y1: Math.max(0, bayStart - effHandleDepth), x2: mainMaxD, y2: bayStart, label: 'Handle Swing' }
          : { x1: mainMinD, y1: bayEnd, x2: mainMaxD, y2: Math.min(effRoomY, bayEnd + effHandleDepth), label: 'Handle Swing' }

  const effTrackBarW = Math.max(10, Math.min(120, Math.round(Number(params.trackBarWidthMm ?? 28))))
  const trackOffsets = isStaticSingleFixed ? [] : computeTrackPositions(systemSpan, trackCount, trackSideOffset)
  const trackObstructionRects: Array<{ x1: number; y1: number; x2: number; y2: number; label: string }> = []
  if (hasRoom && !isStaticSingleFixed) {
    for (const bz of blockZones) {
      for (let ti = 0; ti < trackOffsets.length; ti++) {
        const tPos = bz.bayStart + trackOffsets[ti]
        trackObstructionRects.push(
          orientation === 'horizontal'
            ? { x1: tPos, y1: bz.depthStart, x2: tPos + effTrackBarW, y2: bz.depthEnd, label: `Track ${ti + 1}` }
            : { x1: bz.depthStart, y1: tPos, x2: bz.depthEnd, y2: tPos + effTrackBarW, label: `Track ${ti + 1}` },
        )
      }
    }
  }

  const cleanRoomPoly = hasRoom ? normalizeRoomPolygon(params.roomPolygon) : undefined
  const activeCollisionTargets = isStaticSingleFixed || effHandleDepth <= 0 ? positionedUnits : [...positionedUnits, handleBox]
  const clashes =
    hasRoom || activeDoors.length > 0 || activePillars.length > 0 || peerSysObstacles.length > 0
      ? checkAllDoorCollisions(effRoomX, effRoomY, activeCollisionTargets, activeDoors, allLayoutObstacles, trackObstructionRects)
      : []
  if (cleanRoomPoly && cleanRoomPoly.length >= 3) {
    for (const u of positionedUnits) {
      if (!isRectInsideRoomPolygon(u.x1, u.y1, u.x2, u.y2, cleanRoomPoly)) {
        clashes.push(`Unit ${u.label} crosses slanted/cutout room wall!`)
        break
      }
    }
    if (!isStaticSingleFixed && effHandleDepth > 0 && !isRectInsideRoomPolygon(handleBox.x1, handleBox.y1, handleBox.x2, handleBox.y2, cleanRoomPoly)) {
      clashes.push('Handle reach/standing space crosses slanted/cutout room wall!')
    }
    for (const tr of trackObstructionRects) {
      if (!isRectInsideRoomPolygon(tr.x1, tr.y1, tr.x2, tr.y2, cleanRoomPoly)) {
        clashes.push(`${tr.label} crosses slanted/cutout room wall!`)
        break
      }
    }
  }
  const minTrackStart = isStaticSingleFixed ? 0 : (handleSide === 'start' ? (effHandleDepth <= 0 ? Math.min(100, effBackGap) : 100) : Math.min(100, effBackGap))
  const minTrackEnd = isStaticSingleFixed ? 0 : (handleSide === 'end' ? (effHandleDepth <= 0 ? Math.min(100, effBackGap) : 100) : Math.min(100, effBackGap))
  if (hasRoom) {
    const neededAisles = Math.max(1, aisleBoxes.length)
    const totalAisleSum = aisleBoxes.reduce((a, b) => a + b.width, 0)
    const fitsRoomDepth = isStaticSingleFixed
      ? unitsDepthSum <= z1DepthLen + 2
      : blockZones.length > 1
        ? z1Start + units.filter((u) => !u.label.startsWith('Z2-')).reduce((a, u) => a + u.depth, 0) + walkingMm <= z1End + 2
        : unitsDepthSum + (splitParts >= 2 ? 2 * (splitParts - 1) * walkingMm : walkingMm) <= z1DepthLen + 2
    const fitsRoomBay = bayStart >= minTrackStart - 2 && bayEnd + minTrackEnd <= bayWallLen + 2
    if (!fitsRoomDepth && (isStaticSingleFixed || totalAisleSum < neededAisles * walkingMm - 5)) {
      clashes.push(isStaticSingleFixed ? `Unit (${unitsDepthSum} mm) exceeds ${z1DepthLen} mm zone` : `Units + Walking Aisle exceeds available ${z1DepthLen} mm zone`)
    }
    if (!fitsRoomBay) clashes.push(`Bays${isStaticSingleFixed ? '' : ' + track'} (${bayStart - minTrackStart}..${bayEnd + minTrackEnd} mm) exceeds ${bayWallLen} mm wall`)
  }

  const handleClearMm = isStaticSingleFixed ? 0 : (handleSide === 'start' ? bayStart : Math.round(bayWallLen - bayEnd))
  const handleAfterMm = isStaticSingleFixed ? 0 : Math.max(0, Math.round(handleClearMm - effHandleDepth))

  // Real-world door-to-handle accessibility & engineering validation checks
  let recommendedHandleSide: 'start' | 'end' | null = null
  if (hasRoom && activeDoors.length > 0) {
    if (orientation === 'horizontal') {
      const hasLeftDoor = activeDoors.some((d) => d.wall === 'left')
      const hasRightDoor = activeDoors.some((d) => d.wall === 'right')
      if (hasLeftDoor && !hasRightDoor) recommendedHandleSide = 'start'
      else if (hasRightDoor && !hasLeftDoor) recommendedHandleSide = 'end'
      else if (!hasLeftDoor && !hasRightDoor) {
        const avgMidX = activeDoors.reduce((s, d) => s + d.offset + d.width / 2, 0) / activeDoors.length
        recommendedHandleSide = avgMidX <= effRoomX / 2 ? 'start' : 'end'
      }
    } else {
      const hasBotDoor = activeDoors.some((d) => d.wall === 'bottom')
      const hasTopDoor = activeDoors.some((d) => d.wall === 'top')
      if (hasBotDoor && !hasTopDoor) recommendedHandleSide = 'start'
      else if (hasTopDoor && !hasBotDoor) recommendedHandleSide = 'end'
      else if (!hasBotDoor && !hasTopDoor) {
        const avgMidY = activeDoors.reduce((s, d) => s + d.offset + d.width / 2, 0) / activeDoors.length
        recommendedHandleSide = avgMidY <= effRoomY / 2 ? 'start' : 'end'
      }
    }
  }

  const outOfWallDoorMsg: string[] = []
  if (hasRoom) {
    activeDoors.forEach((d, idx) => {
      const wallMax = d.wall === 'left' || d.wall === 'right' ? effRoomY : effRoomX
      if (d.offset < 0 || d.offset + d.width > wallMax + 1) {
        outOfWallDoorMsg.push(`Door ${idx + 1} (${d.wall}, ${d.offset}..${d.offset + d.width} mm) extends outside ${wallMax} mm wall!`)
      }
    })
  }
  const allClashes = [...clashes, ...outOfWallDoorMsg]

  const fitsRoomWidth = !hasRoom || (bayStart >= minTrackStart - 2 && bayEnd + minTrackEnd <= bayWallLen + 2)
  const minRequiredAisleSum = Math.max(1, aisleBoxes.length) * walkingMm
  const fitsRoomLength = !hasRoom || (isStaticSingleFixed ? unitsDepthSum <= depthRunMm + 2 : unitsDepthSum + minRequiredAisleSum <= depthRunMm + 2)
  const fitsCeiling = !(hasRoom && params.roomH && params.roomH > 0 && heightMm + topClearMm > params.roomH + 1)
  const bayOutOfRange = bayWidths.find((bw) => bw < 450 || bw > 1500)
  const minTrackGap =
    trackOffsets.length >= 2
      ? Math.min(...trackOffsets.slice(1).map((v, i) => v - trackOffsets[i]))
      : 0

  const handleSideHuman =
    orientation === 'horizontal' ? (handleSide === 'start' ? 'Left' : 'Right') : handleSide === 'start' ? 'Bottom' : 'Top'
  const recSideHuman =
    recommendedHandleSide === null
      ? null
      : orientation === 'horizontal'
        ? recommendedHandleSide === 'start'
          ? 'Left'
          : 'Right'
        : recommendedHandleSide === 'start'
          ? 'Bottom'
          : 'Top'

  const doorAccessMismatch = Boolean(!isStaticSingleFixed && hasRoom && recommendedHandleSide && handleSide !== recommendedHandleSide)
  const explicitHandleAfter = params.handleAfterMm !== undefined ? Math.max(0, Number(params.handleAfterMm)) : undefined
  const hardHandleMin = effHandleDepth + (explicitHandleAfter !== undefined ? Math.min(250, explicitHandleAfter) : 250)
  const minHandleWalk = Math.max(
    hardHandleMin,
    effHandleDepth + (explicitHandleAfter !== undefined ? Math.min(400, Math.max(100, explicitHandleAfter)) : 400),
  )

  const validations: CadValidationItem[] = [
    {
      key: 'room_width',
      label: 'Room / Track Width',
      status: fitsRoomWidth ? 'ok' : 'error',
      message: fitsRoomWidth
        ? hasRoom
          ? `Fits ${bayWallLen} mm wall (${systemSpan} mm bays${isStaticSingleFixed ? '' : ' + 200 mm track overhangs'}).`
          : `Open-floor width ${systemSpan} mm${isStaticSingleFixed ? '' : ` (${systemSpan + 200} mm total tracks)`}.`
        : `Bays${isStaticSingleFixed ? '' : ' + tracks'} (${bayStart - minTrackStart}..${bayEnd + minTrackEnd} mm) exceed ${bayWallLen} mm wall!`,
    },
    {
      key: 'room_length',
      label: 'Units + Aisle Length',
      status: fitsRoomLength ? 'ok' : 'error',
      message: fitsRoomLength
        ? `${units.length} ${units.length === 1 ? 'unit' : 'units'} (${unitsDepthSum} mm) + ${aisleBox.width} mm ${isStaticSingleFixed ? 'front space' : 'aisle'} fit inside ${depthRunMm} mm.`
        : isStaticSingleFixed
          ? `Unit depth (${unitsDepthSum} mm) exceeds ${depthRunMm} mm!`
          : `Units (${unitsDepthSum} mm) + walking aisle (${walkingMm} mm) = ${unitsDepthSum + walkingMm} mm exceeds ${depthRunMm} mm!`,
    },
    {
      key: 'room_height',
      label: 'Height & Ceiling',
      status: heightMm < 1200 || bodyH < 400 || !fitsCeiling ? 'error' : 'ok',
      message:
        heightMm < 1200
          ? `Total height ${heightMm} mm is below realistic 1200 mm minimum.`
          : bodyH < 400
            ? `Body height ${bodyH} mm is too small after deducting ${baseTrackMm} mm base/track.`
            : !fitsCeiling
              ? `Compactor (${heightMm} mm) + ${topClearMm} mm clearance exceeds ${params.roomH} mm ceiling!`
              : `${heightMm} mm total (${bodyH} mm body, ${baseTrackMm} mm trolley/track).`,
    },
    {
      key: 'doors',
      label: 'Door Swing & Clearance',
      status: outOfWallDoorMsg.length > 0 || clashes.some((c) => c.startsWith('Door')) ? 'error' : 'ok',
      message:
        outOfWallDoorMsg[0] ||
        clashes.find((c) => c.startsWith('Door')) ||
        (activeDoors.length === 0
          ? 'No door added (clear perimeter).'
          : `All ${activeDoors.length} ${activeDoors.length === 1 ? 'door' : 'doors'} clear — zero swing/gap interference.`),
    },
    ...(cleanRoomPoly
      ? [
          {
            key: 'slanted_wall' as const,
            label: 'Angled / Cutout Room Wall',
            status: clashes.some((c) => c.includes('slanted/cutout')) ? ('error' as const) : ('ok' as const),
            message:
              clashes.find((c) => c.includes('slanted/cutout')) ||
              `Fits cleanly inside ${cleanRoomPoly.length}-point sloped/cutout room boundary.`,
          },
        ]
      : []),
    ...(activePillars.length > 0
      ? [
          {
            key: 'pillars' as const,
            label: 'Pillars / Columns',
            status: clashes.some((c) => c.startsWith('Pillar')) ? ('error' as const) : ('ok' as const),
            message:
              clashes.find((c) => c.startsWith('Pillar')) ||
              `All ${activePillars.length} ${activePillars.length === 1 ? 'pillar' : 'pillars'} clear — zero unit clash.`,
          },
        ]
      : []),
    ...(peerSysObstacles.length > 0
      ? [
          {
            key: 'system_overlap' as const,
            label: 'System Spacing',
            status: clashes.some((c) => c.toLowerCase().includes('system')) ? ('error' as const) : ('ok' as const),
            message:
              clashes.find((c) => c.toLowerCase().includes('system')) ||
              `Clear of all ${peerSysObstacles.length} other placed system(s) — zero overlap.`,
          },
        ]
      : []),
    {
      key: 'handle_side',
      label: 'Handle Side & Access',
      status:
        isStaticSingleFixed
          ? 'ok'
          : hasRoom && handleClearMm < hardHandleMin
            ? 'error'
            : doorAccessMismatch || (hasRoom && handleClearMm < minHandleWalk && (explicitHandleAfter === undefined || handleAfterMm < explicitHandleAfter))
              ? 'warn'
              : 'ok',
      message:
        isStaticSingleFixed
          ? 'Static fixed unit — opens directly into adjacent room/corridor (no side handle required).'
          : hasRoom && handleClearMm < hardHandleMin
            ? `Only ${handleClearMm} mm on ${handleSideHuman} side — impossible for operator to stand & turn ${effHandleDepth} mm handle (need ≥ ${minHandleWalk} mm).`
            : doorAccessMismatch
              ? `Door enters on ${recSideHuman} side while handles are on ${handleSideHuman} side — switch Handle Side to ${recSideHuman} (or Auto) for realistic direct access.`
              : hasRoom && handleClearMm < minHandleWalk
                ? `Tight ${handleSideHuman} handle space (${handleClearMm} mm; recommend ≥ ${minHandleWalk} mm).`
                : `${handleSideHuman} handles (${effHandleDepth} mm + ${handleAfterMm} mm standing = ${handleClearMm} mm clear).`,
    },
    {
      key: 'aisle',
      label: 'Walking Aisle',
      status:
        units.some((u) => u.type === 'DFMU' || u.type === 'SFMU') && aisleBox.width < 550
          ? 'error'
          : units.some((u) => u.type === 'DFMU' || u.type === 'SFMU') && aisleBox.width < 750
            ? 'warn'
            : 'ok',
      message:
        isStaticSingleFixed && aisleBox.width < 550
          ? `${aisleBox.width} mm front clear + adjacent open room/SFMU closing corridor.`
          : aisleBox.width < 550
            ? `Aisle (${aisleBox.width} mm) is narrower than 550 mm — too narrow for human entry!`
            : aisleBox.width < 750
              ? `Aisle (${aisleBox.width} mm) is tight — 750–900 mm recommended.`
              : `${aisleBox.width} mm walkable aisle.`,
    },
    {
      key: 'bays',
      label: 'Bay Widths',
      status: bayOutOfRange !== undefined || (hasRoom && numBays > maxRealisticBays) ? 'error' : 'ok',
      message:
        bayOutOfRange !== undefined
          ? `Bay width ${bayOutOfRange} mm is outside realistic 450–1500 mm range.`
          : hasRoom && numBays > maxRealisticBays
            ? `${numBays} bays (${systemSpan} mm) exceeds standard ${maxRealisticBays}-bay manufacturing limit — switch Bay Direction or reduce bays.`
            : `${numBays} ${numBays === 1 ? 'bay' : 'bays'} (${bayWidths.join(' + ')} = ${systemSpan} mm).`,
    },
    {
      key: 'compartments',
      label: 'Compartment Pitch',
      status: pitch < 240 ? 'warn' : 'ok',
      message:
        pitch < 240
          ? `Pitch ${Math.round(pitch)} mm is below standard 350 mm box-file height.`
          : `${compartments} compartments @ ${Math.round(pitch)} mm each.`,
    },
    {
      key: 'tracks',
      label: 'Track Layout',
      status: trackCount < 2 || (trackOffsets.length >= 2 && minTrackGap < 250) ? 'error' : 'ok',
      message:
        trackCount < 2
          ? 'At least 2 tracks are required.'
          : trackOffsets.length >= 2 && minTrackGap < 250
            ? `Track spacing (${minTrackGap} mm) is too narrow.`
            : `${trackCount} tracks @ ${trackSideOffset} mm edge offset.`,
    },
  ]

  const now = new Date()
  const dateStr = `${String(now.getDate()).padStart(2, '0')}-${String(now.getMonth() + 1).padStart(2, '0')}-${now.getFullYear()}`

  return {
    optionTitle: labelPrefix,
    systemLabel: params.systemLabel || '',
    setCount: cadSetCount(params.setCount),
    topClearMm,
    baseTrackMm,
    handleDepthMm: effHandleDepth,
    handleAfterMm,
    backGapMm: effBackGap,
    orientation,
    endTypeMode,
    aisleSide,
    aisleGapMode: effAisleGapMode,
    splitParts: usePillarAsDffu ? 2 : splitParts,
    splitAtPillarAsDffu: usePillarAsDffu,
    usePostPillarSpace: usePostPillar,
    handleSide,
    handleClearMm,
    clientName,
    projectName: 'COMPACTOR STORAGE SYSTEM',
    date: dateStr,
    drawingNo: dwgNo,
    drawingName: (params.drawingName || '').trim(),
    roomWidthX: effRoomX,
    roomLengthY: effRoomY,
    roomHeightH: safeRoomH,
    ...(cleanRoomPoly ? { roomPolygon: cleanRoomPoly } : {}),
    hasRoom,
    hasRoomHeight,
    bayWidths,
    systemSpan,
    bayStartOffset: bayStart,
    maxAvailableBaySpanMm: hasRoom ? Math.max(0, Math.round(env.bayEndLimit - env.bayStartOffset)) : 0,
    compartments,
    heightMm,
    bodyHeightMm: bodyH,
    baseHeightMm: baseH,
    trackHeightMm: trackH,
    compartmentPitchMm: pitch,
    aisleWidthMm: aisleBox.width,
    walkingMinMm: walkingMm,
    dfmuCount,
    units,
    positionedUnits,
    aisleBox,
    aisleBoxes,
    blockZones,
    totalFaces,
    bodies,
    totalShelves,
    approxFiles,
    doors,
    pillars: activePillars,
    clashes: allClashes,
    validations,
    recommendedHandleSide,
    trackCount,
    trackSideOffset,
    trackBarWidthMm: effTrackBarW,
    trackLengthExtraMm: Math.round(Number(params.trackLengthExtraMm ?? 0)),
    dashedElevation: params.dashedElevation,
    trackOffsets,
    unitTextSizes: params.unitTextSizes,
    planLabelSizeMm: params.planLabelSizeMm,
    sketchEntities: params.sketchEntities,
    extraNotes: params.extraNotes,
    viewOffsets: params.viewOffsets,
    tableOverrides: params.tableOverrides,
  }
}

export function solveCompactorCadLayouts(params: CompactorCadParams): CompactorCadResult[] {
  const orientations: Array<'horizontal' | 'vertical'> =
    params.orientationPref === 'auto' ? ['horizontal', 'vertical'] : [params.orientationPref]
  const aisleSides: Array<'start' | 'end'> = params.aisleSidePref === 'auto' ? ['start', 'end'] : [params.aisleSidePref]
  const handleSides: Array<'start' | 'end'> = params.handleSidePref === 'auto' ? ['end', 'start'] : [params.handleSidePref]
  const endModes: Array<Exclude<EndUnitPref, 'auto'>> =
    params.endUnitPref === 'auto'
      ? (Number(params.splitParts || 1) >= 2 || params.splitAtPillarAsDffu || params.includeStartSffu === false
          ? ['sfmu', 'dual_sfmu', 'dfmu_door', 'dual_sffu']
          : ['sfmu', 'dfmu_door', 'dual_sffu'])
      : [params.endUnitPref]
  const hasPillars = Boolean((params.pillars || []).some((p) => p.w > 0 && p.h > 0))
  const clipModes: boolean[] = hasPillars && !params.splitAtPillarAsDffu ? [true, false] : [false]

  const candidates: CompactorCadResult[] = []
  const seenCandKey = new Set<string>()
  const pushUnique = (c: CompactorCadResult) => {
    const key = `${c.orientation}|${c.endTypeMode}|${c.aisleSide}|${c.handleSide}|${c.usePostPillarSpace}|${c.splitAtPillarAsDffu}|${c.bayWidths.join('+')}|${c.units.map((u) => `${u.label}:${u.depth}`).join(',')}|${c.aisleWidthMm}`
    if (!seenCandKey.has(key)) {
      seenCandKey.add(key)
      candidates.push(c)
    }
  }

  for (const orient of orientations) {
    for (const aSide of aisleSides) {
      for (const hSide of handleSides) {
        for (const em of endModes) {
          const emLabel =
            em === 'sfmu'
              ? 'SFMU'
              : em === 'dual_sfmu'
                ? 'Dual SFMU'
                : em === 'dfmu_door'
                  ? 'DFMU-D'
                  : em === 'none'
                    ? 'DFMU Only'
                    : 'Dual SFFU'
          const oriLabel = orient === 'horizontal' ? 'H' : 'V'
          const dirTag =
            orient === 'horizontal'
              ? `${aSide === 'start' ? 'Aisle-Bot' : 'Aisle-Top'} · Hdl-${hSide === 'start' ? 'L' : 'R'}`
              : `${aSide === 'start' ? 'Aisle-L' : 'Aisle-R'} · Hdl-${hSide === 'start' ? 'Bot' : 'Top'}`

          for (const noDepthClip of clipModes) {
            const tag = noDepthClip ? `${oriLabel} · ${emLabel} (${dirTag} · Full-Run)` : `${oriLabel} · ${emLabel} (${dirTag})`
            pushUnique(solveCandidate(params, orient, em, aSide, hSide, tag, null, noDepthClip))
          }

          if (params.autoUnits && params.roomX > 0 && params.roomY > 0) {
            let aisleNeeded = params.walkingMm
            for (const d of params.doors) {
              const z = getDoorSwingZone(d, params.roomX, params.roomY)
              const clr = getDoorClearDepth(d)
              if (clr <= 0) continue
              if (orient === 'horizontal') {
                if (
                  (d.wall === 'left' || d.wall === 'right') &&
                  ((aSide === 'start' && d.offset < 1200) || (aSide === 'end' && d.offset + d.width > params.roomY - 1200))
                ) {
                  aisleNeeded = Math.max(aisleNeeded, aSide === 'start' ? z.y2 : params.roomY - z.y1)
                }
                if ((aSide === 'start' && d.wall === 'bottom') || (aSide === 'end' && d.wall === 'top')) {
                  aisleNeeded = Math.max(aisleNeeded, clr)
                }
              } else {
                if (
                  (d.wall === 'top' || d.wall === 'bottom') &&
                  ((aSide === 'start' && d.offset < 1200) || (aSide === 'end' && d.offset + d.width > params.roomX - 1200))
                ) {
                  aisleNeeded = Math.max(aisleNeeded, aSide === 'start' ? z.x2 : params.roomX - z.x1)
                }
                if ((aSide === 'start' && d.wall === 'left') || (aSide === 'end' && d.wall === 'right')) {
                  aisleNeeded = Math.max(aisleNeeded, clr)
                }
              }
            }
            const depthRunMm = orient === 'vertical' ? params.roomX : params.roomY
            if (aisleNeeded > params.walkingMm + 5 && aisleNeeded <= depthRunMm - 950) {
              for (const noDepthClip of clipModes) {
                const tag = noDepthClip
                  ? `${oriLabel} · ${emLabel} (${dirTag}, Gap-Aisle · Full-Run)`
                  : `${oriLabel} · ${emLabel} (${dirTag}, Gap-Aisle)`
                pushUnique(solveCandidate(params, orient, em, aSide, hSide, tag, aisleNeeded, noDepthClip))
              }
            }
          }
        }
      }
    }
  }

  // When a narrow zone/pocket (< 1250 mm deep) is being solved automatically, also evaluate static single-unit wall bays (SFFU / DFMU-D with 0 DFMUs)
  const effSpanX = params.zoneRect && params.zoneRect.w > 0 ? params.zoneRect.w : params.roomX
  const effSpanY = params.zoneRect && params.zoneRect.h > 0 ? params.zoneRect.h : params.roomY
  if (effSpanX > 0 && effSpanY > 0 && Math.min(effSpanX, effSpanY) < 1250) {
    for (const orient of orientations) {
      const depthHere = orient === 'vertical' ? effSpanX : effSpanY
      if (depthHere < 1250) {
        const oriLabel = orient === 'horizontal' ? 'H' : 'V'
        for (const aSide of aisleSides) {
          pushUnique(
            solveCandidate(
              { ...params, autoUnits: false, manualDfmuQty: 0, includeStartSffu: false, endUnitPref: 'dfmu_door' },
              orient,
              'dfmu_door',
              aSide,
              'start',
              `${oriLabel} · Static DFMU-D (Open-${aSide === 'start' ? (orient === 'vertical' ? 'L' : 'Bot') : (orient === 'vertical' ? 'R' : 'Top')})`,
              0,
              false,
            ),
          )
          pushUnique(
            solveCandidate(
              { ...params, autoUnits: false, manualDfmuQty: 0, includeStartSffu: true, endUnitPref: 'none' },
              orient,
              'none',
              aSide,
              'start',
              `${oriLabel} · Static SFFU (Open-${aSide === 'start' ? (orient === 'vertical' ? 'L' : 'Bot') : (orient === 'vertical' ? 'R' : 'Top')})`,
              0,
              false,
            ),
          )
        }
      }
    }
  }

  candidates.sort((a, b) => {
    const aErr = a.validations.filter((v) => v.status === 'error').length
    const bErr = b.validations.filter((v) => v.status === 'error').length
    if (aErr !== bErr) return aErr - bErr
    if ((a.clashes.length === 0) !== (b.clashes.length === 0)) return a.clashes.length === 0 ? -1 : 1
    const aDoorMatch = a.recommendedHandleSide ? (a.handleSide === a.recommendedHandleSide ? 1 : 0) : 1
    const bDoorMatch = b.recommendedHandleSide ? (b.handleSide === b.recommendedHandleSide ? 1 : 0) : 1
    if (aDoorMatch !== bDoorMatch) return bDoorMatch - aDoorMatch
    const aWarn = a.validations.filter((v) => v.status === 'warn').length
    const bWarn = b.validations.filter((v) => v.status === 'warn').length
    if (aWarn !== bWarn) return aWarn - bWarn
    return b.approxFiles - a.approxFiles || b.bodies - a.bodies || (a.aisleSide === 'start' ? -1 : 1)
  })
  return candidates
}

export interface MaxCapacityOptimizationLocks {
  lockDepths?: boolean
  lockBays?: boolean
  lockUnits?: boolean
}

/**
 * Evaluates standard DFMU depths (610 / 762 / custom), orientations, handle sides, and end units
 * around the user's locked preferences to find the highest Box-File-capacity clash-free layouts.
 */
export function autoOptimizeBestMaxFiles(
  baseParams: CompactorCadParams,
  locks: MaxCapacityOptimizationLocks = {},
): CompactorCadResult[] {
  const dfmuDepthCandidates = locks.lockDepths
    ? [baseParams.dfmuDepth]
    : Array.from(new Set([baseParams.dfmuDepth || 610, 610, 762].filter((d) => d >= 300)))
  const hasPillars = Boolean((baseParams.pillars || []).some((p) => p.w > 0 && p.h > 0))
  const postPillarVariants =
    hasPillars && baseParams.usePostPillarSpace === undefined ? [true, false] : [Boolean(baseParams.usePostPillarSpace)]
  const splitDffuVariants =
    hasPillars && baseParams.splitAtPillarAsDffu === undefined ? [false, true] : [Boolean(baseParams.splitAtPillarAsDffu)]
  const allCandidates: CompactorCadResult[] = []
  const seenKey = new Set<string>()

  const cleanPoly = normalizeRoomPolygon(baseParams.roomPolygon)
  const zoneVariants: Array<RoomZoneRect | undefined> = [baseParams.zoneRect]
  if (cleanPoly && !baseParams.zoneRect && !baseParams.zoneUnplaced && baseParams.roomX > 0 && baseParams.roomY > 0) {
    const clearSubZones = findLargestClearPolygonRects(
      baseParams.roomX,
      baseParams.roomY,
      cleanPoly,
      baseParams.pillars || [],
      baseParams.doors || [],
      baseParams.otherSystemBoxes || [],
    )
    for (const cz of clearSubZones) zoneVariants.push(cz)
  }

  for (const dDepth of dfmuDepthCandidates) {
    for (const zVar of zoneVariants) {
      for (const splitDffu of splitDffuVariants) {
        for (const postPillar of (splitDffu ? [false] : postPillarVariants)) {
          const candidateParams: CompactorCadParams = {
            ...baseParams,
            ...(zVar ? { zoneRect: zVar, zoneUnplaced: false } : {}),
            dfmuDepth: dDepth,
            splitAtPillarAsDffu: splitDffu,
            usePostPillarSpace: postPillar,
            autoBays: locks.lockBays ? baseParams.autoBays : true,
            autoUnits: locks.lockUnits ? baseParams.autoUnits : true,
          }
          const solved = solveCompactorCadLayouts(candidateParams)
          for (const r of solved) {
            const zKey = zVar ? `${zVar.x},${zVar.y},${zVar.w},${zVar.h}` : 'full'
            const key = `${zKey}|${r.orientation}|${r.endTypeMode}|${r.aisleSide}|${r.aisleGapMode}|${r.splitParts}|${r.splitAtPillarAsDffu}|${r.usePostPillarSpace}|${r.handleSide}|${r.bayWidths.join('+')}|${r.units.map((u) => `${u.type}:${u.depth}`).join(',')}`
            if (!seenKey.has(key)) {
              seenKey.add(key)
              allCandidates.push(r)
            }
          }
        }
      }
    }
  }

  allCandidates.sort((a, b) => {
    const aErr = a.validations.filter((v) => v.status === 'error').length
    const bErr = b.validations.filter((v) => v.status === 'error').length
    if (aErr !== bErr) return aErr - bErr
    if ((a.clashes.length === 0) !== (b.clashes.length === 0)) return a.clashes.length === 0 ? -1 : 1
    const aDoorMatch = a.recommendedHandleSide ? (a.handleSide === a.recommendedHandleSide ? 1 : 0) : 1
    const bDoorMatch = b.recommendedHandleSide ? (b.handleSide === b.recommendedHandleSide ? 1 : 0) : 1
    if (aDoorMatch !== bDoorMatch) return bDoorMatch - aDoorMatch
    const aWarn = a.validations.filter((v) => v.status === 'warn').length
    const bWarn = b.validations.filter((v) => v.status === 'warn').length
    if (aWarn !== bWarn) return aWarn - bWarn
    return b.approxFiles - a.approxFiles || b.bodies - a.bodies
  })

  return allCandidates
}

export interface DragPlacementResult {
  ok: boolean
  zoneRect?: RoomZoneRect
  best?: CompactorCadResult
  adjusted?: boolean
  reason?: string
}

/**
 * Evaluates a user-dragged RoomZoneRect against ALL doors (swing + gap), structural pillars,
 * peer placed systems, and realistic manufacturing rules (<=6 bays, >=550 mm aisle, >=2 units).
 * Trims around obstacles if a realistic clash-free compactor fits; otherwise returns ok=false
 * so NO unrealistic/broken system is ever created.
 */
export function placeCompactorInDraggedArea(
  rawZone: RoomZoneRect,
  baseParams: CompactorCadParams,
  locks: MaxCapacityOptimizationLocks = { lockDepths: true },
): DragPlacementResult {
  const roomX = baseParams.roomX
  const roomY = baseParams.roomY
  if (roomX <= 0 || roomY <= 0) {
    return { ok: false, reason: 'Enter Room Width & Length before dragging an area.' }
  }
  const clampedRaw: RoomZoneRect = {
    x: Math.max(0, Math.min(roomX - 100, Math.round(rawZone.x))),
    y: Math.max(0, Math.min(roomY - 100, Math.round(rawZone.y))),
    w: Math.max(0, Math.min(roomX - Math.max(0, Math.round(rawZone.x)), Math.round(rawZone.w))),
    h: Math.max(0, Math.min(roomY - Math.max(0, Math.round(rawZone.y)), Math.round(rawZone.h))),
  }
  if (Math.min(clampedRaw.w, clampedRaw.h) < 280 || Math.max(clampedRaw.w, clampedRaw.h) < 850) {
    return {
      ok: false,
      reason: `Selected area (${clampedRaw.w} × ${clampedRaw.h} mm) is too small — cannot realistically fit bays or units.`,
    }
  }

  const otherZones: RoomZoneRect[] = (baseParams.otherSystemBoxes || [])
    .filter((p) => p.w > 0 && p.h > 0)
    .map((p) => ({ x: p.x, y: p.y, w: p.w, h: p.h }))

  const doorZones: RoomZoneRect[] = (baseParams.doors || [])
    .map((d) => {
      const clearD = getDoorClearDepth(d)
      if (clearD > 0) {
        const z = getDoorSwingZone(d, roomX, roomY)
        return { x: z.x1, y: z.y1, w: Math.max(0, z.x2 - z.x1), h: Math.max(0, z.y2 - z.y1) }
      }
      // Outward doors with gap=0 still need entry clearance (~400mm) so compactors don't wall shut the doorway
      const off = Math.max(0, d.offset)
      const dw = Math.max(500, d.width)
      const entryD = 400
      if (d.wall === 'left') return { x: 0, y: off, w: entryD, h: Math.min(roomY - off, dw) }
      if (d.wall === 'right') return { x: Math.max(0, roomX - entryD), y: off, w: entryD, h: Math.min(roomY - off, dw) }
      if (d.wall === 'top') return { x: off, y: Math.max(0, roomY - entryD), w: Math.min(roomX - off, dw), h: entryD }
      return { x: off, y: 0, w: Math.min(roomX - off, dw), h: entryD }
    })
    .filter((z) => z.w > 0 && z.h > 0)

  const pillarZones: RoomZoneRect[] = (baseParams.pillars || [])
    .filter((p) => p.w > 0 && p.h > 0)
    .map((p) => ({ x: p.x, y: p.y, w: p.w, h: p.h }))

  const candList: RoomZoneRect[] = []
  const seenCand = new Set<string>()
  const pushCand = (z: RoomZoneRect | null) => {
    if (!z || Math.min(z.w, z.h) < 280 || Math.max(z.w, z.h) < 850) return
    const k = `${z.x}|${z.y}|${z.w}|${z.h}`
    if (!seenCand.has(k)) {
      seenCand.add(k)
      candList.push(z)
    }
  }

  pushCand(otherZones.length > 0 ? trimZoneClearOfObstacles(clampedRaw, roomX, roomY, otherZones, 50) : clampedRaw)
  if (doorZones.length > 0) {
    pushCand(trimZoneClearOfObstacles(clampedRaw, roomX, roomY, [...otherZones, ...doorZones], 50))
  }
  if (pillarZones.length > 0) {
    pushCand(trimZoneClearOfObstacles(clampedRaw, roomX, roomY, [...otherZones, ...doorZones, ...pillarZones], 20))
    pushCand(trimZoneClearOfObstacles(clampedRaw, roomX, roomY, [...otherZones, ...doorZones, ...pillarZones], 0))
  }
  const dragPoly = normalizeRoomPolygon(baseParams.roomPolygon)
  if (dragPoly && !isRectInsideRoomPolygon(clampedRaw.x, clampedRaw.y, clampedRaw.x + clampedRaw.w, clampedRaw.y + clampedRaw.h, dragPoly)) {
    const clearSub = findLargestClearPolygonRects(roomX, roomY, dragPoly, baseParams.pillars || [], baseParams.doors || [], baseParams.otherSystemBoxes || [])
    for (const r of clearSub) {
      const ix1 = Math.max(clampedRaw.x, r.x)
      const iy1 = Math.max(clampedRaw.y, r.y)
      const ix2 = Math.min(clampedRaw.x + clampedRaw.w, r.x + r.w)
      const iy2 = Math.min(clampedRaw.y + clampedRaw.h, r.y + r.h)
      if (Math.min(ix2 - ix1, iy2 - iy1) >= 280 && Math.max(ix2 - ix1, iy2 - iy1) >= 850) {
        pushCand({ x: ix1, y: iy1, w: ix2 - ix1, h: iy2 - iy1 })
      }
    }
  }

  const isRealisticValid = (r: CompactorCadResult) => {
    const isStaticSingle = r.units.length === 1 && !r.units.some((u) => u.type === 'DFMU' || u.type === 'SFMU')
    return (
      r.clashes.length === 0 &&
      r.validations.every((v) => v.status !== 'error') &&
      r.bayWidths.length >= 1 &&
      r.bayWidths.every((bw) => bw >= 450 && bw <= 1500) &&
      (isStaticSingle
        ? r.bodies >= 1
        : r.units.length >= 2 &&
          (r.dfmuCount >= 1 || r.units.some((u) => u.type === 'SFMU' || u.type === 'DFMU-D')) &&
          r.bodies >= 2 &&
          r.aisleBox.width >= 550)
    )
  }

  for (const cand of candList) {
    const explored = autoOptimizeBestMaxFiles(
      {
        ...baseParams,
        zoneUnplaced: false,
        zoneRect: cand,
        autoBays: true,
        autoUnits: true,
        orientationPref: 'auto',
        aisleSidePref: 'auto',
        handleSidePref: 'auto',
        endUnitPref: baseParams.endUnitPref === 'none' ? 'auto' : baseParams.endUnitPref,
        usePostPillarSpace: undefined,
        splitAtPillarAsDffu: undefined,
      },
      locks,
    )
    const bestValid = explored.find(isRealisticValid)
    if (bestValid) {
      const adj =
        cand.x !== clampedRaw.x ||
        cand.y !== clampedRaw.y ||
        cand.w !== clampedRaw.w ||
        cand.h !== clampedRaw.h
      return { ok: true, zoneRect: cand, best: bestValid, adjusted: adj }
    }
  }

  const overlapsBox = (a: RoomZoneRect, b: RoomZoneRect) =>
    a.x < b.x + b.w - 5 && a.x + a.w > b.x + 5 && a.y < b.y + b.h - 5 && a.y + a.h > b.y + 5

  const hitDoors = doorZones.some((d) => overlapsBox(clampedRaw, d))
  const hitPillars = pillarZones.some((p) => overlapsBox(clampedRaw, p))
  const hitOther = otherZones.some((o) => overlapsBox(clampedRaw, o))
  const reasons: string[] = []
  if (hitDoors) reasons.push('Door swing/clearance')
  if (hitPillars) reasons.push('Pillar')
  if (hitOther) reasons.push('another System')

  return {
    ok: false,
    reason:
      reasons.length > 0
        ? `Cannot create system in selected area — blocked by ${reasons.join(' & ')}, leaving insufficient realistic space for bays, units & walking aisle.`
        : `Cannot create realistic compactor inside ${clampedRaw.w} × ${clampedRaw.h} mm — needs more space for bays, units & walking aisle (≥550 mm).`,
  }
}

class DxfBuilder {
  private lines: string[] = []
  private minX = Infinity
  private minY = Infinity
  private maxX = -Infinity
  private maxY = -Infinity

  private track(x: number, y: number) {
    if (!Number.isFinite(x) || !Number.isFinite(y)) return
    if (x < this.minX) this.minX = x
    if (y < this.minY) this.minY = y
    if (x > this.maxX) this.maxX = x
    if (y > this.maxY) this.maxY = y
  }

  private push(c: number | string, v: number | string) {
    this.lines.push(String(c), typeof v === 'number' ? Number(v.toFixed(4)).toString() : String(v))
  }

  line(x1: number, y1: number, x2: number, y2: number, layer: string, color?: number, ltype?: string) {
    this.track(x1, y1)
    this.track(x2, y2)
    this.push(0, 'LINE')
    this.push(8, layer)
    if (ltype) this.push(6, layer === 'ISOMETRIC' && ltype === 'DASHED' ? 'ISO_HIDDEN' : ltype)
    if (color !== undefined) this.push(62, color)
    this.push(10, x1)
    this.push(20, y1)
    this.push(30, 0)
    this.push(11, x2)
    this.push(21, y2)
    this.push(31, 0)
  }

  rect(x: number, y: number, w: number, h: number, layer: string, color?: number) {
    this.polyline(
      [
        [x, y],
        [x + w, y],
        [x + w, y + h],
        [x, y + h],
      ],
      layer,
      true,
      color,
    )
  }

  polyline(pts: Array<[number, number]>, layer: string, closed = false, color?: number) {
    if (pts.length < 2) return
    this.push(0, 'POLYLINE')
    this.push(8, layer)
    if (color !== undefined) this.push(62, color)
    this.push(66, 1)
    this.push(10, 0)
    this.push(20, 0)
    this.push(30, 0)
    this.push(70, closed ? 1 : 0)
    for (const [px, py] of pts) {
      this.track(px, py)
      this.push(0, 'VERTEX')
      this.push(8, layer)
      this.push(10, px)
      this.push(20, py)
      this.push(30, 0)
    }
    this.push(0, 'SEQEND')
    this.push(8, layer)
  }

  circle(cx: number, cy: number, r: number, layer: string, color?: number) {
    this.track(cx - r, cy - r)
    this.track(cx + r, cy + r)
    this.push(0, 'CIRCLE')
    this.push(8, layer)
    if (color !== undefined) this.push(62, color)
    this.push(10, cx)
    this.push(20, cy)
    this.push(30, 0)
    this.push(40, r)
  }

  arc(cx: number, cy: number, r: number, startDeg: number, endDeg: number, layer: string, color?: number) {
    this.track(cx - r, cy - r)
    this.track(cx + r, cy + r)
    this.push(0, 'ARC')
    this.push(8, layer)
    if (color !== undefined) this.push(62, color)
    this.push(10, cx)
    this.push(20, cy)
    this.push(30, 0)
    this.push(40, r)
    this.push(50, startDeg)
    this.push(51, endDeg)
  }

  solidTriangle(x1: number, y1: number, x2: number, y2: number, x3: number, y3: number, layer: string, color?: number) {
    this.track(x1, y1)
    this.track(x2, y2)
    this.track(x3, y3)
    this.push(0, 'SOLID')
    this.push(8, layer)
    if (color !== undefined) this.push(62, color)
    this.push(10, x1)
    this.push(20, y1)
    this.push(30, 0)
    this.push(11, x2)
    this.push(21, y2)
    this.push(31, 0)
    this.push(12, x3)
    this.push(22, y3)
    this.push(32, 0)
    this.push(13, x3)
    this.push(23, y3)
    this.push(33, 0)
  }

  text(
    x: number,
    y: number,
    str: string,
    height: number,
    layer: string,
    opts: { color?: number; rotation?: number; hAlign?: number; vAlign?: number } = {},
  ) {
    const cleanStr = String(str ?? '').replace(/\r?\n/g, ' ')
    if (!cleanStr) return
    this.track(x, y)
    this.push(0, 'TEXT')
    this.push(8, layer)
    if (opts.color !== undefined) this.push(62, opts.color)
    this.push(10, x)
    this.push(20, y)
    this.push(30, 0)
    this.push(40, height)
    this.push(1, cleanStr)
    if (opts.rotation) this.push(50, opts.rotation)
    const hA = opts.hAlign ?? 0
    const vA = opts.vAlign ?? 0
    if (hA !== 0 || vA !== 0) {
      this.push(72, hA)
      this.push(73, vA)
      this.push(11, x)
      this.push(21, y)
      this.push(31, 0)
    }
  }

  dimH(x1: number, x2: number, yOrigin: number, yDim: number, label: string, layer = 'DIMENSIONS', textHeight = 105, color = 1) {
    if (x2 < x1) {
      const t = x1
      x1 = x2
      x2 = t
    }
    const extDir = yDim >= yOrigin ? 1 : -1
    this.line(x1, yOrigin, x1, yDim + extDir * 65, layer, color)
    this.line(x2, yOrigin, x2, yDim + extDir * 65, layer, color)
    this.line(x1, yDim, x2, yDim, layer, color)
    const aLen = Math.min(58, Math.abs(x2 - x1) * 0.18)
    const aHalf = aLen * 0.22
    this.solidTriangle(x1, yDim, x1 + aLen, yDim + aHalf, x1 + aLen, yDim - aHalf, layer, color)
    this.solidTriangle(x2, yDim, x2 - aLen, yDim + aHalf, x2 - aLen, yDim - aHalf, layer, color)
    this.text((x1 + x2) / 2, yDim + (extDir >= 0 ? 70 : -70), label, textHeight, layer, { color, hAlign: 1, vAlign: 2 })
  }

  dimV(xOrigin: number, xDim: number, y1: number, y2: number, label: string, layer = 'DIMENSIONS', textHeight = 105, color = 1) {
    if (y2 < y1) {
      const t = y1
      y1 = y2
      y2 = t
    }
    const extDir = xDim >= xOrigin ? 1 : -1
    this.line(xOrigin, y1, xDim + extDir * 65, y1, layer, color)
    this.line(xOrigin, y2, xDim + extDir * 65, y2, layer, color)
    this.line(xDim, y1, xDim, y2, layer, color)
    const aLen = Math.min(58, Math.abs(y2 - y1) * 0.18)
    const aHalf = aLen * 0.22
    this.solidTriangle(xDim, y1, xDim - aHalf, y1 + aLen, xDim + aHalf, y1 + aLen, layer, color)
    this.solidTriangle(xDim, y2, xDim - aHalf, y2 - aLen, xDim + aHalf, y2 - aLen, layer, color)
    this.text(xDim + (extDir < 0 ? -70 : 70), (y1 + y2) / 2, label, textHeight, layer, { color, rotation: 90, hAlign: 1, vAlign: 2 })
  }

  // Architectural 45° tick-slash dimensions matching AutoCAD Elevation standard (red lines/ticks + black/white label)
  dimTickH(x1: number, x2: number, yOrigin: number, yDim: number, label: string, layer = 'DIMENSIONS', textHeight = 105, lineColor = 1, textColor = 7) {
    if (x2 < x1) {
      const t = x1
      x1 = x2
      x2 = t
    }
    const extDir = yDim >= yOrigin ? 1 : -1
    this.line(x1, yOrigin, x1, yDim + extDir * 55, layer, lineColor)
    this.line(x2, yOrigin, x2, yDim + extDir * 55, layer, lineColor)
    this.line(x1, yDim, x2, yDim, layer, lineColor)
    const tk = 36
    this.line(x1 - tk, yDim - tk, x1 + tk, yDim + tk, layer, lineColor)
    this.line(x2 - tk, yDim - tk, x2 + tk, yDim + tk, layer, lineColor)
    this.text((x1 + x2) / 2, yDim + (extDir >= 0 ? 68 : -68), label, textHeight, layer, { color: textColor, hAlign: 1, vAlign: 2 })
  }

  dimTickV(
    xOrigin: number,
    xDim: number,
    y1: number,
    y2: number,
    label: string,
    layer = 'DIMENSIONS',
    textHeight = 105,
    lineColor = 1,
    textColor = 7,
    customTextPos?: { x: number; y: number; rot?: number },
  ) {
    if (y2 < y1) {
      const t = y1
      y1 = y2
      y2 = t
    }
    const extDir = xDim >= xOrigin ? 1 : -1
    this.line(xOrigin, y1, xDim + extDir * 55, y1, layer, lineColor)
    this.line(xOrigin, y2, xDim + extDir * 55, y2, layer, lineColor)
    this.line(xDim, y1, xDim, y2, layer, lineColor)
    const tk = 34
    this.line(xDim - tk, y1 - tk, xDim + tk, y1 + tk, layer, lineColor)
    this.line(xDim - tk, y2 - tk, xDim + tk, y2 + tk, layer, lineColor)
    if (customTextPos) {
      this.text(customTextPos.x, customTextPos.y, label, textHeight, layer, {
        color: textColor,
        rotation: customTextPos.rot ?? 0,
        hAlign: 1,
        vAlign: 2,
      })
    } else {
      this.text(xDim + (extDir < 0 ? -68 : 68), (y1 + y2) / 2, label, textHeight, layer, {
        color: textColor,
        rotation: 90,
        hAlign: 1,
        vAlign: 2,
      })
    }
  }

  build(layers: Array<{ name: string; color: number }>): string {
    const h: string[] = []
    const p = (c: number | string, v: number | string) => h.push(String(c), typeof v === 'number' ? Number(v.toFixed(4)).toString() : String(v))
    p(0, 'SECTION')
    p(2, 'HEADER')
    p(9, '$ACADVER')
    p(1, 'AC1009')
    p(9, '$EXTMIN')
    p(10, this.minX)
    p(20, this.minY)
    p(30, 0)
    p(9, '$EXTMAX')
    p(10, this.maxX)
    p(20, this.maxY)
    p(30, 0)
    p(9, '$LUNITS')
    p(70, 2)
    p(0, 'ENDSEC')
    p(0, 'SECTION')
    p(2, 'TABLES')
    p(0, 'TABLE')
    p(2, 'LTYPE')
    p(70, 3)
    p(0, 'LTYPE')
    p(2, 'CONTINUOUS')
    p(70, 64)
    p(3, 'Solid line')
    p(72, 65)
    p(73, 0)
    p(40, 0)
    p(0, 'LTYPE')
    p(2, 'DASHED')
    p(70, 64)
    p(3, '__ __ __ __')
    p(72, 65)
    p(73, 2)
    p(40, 180)
    p(49, 120)
    p(49, -60)
    p(0, 'LTYPE')
    p(2, 'ISO_HIDDEN')
    p(70, 64)
    p(3, 'Short hidden edges')
    p(72, 65)
    p(73, 2)
    p(40, 32)
    p(49, 14)
    p(49, -18)
    p(0, 'ENDTAB')
    p(0, 'TABLE')
    p(2, 'LAYER')
    p(70, layers.length)
    for (const l of layers) {
      p(0, 'LAYER')
      p(2, l.name)
      p(70, 64)
      p(62, l.color)
      p(6, 'CONTINUOUS')
    }
    p(0, 'ENDTAB')
    p(0, 'ENDSEC')
    p(0, 'SECTION')
    p(2, 'BLOCKS')
    p(0, 'ENDSEC')
    p(0, 'SECTION')
    p(2, 'ENTITIES')
    return h.concat(this.lines, ['0', 'ENDSEC', '0', 'EOF', '']).join('\r\n')
  }
}

export function getDefaultTechSpecLines(cfg: CompactorCadResult): string[] {
  return [
    'STRUCTURE :-',
    'DRIVE COVER MINIMUM 0.8 MM THK C.R.C.A.',
    'VERTICAL PANELS MINIMUM 0.8 MM THK C.R.C.A.',
    'CENTER PARTITION MINIMUM 0.8 MM THK C.R.C.A.',
    'TOP PANELS MINIMUM 0.8 MM THK C.R.C.A.',
    'SHELVES MINIMUM 0.8 MM THK C.R.C.A.',
    'CHANNEL : MINIMUM 0.8 MM THK C.R.C.A.',
    'BASE FRAME / TROLLEY MINIMUM 2.5 MM THK HR',
    `TRACK / GUIDE RAIL : MINIMUM ${Math.round(cfg.trackBarWidthMm ?? 28)} MM ROUND BAR`,
    'WHEEL : CAST IRON',
    `HANDLE : ${cfg.handleDepthMm} MM 3 ARM WITH LOCKING MECHANISM`,
    '',
    'FINAL FINISH :-',
    'IN-HOUSE 7 TANK POWDER COATED',
    'PHOSPHATING-ANTIRUST TREATMENT PROCESS',
    '',
    'LOAD LEVELS :-',
    `${cfg.compartments} COMPARTMENT / ${Math.max(1, cfg.compartments - 1)} SHELVES`,
    '',
    'LOAD PER LEVELS :-',
    '60 KG APPROX UDL PER SHELVES',
    'ALL DIMENSION CONTAIN TOLERANCE %%p 3 %',
  ]
}

export function resolveDxfTextFontStyle(
  str: string,
  layer: string,
): { family: 'serif' | 'sans'; bold: boolean } {
  const s = (str || '').trim()
  const upper = s.toUpperCase()
  if (layer === 'TITLE_BLOCK') {
    if (upper.startsWith('CLIENT')) {
      return { family: 'serif', bold: false }
    }
    if (
      upper === 'MYRIAD STORAGE SYSTEM LLP' ||
      (!/^(CLIENT|PROJECT|DRAWING|DATE|GALA|PLOT|NEAR|VASAI|MUMBAI|DIST\.|@)/i.test(upper) &&
        s.length >= 6 &&
        !/\d{5,}/.test(s) &&
        !s.includes(','))
    ) {
      return { family: 'serif', bold: true }
    }
    return { family: 'sans', bold: false }
  }
  if (upper === '4KG') {
    return { family: 'sans', bold: true }
  }
  if (
    upper === 'PLAN' ||
    upper.startsWith('FRONT ELEVATION') ||
    upper === 'BOX FILE'
  ) {
    return { family: 'sans', bold: true }
  }
  return { family: 'sans', bold: false }
}

// Depth increases towards SFFU 01 unless the pack was mirrored.
// Keep that end stationary, including in a translated or split room.
export function cadTrackRun(cfg: CompactorCadResult, zone: { depthStart: number; depthEnd: number }) {
  const { depthStart: lo, depthEnd: hi } = zone
  const extra = Math.max(-2000, Math.min(5000, Math.round(cfg.trackLengthExtraMm || 0)))
  const delta = Math.max(extra, Math.min(200, hi - lo) - (hi - lo))
  const limit = cfg.orientation === 'horizontal' ? cfg.roomLengthY : cfg.roomWidthX
  return cfg.aisleSide === 'end'
    ? { dA: lo, dB: cfg.hasRoom ? Math.min(limit, hi + delta) : hi + delta }
    : { dA: cfg.hasRoom ? Math.max(0, lo - delta) : lo - delta, dB: hi }
}

export function computeCadSheetLayoutMetrics(
  cfg: CompactorCadResult,
  sharedCtx?: {
    hasPlanContent?: boolean
    sketchEntities?: CadSketchEntity[]
    viewOffsets?: CadViewOffsets
  },
) {
  const dfmu = cfg.units.find((u) => u.type.startsWith('DFMU'))
  const dFull = dfmu?.faceDepths?.reduce((sum, depth) => sum + depth, 0) || dfmu?.depth || 610
  const systemSpan = cfg.bayWidths.reduce((a, b) => a + b, 0)
  const widePlan = cfg.roomWidthX > 5200 && cfg.roomLengthY < 3200
  const vo = sharedCtx?.viewOffsets ?? cfg.viewOffsets
  const hasUnits = sharedCtx?.hasPlanContent !== undefined ? sharedCtx.hasPlanContent : !cfg.zoneUnplaced && cfg.positionedUnits.length > 0

  const planDimsOnTop = cfg.orientation === 'horizontal' && cfg.aisleSide !== 'end'
  const planDimsOnBot = cfg.orientation === 'horizontal' && cfg.aisleSide === 'end'
  const planDimsOnLeft = cfg.orientation === 'vertical' && cfg.aisleSide === 'end'
  const planDimsOnRight = cfg.orientation === 'vertical' && cfg.aisleSide !== 'end'
  const basePx0 = 1850
  const basePy0 = widePlan ? Math.max(7600, 10800 - cfg.roomLengthY) : 2850
  const baseEx0 = Math.max(widePlan ? 8600 : 8200, basePx0 + cfg.roomWidthX + (planDimsOnRight ? 2550 : 1950))
  const baseIsoX0 = widePlan ? 1950 : baseEx0
  const baseIsoY0 = widePlan ? 1500 : 1650
  const baseIsoTopY = baseIsoY0 + Math.round((systemSpan + dFull) * 0.5) + cfg.heightMm
  const baseEyFloor = widePlan ? 2200 : Math.max(7850, baseIsoTopY + 1350)

  const px0 = basePx0 + Math.round(vo?.plan?.dx ?? 0)
  const py0 = basePy0 + Math.round(vo?.plan?.dy ?? 0)
  const rx1 = px0
  const rx2 = px0 + cfg.roomWidthX
  const ry1 = py0
  const ry2 = py0 + cfg.roomLengthY

  const ex0 = baseEx0 + Math.round(vo?.elev?.dx ?? 0)
  const eyFloor = baseEyFloor + Math.round(vo?.elev?.dy ?? 0)
  const isoX0 = baseIsoX0 + Math.round(vo?.iso?.dx ?? 0)
  const isoY0 = baseIsoY0 + Math.round(vo?.iso?.dy ?? 0)

  const isoProjRight = baseIsoX0 + (systemSpan + dFull) * Math.cos(Math.PI / 6) + 1200
  const elevRight = baseEx0 + systemSpan + 950
  const boxFileX = Math.max(elevRight + 450, isoProjRight + 350)
  const bfBaseX = boxFileX + Math.round(vo?.boxFile?.dx ?? 0)
  const bfBaseY = (widePlan ? 6800 : 5400) + Math.round(vo?.boxFile?.dy ?? 0)

  const tblDx = Math.round(vo?.table?.dx ?? 0)
  const tblDy = Math.round(vo?.table?.dy ?? 0)
  const rxT1 = Math.max(300, Math.max(13800, boxFileX + 1350, basePx0 + cfg.roomWidthX + 2000) + tblDx)
  const rxT2 = rxT1 + 4900
  const rW = rxT2 - rxT1
  const tblMinY = (hasUnits ? 755 : 340) + tblDy
  const tblMaxY = (hasUnits ? 12350 : 3200) + tblDy

  // Exact outer content envelope across Plan, Elevation, Isometric, Box File, Right Table, and Sketches
  let cMinX = Math.min(rx1 - (planDimsOnLeft ? 1350 : cfg.handleSide === 'start' ? 880 : 1050), rxT1)
  let cMaxX = Math.max(rx2 + (planDimsOnRight ? 1350 : cfg.handleSide === 'end' ? 880 : 1120), rxT2)
  let cMinY = Math.min(ry1 - (planDimsOnBot ? 1420 : 1320), tblMinY)
  let cMaxY = Math.max(ry2 + (planDimsOnTop ? (cfg.hasRoom ? 1280 : 880) : cfg.hasRoom ? 320 : 160), tblMaxY)

  if (hasUnits) {
    cMinX = Math.min(cMinX, ex0 - 700, isoX0 - 420, bfBaseX - 300)
    cMaxX = Math.max(cMaxX, ex0 + systemSpan + 1150, isoX0 + Math.round((systemSpan + dFull) * 0.87) + 1740, bfBaseX + 1200)
    cMinY = Math.min(cMinY, eyFloor - 700, isoY0 - 1400, bfBaseY - 750)
    cMaxY = Math.max(cMaxY, eyFloor + cfg.heightMm + 800, isoY0 + Math.round((systemSpan + dFull) * 0.5) + cfg.heightMm + 400, bfBaseY + 1200)
  }

  for (const sk of sharedCtx?.sketchEntities ?? cfg.sketchEntities ?? []) {
    if (sk.kind === 'circle') {
      cMinX = Math.min(cMinX, sk.cx - sk.r)
      cMaxX = Math.max(cMaxX, sk.cx + sk.r)
      cMinY = Math.min(cMinY, sk.cy - sk.r)
      cMaxY = Math.max(cMaxY, sk.cy + sk.r)
    } else if (sk.kind === 'text') {
      cMinX = Math.min(cMinX, sk.x)
      cMaxX = Math.max(cMaxX, sk.x + Math.max(200, sk.text.length * (sk.height || 105) * 0.65))
      cMinY = Math.min(cMinY, sk.y - 100)
      cMaxY = Math.max(cMaxY, sk.y + (sk.height || 105))
    } else {
      cMinX = Math.min(cMinX, sk.x1, sk.x2)
      cMaxX = Math.max(cMaxX, sk.x1, sk.x2)
      cMinY = Math.min(cMinY, sk.y1, sk.y2)
      cMaxY = Math.max(cMaxY, sk.y1, sk.y2)
    }
  }

  const pad = 450
  const tightSheet: CadSheetBorderRect = {
    x1: Math.round(cMinX - pad),
    y1: Math.round(cMinY - pad),
    x2: Math.round(cMaxX + pad),
    y2: Math.round(cMaxY + pad),
  }

  // Auto-tighten bottom/left border when views were moved upward/rightward leaving dead blank space,
  // while keeping (0, 0) for standard compact sheets so all default layouts stay pixel-exact.
  const autoX1 = cMinX < 250 ? tightSheet.x1 : cMinX >= 2200 ? Math.max(0, tightSheet.x1) : 0
  const autoY1 = cMinY < 250 ? tightSheet.y1 : cMinY >= 2400 ? Math.max(0, tightSheet.y1) : 0
  const autoX2 = Math.max(autoX1 + 6000, tightSheet.x2, autoX1 === 0 ? rxT2 + 400 : tightSheet.x2)
  const autoY2 = Math.max(autoY1 + 5000, tightSheet.y2, autoY1 === 0 ? 12800 : tightSheet.y2)

  const customSheet = vo?.sheet
  const hasCustomSheet = Boolean(
    customSheet &&
      Number.isFinite(customSheet.x1) &&
      Number.isFinite(customSheet.y1) &&
      Number.isFinite(customSheet.x2) &&
      Number.isFinite(customSheet.y2) &&
      customSheet.x2 - customSheet.x1 >= 2500 &&
      customSheet.y2 - customSheet.y1 >= 2500,
  )
  const sheet: CadSheetBorderRect = hasCustomSheet
    ? {
        x1: Math.round(customSheet!.x1),
        y1: Math.round(customSheet!.y1),
        x2: Math.round(customSheet!.x2),
        y2: Math.round(customSheet!.y2),
      }
    : { x1: autoX1, y1: autoY1, x2: autoX2, y2: autoY2 }

  return {
    widePlan,
    dFull,
    systemSpan,
    basePx0,
    basePy0,
    px0,
    py0,
    rx1,
    rx2,
    ry1,
    ry2,
    ex0,
    eyFloor,
    isoX0,
    isoY0,
    boxFileX,
    bfBaseX,
    bfBaseY,
    tblDx,
    tblDy,
    rxT1,
    rxT2,
    rW,
    tblMinY,
    tblMaxY,
    tightSheet,
    autoSheet: { x1: autoX1, y1: autoY1, x2: autoX2, y2: autoY2 },
    sheet,
    hasCustomSheet,
  }
}

export function buildCompactorDxfString(
  cfg: CompactorCadResult,
  sharedCtx?: {
    extraSystems?: CompactorCadResult[]
    activeIdx?: number
    sketchEntities?: CadSketchEntity[]
    extraNotes?: string[]
    viewOffsets?: CadViewOffsets
    tableOverrides?: CadTableOverrides
  },
): string {
  const rawSystems =
    sharedCtx?.extraSystems && sharedCtx.extraSystems.length > 0 ? sharedCtx.extraSystems : [cfg]
  const allPlanSystems = rawSystems.filter((s) => !s.zoneUnplaced && s.positionedUnits.length > 0)
  const isSharedMulti = allPlanSystems.length > 1
  const summary = cadSetSummary(allPlanSystems)
  const drawingTitle = cadDrawingTitle(cfg.drawingName)
  const systemTitle = (summary.rows.map(r => r.name).join(' + ') || cfg.systemLabel || cfg.projectName).toUpperCase()
  const dxf = new DxfBuilder()
  const layers = [
    { name: '0', color: 7 },
    { name: 'BORDER', color: 7 },
    { name: 'WALLS', color: 3 },
    { name: 'DOORS', color: 3 },
    { name: 'TRACKS', color: 7 },
    { name: 'COMPACTOR_UNITS', color: 5 },
    { name: 'AISLE', color: 6 },
    { name: 'DIMENSIONS', color: 1 },
    { name: 'ELEVATION', color: 5 },
    { name: 'ISOMETRIC', color: 5 },
    { name: 'TABLE', color: 7 },
    { name: 'TEXT', color: 7 },
    { name: 'TITLE_BLOCK', color: 7 },
    { name: 'MYRIAD_LOGO_VEC', color: 30 },
    { name: 'SKETCH', color: 7 },
  ]

  const bayWidths = cfg.bayWidths
  const numBays = bayWidths.length
  const bayCum = [0]
  for (const bw of bayWidths) bayCum.push(bayCum[bayCum.length - 1] + bw)
  const systemSpan = bayCum[bayCum.length - 1]
  const cfgBackCap = cfg.backGapMm !== undefined ? Math.min(100, Math.max(0, cfg.backGapMm)) : 100
  const cfgHandleCap = Math.max(0, Math.round(cfg.handleDepthMm || 0))
  const cfgRoomBaySpan = cfg.orientation === 'horizontal' ? cfg.roomWidthX : cfg.roomLengthY
  const elevOverLeft = cfg.handleSide === 'start'
    ? (cfgHandleCap <= 0 ? (cfg.hasRoom ? Math.min(cfgBackCap, cfg.bayStartOffset) : cfgBackCap) : (cfg.hasRoom ? Math.min(cfgHandleCap, cfg.bayStartOffset) : cfgHandleCap))
    : (cfg.hasRoom ? Math.min(cfgBackCap, cfg.bayStartOffset) : cfgBackCap)
  const elevOverRight = cfg.handleSide === 'end'
    ? (cfgHandleCap <= 0 ? (cfg.hasRoom ? Math.min(cfgBackCap, Math.max(0, cfgRoomBaySpan - (cfg.bayStartOffset + systemSpan))) : cfgBackCap) : (cfg.hasRoom ? Math.min(cfgHandleCap, Math.max(0, cfgRoomBaySpan - (cfg.bayStartOffset + systemSpan))) : cfgHandleCap))
    : (cfg.hasRoom ? Math.min(cfgBackCap, Math.max(0, cfgRoomBaySpan - (cfg.bayStartOffset + systemSpan))) : cfgBackCap)
  const trackTotal = systemSpan + elevOverLeft + elevOverRight
  const dfmu = cfg.units.find((u) => u.type.startsWith('DFMU'))
  const dFull = dfmu?.faceDepths?.reduce((sum, depth) => sum + depth, 0) || dfmu?.depth || 610

  // Dynamic zone layout + user-draggable Plan / Front Elevation / Isometric / Box File / Table / Sheet Border
  const vo = sharedCtx?.viewOffsets ?? cfg.viewOffsets
  const tov = sharedCtx?.tableOverrides ?? cfg.tableOverrides
  const metrics = computeCadSheetLayoutMetrics(cfg, {
    hasPlanContent: allPlanSystems.length > 0,
    sketchEntities: sharedCtx?.sketchEntities ?? cfg.sketchEntities,
    viewOffsets: vo,
  })
  const { widePlan, rx1, rx2, ry1, ry2, ex0, eyFloor, isoX0, isoY0, bfBaseX, bfBaseY, tblDy, rxT1, rxT2, rW, sheet } = metrics
  const wallT = 220

  dxf.rect(sheet.x1, sheet.y1, sheet.x2 - sheet.x1, sheet.y2 - sheet.y1, 'BORDER', 7)
  dxf.rect(sheet.x1 + 250, sheet.y1 + 250, sheet.x2 - sheet.x1 - 500, sheet.y2 - sheet.y1 - 500, 'BORDER', 7)

  // Wall Thickness + 45-degree diagonal hatch (skipping door openings cleanly)
  const drawWallHatchStrip = (ax1: number, ay1: number, ax2: number, ay2: number, step = 110) => {
    const cMin = ax1 - ay2
    const cMax = ax2 - ay1
    for (let c = Math.ceil(cMin / step) * step; c <= cMax; c += step) {
      const xs = Math.max(ax1, ay1 + c)
      const xe = Math.min(ax2, ay2 + c)
      if (xe > xs + 2) dxf.line(xs, xs - c, xe, xe - c, 'WALLS', 3)
    }
  }

  const subtractDoorGaps = (minCoord: number, maxCoord: number, wallName: DoorWall): Array<[number, number]> => {
    const gaps = cfg.doors
      .filter((d) => d.wall === wallName)
      .map((d) => [d.offset, d.offset + d.width] as [number, number])
      .sort((a, b) => a[0] - b[0])
    const segs: Array<[number, number]> = []
    let cur = minCoord
    for (const [g1, g2] of gaps) {
      if (g1 > cur) segs.push([cur, Math.min(maxCoord, g1)])
      cur = Math.max(cur, g2)
    }
    if (cur < maxCoord) segs.push([cur, maxCoord])
    return segs
  }

  // Quad-clipped 45-degree diagonal hatch for arbitrary angled / rectangular wall bands
  const drawWallHatchQuad = (qPts: Array<{ x: number; y: number }>, step = 110) => {
    const fs = qPts.map((p) => p.x - p.y)
    const cMin = Math.min(...fs)
    const cMax = Math.max(...fs)
    for (let c = Math.ceil(cMin / step) * step; c <= cMax; c += step) {
      const hits: Array<{ x: number; y: number }> = []
      for (let i = 0; i < qPts.length; i++) {
        const a = qPts[i]
        const b = qPts[(i + 1) % qPts.length]
        const fa = a.x - a.y - c
        const fb = b.x - b.y - c
        const denom = fa - fb
        if (Math.abs(denom) < 1e-6) continue
        const t = fa / denom
        if (t >= -1e-4 && t <= 1 + 1e-4) {
          const ct = Math.max(0, Math.min(1, t))
          hits.push({ x: a.x + ct * (b.x - a.x), y: a.y + ct * (b.y - a.y) })
        }
      }
      if (hits.length >= 2) {
        hits.sort((p, q) => p.x - q.x || p.y - q.y)
        const pA = hits[0]
        const pB = hits[hits.length - 1]
        if (Math.hypot(pB.x - pA.x, pB.y - pA.y) > 2) {
          dxf.line(pA.x, pA.y, pB.x, pB.y, 'WALLS', 3)
        }
      }
    }
  }

  // Polygon door attachment lookup (if stepped/angled polygon walls move left/right edge inward)
  const roomPoly = cfg.hasRoom ? normalizeRoomPolygon(cfg.roomPolygon) : undefined
  const findDoorAttachEdge = (d: DoorSpec): { coordX?: number; coordY?: number } => {
    if (!roomPoly || roomPoly.length < 3) return {}
    const d0 = d.offset
    const d1 = d.offset + d.width
    if (d.wall === 'left' || d.wall === 'right') {
      const targetX = d.wall === 'left' ? 0 : cfg.roomWidthX
      const candidates: Array<{ x: number; overlap: number; dist: number }> = []
      for (let i = 0; i < roomPoly.length; i++) {
        const a = roomPoly[i]
        const b = roomPoly[(i + 1) % roomPoly.length]
        if (Math.abs(a.x - b.x) < 8) {
          const ey1 = Math.min(a.y, b.y)
          const ey2 = Math.max(a.y, b.y)
          const ov = Math.min(d1, ey2) - Math.max(d0, ey1)
          if (ov > 50) candidates.push({ x: (a.x + b.x) * 0.5, overlap: ov, dist: Math.abs(a.x - targetX) })
        }
      }
      candidates.sort((u, v) => v.overlap - u.overlap || u.dist - v.dist)
      if (candidates[0]) return { coordX: candidates[0].x }
    } else {
      const targetY = d.wall === 'bottom' ? 0 : cfg.roomLengthY
      const candidates: Array<{ y: number; overlap: number; dist: number }> = []
      for (let i = 0; i < roomPoly.length; i++) {
        const a = roomPoly[i]
        const b = roomPoly[(i + 1) % roomPoly.length]
        if (Math.abs(a.y - b.y) < 8) {
          const ex1 = Math.min(a.x, b.x)
          const ex2 = Math.max(a.x, b.x)
          const ov = Math.min(d1, ex2) - Math.max(d0, ex1)
          if (ov > 50) candidates.push({ y: (a.y + b.y) * 0.5, overlap: ov, dist: Math.abs(a.y - targetY) })
        }
      }
      candidates.sort((u, v) => v.overlap - u.overlap || u.dist - v.dist)
      if (candidates[0]) return { coordY: candidates[0].y }
    }
    return {}
  }

  if (cfg.hasRoom && roomPoly && roomPoly.length >= 3) {
    const nPoly = roomPoly.length
    const absPts = roomPoly.map((p) => ({ x: rx1 + p.x, y: ry1 + p.y }))
    // Outward unit normals for CCW polygon: edge (a -> b) has outward normal (dy/L, -dx/L)
    const edgeNormals = absPts.map((a, i) => {
      const b = absPts[(i + 1) % nPoly]
      const dx = b.x - a.x
      const dy = b.y - a.y
      const len = Math.hypot(dx, dy) || 1
      return { nx: dy / len, ny: -dx / len }
    })
    // Compute mitered outer corner points (clamped at 2.4*wallT so sharp wedges don't spike)
    const outerPts = absPts.map((p, i) => {
      const nPrev = edgeNormals[(i - 1 + nPoly) % nPoly]
      const nCur = edgeNormals[i]
      const sumX = nPrev.nx + nCur.nx
      const sumY = nPrev.ny + nCur.ny
      const denom = nPrev.nx * nCur.nx + nPrev.ny * nCur.ny + 1
      if (Math.hypot(sumX, sumY) < 0.1 || denom < 0.35) {
        return { x: p.x + nCur.nx * wallT, y: p.y + nCur.ny * wallT }
      }
      const scale = Math.min(2.4, 1 / denom)
      return { x: p.x + sumX * wallT * scale, y: p.y + sumY * wallT * scale }
    })

    for (let i = 0; i < nPoly; i++) {
      const a = absPts[i]
      const b = absPts[(i + 1) % nPoly]
      const oa = outerPts[i]
      const ob = outerPts[(i + 1) % nPoly]
      const localA = roomPoly[i]
      const localB = roomPoly[(i + 1) % nPoly]
      const edgeLen = Math.hypot(b.x - a.x, b.y - a.y) || 1

      // Find doors matching this polygon edge
      const gapIntervals: Array<[number, number]> = []
      const isVert = Math.abs(localA.x - localB.x) < 8
      const isHoriz = Math.abs(localA.y - localB.y) < 8
      const localMidX = (localA.x + localB.x) * 0.5
      const localMidY = (localA.y + localB.y) * 0.5
      for (const d of cfg.doors) {
        const att = findDoorAttachEdge(d)
        if ((d.wall === 'left' || d.wall === 'right') && isVert) {
          const matchX = att.coordX ?? (d.wall === 'left' ? 0 : cfg.roomWidthX)
          if (Math.abs(localMidX - matchX) <= 10) {
            const minY = Math.min(localA.y, localB.y)
            const maxY = Math.max(localA.y, localB.y)
            const ov1 = Math.max(minY, d.offset)
            const ov2 = Math.min(maxY, d.offset + d.width)
            if (ov2 > ov1 + 20) {
              const t1 = (ov1 - localA.y) / (localB.y - localA.y)
              const t2 = (ov2 - localA.y) / (localB.y - localA.y)
              gapIntervals.push([Math.max(0, Math.min(t1, t2)), Math.min(1, Math.max(t1, t2))])
            }
          }
        } else if ((d.wall === 'bottom' || d.wall === 'top') && isHoriz) {
          const matchY = att.coordY ?? (d.wall === 'bottom' ? 0 : cfg.roomLengthY)
          if (Math.abs(localMidY - matchY) <= 10) {
            const minX = Math.min(localA.x, localB.x)
            const maxX = Math.max(localA.x, localB.x)
            const ov1 = Math.max(minX, d.offset)
            const ov2 = Math.min(maxX, d.offset + d.width)
            if (ov2 > ov1 + 20) {
              const t1 = (ov1 - localA.x) / (localB.x - localA.x)
              const t2 = (ov2 - localA.x) / (localB.x - localA.x)
              gapIntervals.push([Math.max(0, Math.min(t1, t2)), Math.min(1, Math.max(t1, t2))])
            }
          }
        }
      }
      gapIntervals.sort((u, v) => u[0] - v[0])
      const solidSegs: Array<[number, number]> = []
      let curT = 0
      for (const [g1, g2] of gapIntervals) {
        if (g1 > curT + 1e-4) solidSegs.push([curT, g1])
        curT = Math.max(curT, g2)
      }
      if (curT < 1 - 1e-4) solidSegs.push([curT, 1])

      const lerpPt = (p1: { x: number; y: number }, p2: { x: number; y: number }, t: number) => ({
        x: p1.x + t * (p2.x - p1.x),
        y: p1.y + t * (p2.y - p1.y),
      })
      for (const [t1, t2] of solidSegs) {
        if ((t2 - t1) * edgeLen < 4) continue
        const sA = lerpPt(a, b, t1)
        const sB = lerpPt(a, b, t2)
        const oA = lerpPt(oa, ob, t1)
        const oB = lerpPt(oa, ob, t2)
        dxf.line(sA.x, sA.y, sB.x, sB.y, 'WALLS', 3)
        dxf.line(oA.x, oA.y, oB.x, oB.y, 'WALLS', 3)
        drawWallHatchQuad([sA, sB, oB, oA])
      }
    }

    // Add right-side wall vertical dim whenever sloped ceiling drops below bounding roomLengthY
    const rightSpanPts = roomPoly.filter((p) => p.x >= cfg.roomWidthX - 20)
    if (rightSpanPts.length >= 2) {
      const rYMin = Math.min(...rightSpanPts.map((p) => p.y))
      const rYMax = Math.max(...rightSpanPts.map((p) => p.y))
      if (rYMax - rYMin >= 400 && Math.abs((rYMax - rYMin) - cfg.roomLengthY) >= 120) {
        dxf.dimV(rx2, rx2 + 390, ry1 + rYMin, ry1 + rYMax, String(Math.round(rYMax - rYMin)), 'DIMENSIONS', 110, 1)
      }
    }
  } else if (cfg.hasRoom) {
    // Bottom wall & Top wall
    for (const [sx1, sx2] of subtractDoorGaps(0, cfg.roomWidthX, 'bottom')) {
      dxf.line(rx1 + sx1, ry1, rx1 + sx2, ry1, 'WALLS', 3)
      dxf.line(rx1 + sx1, ry1 - wallT, rx1 + sx2, ry1 - wallT, 'WALLS', 3)
      drawWallHatchStrip(rx1 + sx1, ry1 - wallT, rx1 + sx2, ry1)
    }
    for (const [sx1, sx2] of subtractDoorGaps(0, cfg.roomWidthX, 'top')) {
      dxf.line(rx1 + sx1, ry2, rx1 + sx2, ry2, 'WALLS', 3)
      dxf.line(rx1 + sx1, ry2 + wallT, rx1 + sx2, ry2 + wallT, 'WALLS', 3)
      drawWallHatchStrip(rx1 + sx1, ry2, rx1 + sx2, ry2 + wallT)
    }
    // Left wall & Right wall
    for (const [sy1, sy2] of subtractDoorGaps(0, cfg.roomLengthY, 'left')) {
      dxf.line(rx1, ry1 + sy1, rx1, ry1 + sy2, 'WALLS', 3)
      dxf.line(rx1 - wallT, ry1 + sy1, rx1 - wallT, ry1 + sy2, 'WALLS', 3)
      drawWallHatchStrip(rx1 - wallT, ry1 + sy1, rx1, ry1 + sy2)
    }
    for (const [sy1, sy2] of subtractDoorGaps(0, cfg.roomLengthY, 'right')) {
      dxf.line(rx2, ry1 + sy1, rx2, ry1 + sy2, 'WALLS', 3)
      dxf.line(rx2 + wallT, ry1 + sy1, rx2 + wallT, ry1 + sy2, 'WALLS', 3)
      drawWallHatchStrip(rx2, ry1 + sy1, rx2 + wallT, ry1 + sy2)
    }
    // Corner caps (hatch the 4 corners)
    drawWallHatchStrip(rx1 - wallT, ry1 - wallT, rx1, ry1)
    drawWallHatchStrip(rx2, ry1 - wallT, rx2 + wallT, ry1)
    drawWallHatchStrip(rx1 - wallT, ry2, rx1, ry2 + wallT)
    drawWallHatchStrip(rx2, ry2, rx2 + wallT, ry2 + wallT)
    dxf.line(rx1 - wallT, ry1 - wallT, rx1, ry1 - wallT, 'WALLS', 3)
    dxf.line(rx1 - wallT, ry1 - wallT, rx1 - wallT, ry1, 'WALLS', 3)
    dxf.line(rx2, ry1 - wallT, rx2 + wallT, ry1 - wallT, 'WALLS', 3)
    dxf.line(rx2 + wallT, ry1 - wallT, rx2 + wallT, ry1, 'WALLS', 3)
    dxf.line(rx1 - wallT, ry2 + wallT, rx1, ry2 + wallT, 'WALLS', 3)
    dxf.line(rx1 - wallT, ry2, rx1 - wallT, ry2 + wallT, 'WALLS', 3)
    dxf.line(rx2, ry2 + wallT, rx2 + wallT, ry2 + wallT, 'WALLS', 3)
    dxf.line(rx2 + wallT, ry2, rx2 + wallT, ry2 + wallT, 'WALLS', 3)
  }

  // Doors + Swing Arcs (supports inward/outward, single + double_inward + double_outward, hingeSide, and polygon edge walls)
  cfg.doors.forEach((d, dIdx) => {
    const w = d.width
    const isDouble = d.swing === 'double_inward' || d.swing === 'double_outward'
    const isOutward = d.swing === 'outward' || d.swing === 'double_outward'
    const leaf = isDouble ? w * 0.5 : w
    const effHinge: 'start' | 'end' = d.hingeSide ?? (d.wall === 'right' ? 'end' : 'start')
    const dCol = cfg.clashes.length > 0 && getDoorClearDepth(d) > 0 ? 1 : 3
    const att = findDoorAttachEdge(d)
    const dLeftX = rx1 + (att.coordX ?? 0)
    const dRightX = rx1 + (att.coordX ?? cfg.roomWidthX)
    const dTopY = ry1 + (att.coordY ?? cfg.roomLengthY)
    const dBotY = ry1 + (att.coordY ?? 0)

    if (d.wall === 'left') {
      const dy1 = ry1 + d.offset
      const dy2 = dy1 + w
      dxf.line(dLeftX - wallT, dy1, dLeftX, dy1, 'DOORS', dCol)
      dxf.line(dLeftX - wallT, dy2, dLeftX, dy2, 'DOORS', dCol)
      if (d.swing === 'double_inward') {
        dxf.line(dLeftX, dy1, dLeftX + leaf, dy1, 'DOORS', dCol)
        dxf.arc(dLeftX, dy1, leaf, 0, 90, 'DOORS', dCol)
        dxf.line(dLeftX, dy2, dLeftX + leaf, dy2, 'DOORS', dCol)
        dxf.arc(dLeftX, dy2, leaf, 270, 360, 'DOORS', dCol)
      } else if (d.swing === 'double_outward') {
        dxf.line(dLeftX - wallT, dy1, dLeftX - wallT - leaf, dy1, 'DOORS', dCol)
        dxf.arc(dLeftX - wallT, dy1, leaf, 90, 180, 'DOORS', dCol)
        dxf.line(dLeftX - wallT, dy2, dLeftX - wallT - leaf, dy2, 'DOORS', dCol)
        dxf.arc(dLeftX - wallT, dy2, leaf, 180, 270, 'DOORS', dCol)
      } else if (d.swing === 'inward') {
        if (effHinge === 'start') {
          dxf.line(dLeftX, dy1, dLeftX + w, dy1, 'DOORS', dCol)
          dxf.arc(dLeftX, dy1, w, 0, 90, 'DOORS', dCol)
        } else {
          dxf.line(dLeftX, dy2, dLeftX + w, dy2, 'DOORS', dCol)
          dxf.arc(dLeftX, dy2, w, 270, 360, 'DOORS', dCol)
        }
      } else {
        if (effHinge === 'start') {
          dxf.line(dLeftX - wallT, dy1, dLeftX - wallT - w, dy1, 'DOORS', dCol)
          dxf.arc(dLeftX - wallT, dy1, w, 90, 180, 'DOORS', dCol)
        } else {
          dxf.line(dLeftX - wallT, dy2, dLeftX - wallT - w, dy2, 'DOORS', dCol)
          dxf.arc(dLeftX - wallT, dy2, w, 180, 270, 'DOORS', dCol)
        }
      }
      dxf.text(dLeftX + (!isOutward ? leaf * 0.55 : -leaf * 0.45 - wallT * 0.5), (dy1 + dy2) / 2, `D${dIdx + 1}:${w}`, 95, 'DOORS', { color: dCol, hAlign: 1, vAlign: 2 })
    } else if (d.wall === 'right') {
      const dy1 = ry1 + d.offset
      const dy2 = dy1 + w
      dxf.line(dRightX, dy1, dRightX + wallT, dy1, 'DOORS', dCol)
      dxf.line(dRightX, dy2, dRightX + wallT, dy2, 'DOORS', dCol)
      if (d.swing === 'double_inward') {
        dxf.line(dRightX, dy1, dRightX - leaf, dy1, 'DOORS', dCol)
        dxf.arc(dRightX, dy1, leaf, 90, 180, 'DOORS', dCol)
        dxf.line(dRightX, dy2, dRightX - leaf, dy2, 'DOORS', dCol)
        dxf.arc(dRightX, dy2, leaf, 180, 270, 'DOORS', dCol)
      } else if (d.swing === 'double_outward') {
        dxf.line(dRightX + wallT, dy1, dRightX + wallT + leaf, dy1, 'DOORS', dCol)
        dxf.arc(dRightX + wallT, dy1, leaf, 0, 90, 'DOORS', dCol)
        dxf.line(dRightX + wallT, dy2, dRightX + wallT + leaf, dy2, 'DOORS', dCol)
        dxf.arc(dRightX + wallT, dy2, leaf, 270, 360, 'DOORS', dCol)
      } else if (d.swing === 'inward') {
        if (effHinge === 'end') {
          dxf.line(dRightX, dy2, dRightX - w, dy2, 'DOORS', dCol)
          dxf.arc(dRightX, dy2, w, 180, 270, 'DOORS', dCol)
        } else {
          dxf.line(dRightX, dy1, dRightX - w, dy1, 'DOORS', dCol)
          dxf.arc(dRightX, dy1, w, 90, 180, 'DOORS', dCol)
        }
      } else {
        if (effHinge === 'end') {
          dxf.line(dRightX + wallT, dy2, dRightX + wallT + w, dy2, 'DOORS', dCol)
          dxf.arc(dRightX + wallT, dy2, w, 270, 360, 'DOORS', dCol)
        } else {
          dxf.line(dRightX + wallT, dy1, dRightX + wallT + w, dy1, 'DOORS', dCol)
          dxf.arc(dRightX + wallT, dy1, w, 0, 90, 'DOORS', dCol)
        }
      }
      dxf.text(dRightX + (!isOutward ? -leaf * 0.55 : leaf * 0.45 + wallT * 0.5), (dy1 + dy2) / 2, `D${dIdx + 1}:${w}`, 95, 'DOORS', { color: dCol, hAlign: 1, vAlign: 2 })
    } else if (d.wall === 'top') {
      const dx1 = rx1 + d.offset
      const dx2 = dx1 + w
      dxf.line(dx1, dTopY, dx1, dTopY + wallT, 'DOORS', dCol)
      dxf.line(dx2, dTopY, dx2, dTopY + wallT, 'DOORS', dCol)
      if (d.swing === 'double_inward') {
        dxf.line(dx1, dTopY, dx1, dTopY - leaf, 'DOORS', dCol)
        dxf.arc(dx1, dTopY, leaf, 270, 360, 'DOORS', dCol)
        dxf.line(dx2, dTopY, dx2, dTopY - leaf, 'DOORS', dCol)
        dxf.arc(dx2, dTopY, leaf, 180, 270, 'DOORS', dCol)
      } else if (d.swing === 'double_outward') {
        dxf.line(dx1, dTopY + wallT, dx1, dTopY + wallT + leaf, 'DOORS', dCol)
        dxf.arc(dx1, dTopY + wallT, leaf, 0, 90, 'DOORS', dCol)
        dxf.line(dx2, dTopY + wallT, dx2, dTopY + wallT + leaf, 'DOORS', dCol)
        dxf.arc(dx2, dTopY + wallT, leaf, 90, 180, 'DOORS', dCol)
      } else if (d.swing === 'inward') {
        if (effHinge === 'start') {
          dxf.line(dx1, dTopY, dx1, dTopY - w, 'DOORS', dCol)
          dxf.arc(dx1, dTopY, w, 270, 360, 'DOORS', dCol)
        } else {
          dxf.line(dx2, dTopY, dx2, dTopY - w, 'DOORS', dCol)
          dxf.arc(dx2, dTopY, w, 180, 270, 'DOORS', dCol)
        }
      } else {
        if (effHinge === 'start') {
          dxf.line(dx1, dTopY + wallT, dx1, dTopY + wallT + w, 'DOORS', dCol)
          dxf.arc(dx1, dTopY + wallT, w, 0, 90, 'DOORS', dCol)
        } else {
          dxf.line(dx2, dTopY + wallT, dx2, dTopY + wallT + w, 'DOORS', dCol)
          dxf.arc(dx2, dTopY + wallT, w, 90, 180, 'DOORS', dCol)
        }
      }
      dxf.text((dx1 + dx2) / 2, dTopY + (!isOutward ? -leaf * 0.55 : leaf * 0.45 + wallT * 0.5), `D${dIdx + 1}:${w}`, 95, 'DOORS', { color: dCol, hAlign: 1, vAlign: 2 })
    } else {
      const dx1 = rx1 + d.offset
      const dx2 = dx1 + w
      dxf.line(dx1, dBotY - wallT, dx1, dBotY, 'DOORS', dCol)
      dxf.line(dx2, dBotY - wallT, dx2, dBotY, 'DOORS', dCol)
      if (d.swing === 'double_inward') {
        dxf.line(dx1, dBotY, dx1, dBotY + leaf, 'DOORS', dCol)
        dxf.arc(dx1, dBotY, leaf, 0, 90, 'DOORS', dCol)
        dxf.line(dx2, dBotY, dx2, dBotY + leaf, 'DOORS', dCol)
        dxf.arc(dx2, dBotY, leaf, 90, 180, 'DOORS', dCol)
      } else if (d.swing === 'double_outward') {
        dxf.line(dx1, dBotY - wallT, dx1, dBotY - wallT - leaf, 'DOORS', dCol)
        dxf.arc(dx1, dBotY - wallT, leaf, 270, 360, 'DOORS', dCol)
        dxf.line(dx2, dBotY - wallT, dx2, dBotY - wallT - leaf, 'DOORS', dCol)
        dxf.arc(dx2, dBotY - wallT, leaf, 180, 270, 'DOORS', dCol)
      } else if (d.swing === 'inward') {
        if (effHinge === 'start') {
          dxf.line(dx1, dBotY, dx1, dBotY + w, 'DOORS', dCol)
          dxf.arc(dx1, dBotY, w, 0, 90, 'DOORS', dCol)
        } else {
          dxf.line(dx2, dBotY, dx2, dBotY + w, 'DOORS', dCol)
          dxf.arc(dx2, dBotY, w, 90, 180, 'DOORS', dCol)
        }
      } else {
        if (effHinge === 'start') {
          dxf.line(dx1, dBotY - wallT, dx1, dBotY - wallT - w, 'DOORS', dCol)
          dxf.arc(dx1, dBotY - wallT, w, 270, 360, 'DOORS', dCol)
        } else {
          dxf.line(dx2, dBotY - wallT, dx2, dBotY - wallT - w, 'DOORS', dCol)
          dxf.arc(dx2, dBotY - wallT, w, 180, 270, 'DOORS', dCol)
        }
      }
      dxf.text((dx1 + dx2) / 2, dBotY + (!isOutward ? leaf * 0.55 : -leaf * 0.45 - wallT * 0.5), `D${dIdx + 1}:${w}`, 95, 'DOORS', { color: dCol, hAlign: 1, vAlign: 2 })
    }
  })

  // Pillars / Columns inside room (hatched green wall box + cross diagonals + red label)
  if (cfg.hasRoom && cfg.pillars && cfg.pillars.length > 0) {
    cfg.pillars.forEach((pil, pIdx) => {
      if (pil.w <= 0 || pil.h <= 0) return
      const px1 = rx1 + pil.x
      const py1 = ry1 + pil.y
      const px2 = px1 + pil.w
      const py2 = py1 + pil.h
      dxf.rect(px1, py1, pil.w, pil.h, 'WALLS', 3)
      drawWallHatchStrip(px1, py1, px2, py2, 95)
      dxf.line(px1, py1, px2, py2, 'WALLS', 3)
      dxf.line(px1, py2, px2, py1, 'WALLS', 3)
      const pName = (pil.label || `P${pIdx + 1}`).trim()
      dxf.text((px1 + px2) * 0.5, (py1 + py2) * 0.5, `${pName}:${pil.w}x${pil.h}`, 75, 'TEXT', {
        color: 1,
        hAlign: 1,
        vAlign: 2,
      })
    })
  }

  // Exact Myriad Mechanism Handle Block extracted from PLAN_LAYOUT_1726.dwg (200x100 drive cover + 100x50 collar + dual double-strut arms & r=20 knobs)
  const drawHandle3Arm = (bx: number, by: number, nx: number, ny: number, depthMm = cfg.handleDepthMm || 200) => {
    if (depthMm <= 0) return
    const tx = -ny
    const ty = nx
    const s = Math.max(0.45, Math.min(1.15, depthMm / 200))
    const pt = (alongN: number, alongT: number): [number, number] => [bx + nx * alongN * s + tx * alongT * s, by + ny * alongN * s + ty * alongT * s]
    // 200 x 100 Drive Mechanism Cover Housing attached flush to unit face (alongN = 0..100)
    dxf.polyline([pt(0, -100), pt(100, -100), pt(100, 100), pt(0, 100)], 'TRACKS', true, 7)
    // 100 x 50 Collar Neck (alongN = 100..150)
    dxf.polyline([pt(100, -50), pt(150, -50), pt(150, 50), pt(100, 50)], 'TRACKS', false, 7)
    // Left & Right Double-Strut Angled Operating Arms + Knobs
    dxf.line(...pt(100, -50), ...pt(164, -121), 'TRACKS', 7)
    dxf.line(...pt(113, -50), ...pt(172, -112), 'TRACKS', 7)
    dxf.line(...pt(100, 50), ...pt(164, 124), 'TRACKS', 7)
    dxf.line(...pt(114, 50), ...pt(171, 116), 'TRACKS', 7)
    dxf.circle(...pt(183, -129), Math.round(20 * s), 'TRACKS', 7)
    dxf.circle(...pt(183, 133), Math.round(20 * s), 'TRACKS', 7)
  }

  // Top-down operator figure standing at handle (exact PLAN MAN geometry from PLAN_LAYOUT_1935 / 1726)
  const drawOperatorPlan = (ox: number, oy: number, nx: number, ny: number) => {
    const tx = -ny
    const ty = nx
    const p = (alongN: number, alongT: number): [number, number] => [ox + nx * alongN + tx * alongT, oy + ny * alongN + ty * alongT]
    // Head ellipse/circle + rear cap arc (yellow/tan)
    dxf.circle(ox - nx * 8, oy - ny * 8, 86, 'DOORS', 2)
    dxf.arc(ox - nx * 24, oy - ny * 24, 78, 0, 360, 'DOORS', 2)
    // Back shoulders & coat hem (blue shirt)
    const sPts: Array<[number, number]> = []
    for (let a = -82; a <= 82; a += 14) {
      const rad = (a * Math.PI) / 180
      sPts.push(p(-Math.cos(rad) * 125 - 10, Math.sin(rad) * 195))
    }
    dxf.polyline(sPts, 'COMPACTOR_UNITS', false, 5)
    dxf.polyline([p(-28, -195), p(-95, -145), p(-95, 145), p(-28, 195)], 'COMPACTOR_UNITS', false, 5)
    // Left & right forearms reaching forward to grip Mechanism handle knobs (yellow sleeves/hands)
    dxf.polyline([p(5, 185), p(95, 150), p(175, 65)], 'DOORS', false, 2)
    dxf.polyline([p(5, 130), p(85, 105), p(165, 42)], 'DOORS', false, 2)
    dxf.polyline([p(5, -185), p(95, -150), p(175, -65)], 'DOORS', false, 2)
    dxf.polyline([p(5, -130), p(85, -105), p(165, -42)], 'DOORS', false, 2)
    dxf.circle(...p(178, 56), 17, 'TEXT', 7)
    dxf.circle(...p(178, -56), 17, 'TEXT', 7)
    dxf.circle(...p(85, 0), 10, 'TEXT', 2)
  }

  // Side-profile walking architect silhouette beside Front Elevation handle (1:1 AutoCAD vector profile)
  const drawOperatorElevation = (footX: number, floorY: number) => {
    const sc = Math.min(1.08, Math.max(0.84, cfg.heightMm / 2200))
    const p = (dx: number, dy: number): [number, number] => [footX + (dx + 30) * sc, floorY + dy * sc]
    for (const poly of ELEVATION_MAN_POLYS) {
      dxf.polyline(
        poly.map(([dx, dy]) => p(dx, dy)),
        'COMPACTOR_UNITS',
        false,
        5,
      )
    }
  }

  let planTitleY = ry1 - 1080
  let planCenterX = rx1 + cfg.roomWidthX / 2

  for (let sIdx = 0; sIdx < allPlanSystems.length; sIdx++) {
    const sCfg = allPlanSystems[sIdx]
    const sBayWidths = sCfg.bayWidths
    const sNumBays = sBayWidths.length
    const sBayCum = [0]
    for (const bw of sBayWidths) sBayCum.push(sBayCum[sBayCum.length - 1] + bw)
    const sSpan = sBayCum[sBayCum.length - 1]
    const sBackCap = sCfg.backGapMm !== undefined ? Math.min(100, Math.max(0, sCfg.backGapMm)) : 100
    const sRoomBaySpan = sCfg.orientation === 'horizontal' ? sCfg.roomWidthX : sCfg.roomLengthY
    const sHandleCap = Math.max(0, Math.round(sCfg.handleDepthMm || 0))
    const sHasTracks = sCfg.trackOffsets.length > 0
    const sOverStart = !sHasTracks
      ? 0
      : sCfg.hasRoom
        ? (sCfg.handleSide === 'start'
            ? Math.min(sHandleCap <= 0 ? sBackCap : sHandleCap, sCfg.bayStartOffset)
            : Math.min(sBackCap, sCfg.bayStartOffset))
        : (sCfg.handleSide === 'start' ? (sHandleCap <= 0 ? sBackCap : sHandleCap) : sBackCap)
    const sOverEnd = !sHasTracks
      ? 0
      : sCfg.hasRoom
        ? (sCfg.handleSide === 'end'
            ? Math.min(sHandleCap <= 0 ? sBackCap : sHandleCap, Math.max(0, sRoomBaySpan - (sCfg.bayStartOffset + sSpan)))
            : Math.min(sBackCap, Math.max(0, sRoomBaySpan - (sCfg.bayStartOffset + sSpan))))
        : (sCfg.handleSide === 'end' ? (sHandleCap <= 0 ? sBackCap : sHandleCap) : sBackCap)
    const sTrackTotal = sSpan + sOverStart + sOverEnd
    const fitPlanLabelHeight = (txt: string, availSpan: number, availDepth: number, baseH: number, hasSideDim = false, explicitH?: number) => {
      if (explicitH && explicitH >= 30) {
        return Math.max(30, Math.min(260, Math.round(explicitH)))
      }
      if (sCfg.planLabelSizeMm && sCfg.planLabelSizeMm >= 30) {
        return Math.max(30, Math.min(260, Math.round(sCfg.planLabelSizeMm)))
      }
      const padSpan = hasSideDim ? Math.min(150, availSpan * 0.18) : Math.min(80, availSpan * 0.10)
      const maxW = Math.max(200, availSpan - padSpan)
      const bySpan = maxW / Math.max(4, txt.length * 0.58)
      const byDepth = Math.max(48, (availDepth - 50) * 0.48)
      return Math.max(48, Math.min(baseH, Math.floor(bySpan), Math.floor(byDepth)))
    }
    const getExplicitTextSize = (key: string) => sCfg.unitTextSizes?.[key]
    const sysLetter = String.fromCharCode(65 + sIdx)

    const sTrackBarW = Math.max(10, Math.min(120, Math.round(Number(sCfg.trackBarWidthMm ?? 28))))

    const drawDfmuBayDoors = (
      uX1: number,
      uY1: number,
      uX2: number,
      uY2: number,
      horiz: boolean,
      puY1: number,
      puY2: number,
      puX1: number,
      puX2: number,
    ) => {
      const aisles = sCfg.aisleBoxes || [sCfg.aisleBox]
      if (horiz) {
        const adjEnd = aisles.some((ab) => ab.width > 0 && Math.abs(ab.y1 - puY2) <= 25)
        const adjStart = aisles.some((ab) => ab.width > 0 && Math.abs(ab.y2 - puY1) <= 25)
        const dir = adjEnd ? 1 : adjStart ? -1 : (sCfg.aisleSide === 'start' ? -1 : 1)
        const faceY = dir > 0 ? uY2 : uY1
        dxf.line(uX1, faceY - dir * 30, uX2, faceY - dir * 30, 'COMPACTOR_UNITS', 5)
        for (let b = 0; b < sNumBays; b++) {
          const bA = uX1 + sBayCum[b]
          const bB = uX1 + sBayCum[b + 1]
          const bw = bB - bA
          const bMid = (bA + bB) * 0.5
          const swing = Math.round(Math.min(175, bw * 0.2)) * dir
          dxf.polyline([[bA + 12, faceY], [bA + bw * 0.23, faceY + swing], [bMid - 10, faceY + swing * 0.12]], 'DOORS', false, 4)
          dxf.polyline([[bB - 12, faceY], [bB - bw * 0.23, faceY + swing], [bMid + 10, faceY + swing * 0.12]], 'DOORS', false, 4)
        }
        return dir
      } else {
        const adjEnd = aisles.some((ab) => ab.width > 0 && Math.abs(ab.x1 - puX2) <= 25)
        const adjStart = aisles.some((ab) => ab.width > 0 && Math.abs(ab.x2 - puX1) <= 25)
        const dir = adjEnd ? 1 : adjStart ? -1 : (sCfg.aisleSide === 'start' ? -1 : 1)
        const faceX = dir > 0 ? uX2 : uX1
        dxf.line(faceX - dir * 30, uY1, faceX - dir * 30, uY2, 'COMPACTOR_UNITS', 5)
        for (let b = 0; b < sNumBays; b++) {
          const bA = uY1 + sBayCum[b]
          const bB = uY1 + sBayCum[b + 1]
          const bw = bB - bA
          const bMid = (bA + bB) * 0.5
          const swing = Math.round(Math.min(175, bw * 0.2)) * dir
          dxf.polyline([[faceX, bA + 12], [faceX + swing, bA + bw * 0.23], [faceX + swing * 0.12, bMid - 10]], 'DOORS', false, 4)
          dxf.polyline([[faceX, bB - 12], [faceX + swing, bB - bw * 0.23], [faceX + swing * 0.12, bMid + 10]], 'DOORS', false, 4)
        }
        return dir
      }
    }

    // Render Floor Tracks cleanly: crisp dark rails (color 7) across visible aisles/open floor, faint light grey (color 252) hidden under units
    const drawPlanTrackRun = (
      crossOff: number,
      dStart: number,
      dEnd: number,
      barW: number,
      horizRun: boolean,
      unitIntervals: Array<[number, number]>,
    ) => {
      const sorted = [...unitIntervals]
        .map(([a, b]) => [Math.max(dStart, Math.min(a, b)), Math.min(dEnd, Math.max(a, b))] as [number, number])
        .filter(([a, b]) => b > a + 1)
        .sort((a, b) => a[0] - b[0])
      const emitSeg = (segA: number, segB: number, hiddenUnderUnit: boolean) => {
        if (segB <= segA + 1) return
        const col = hiddenUnderUnit ? 252 : 7
        const lt = hiddenUnderUnit ? 'DASHED' : undefined
        if (horizRun) {
          dxf.rect(crossOff, segA, barW, segB - segA, 'TRACKS', col)
          dxf.line(crossOff + barW * 0.5, segA, crossOff + barW * 0.5, segB, 'TRACKS', col, lt)
        } else {
          dxf.rect(segA, crossOff, segB - segA, barW, 'TRACKS', col)
          dxf.line(segA, crossOff + barW * 0.5, segB, crossOff + barW * 0.5, 'TRACKS', col, lt)
        }
      }
      let cur = dStart
      for (const [uA, uB] of sorted) {
        if (uA > cur + 1) emitSeg(cur, uA, false)
        const cStart = Math.max(cur, uA)
        if (uB > cStart + 1) {
          emitSeg(cStart, uB, true)
          cur = uB
        }
      }
      if (dEnd > cur + 1) emitSeg(cur, dEnd, false)
    }

    if (sCfg.orientation === 'horizontal') {
      const bx0 = rx1 + sCfg.bayStartOffset
      const bx1 = bx0 + sSpan
      const trStart = bx0 - sOverStart
      const trEnd = bx1 + sOverEnd
      const unitDepthSpansH = sCfg.positionedUnits.map((pu) => [ry1 + pu.y1, ry1 + pu.y2] as [number, number])
      for (const toff of sCfg.trackOffsets) {
        if (sCfg.blockZones && sCfg.blockZones.length > 0) {
          for (const bz of sCfg.blockZones) {
            const { dA, dB } = cadTrackRun(sCfg, bz)
            drawPlanTrackRun(bx0 + toff, ry1 + dA, ry1 + dB, sTrackBarW, true, unitDepthSpansH)
          }
        } else {
          const { dA, dB } = cadTrackRun(sCfg, { depthStart: 0, depthEnd: sCfg.roomLengthY })
          drawPlanTrackRun(bx0 + toff, ry1 + dA, ry1 + dB, sTrackBarW, true, unitDepthSpansH)
        }
      }

      const hNormX = sCfg.handleSide === 'start' ? -1 : 1
      const hEdgeX = sCfg.handleSide === 'start' ? bx0 : bx1
      for (const pu of sCfg.positionedUnits) {
        const uY1 = ry1 + pu.y1
        const uY2 = ry1 + pu.y2
        const uH = pu.y2 - pu.y1
        dxf.rect(bx0, uY1, sSpan, uH, 'COMPACTOR_UNITS', 5)
        for (let b = 1; b < sNumBays; b++) dxf.line(bx0 + sBayCum[b], uY1, bx0 + sBayCum[b], uY2, 'COMPACTOR_UNITS', 5)
        if (pu.type === 'SFFU') {
          for (let b = 0; b < sNumBays; b++) {
            dxf.line(bx0 + sBayCum[b], uY1, bx0 + sBayCum[b + 1], uY2, 'COMPACTOR_UNITS', 5, 'DASHED')
            dxf.line(bx0 + sBayCum[b], uY2, bx0 + sBayCum[b + 1], uY1, 'COMPACTOR_UNITS', 5, 'DASHED')
          }
        }
        const doorDir = pu.type === 'DFMU-D'
          ? drawDfmuBayDoors(bx0, uY1, bx1, uY2, true, pu.y1, pu.y2, pu.x1, pu.x2)
          : 0
        if (pu.type === 'DFMU' || pu.type === 'DFMU-D' || pu.type === 'DFFU') {
          if (pu.unit.faces > 1) {
            const halfD = pu.unit.faceDepths?.[0] ?? Math.round(pu.unit.depth / 2)
            const door = doorDir && pu.unit.faceDepths?.length === 2 ? uH - pu.unit.faceDepths[0] - pu.unit.faceDepths[1] : 0
            const faceStart = uY1 + (doorDir < 0 ? door : 0)
            const faceEnd = uY2 - (doorDir > 0 ? door : 0)
            dxf.line(bx0, faceStart + halfD, bx1, faceStart + halfD, 'COMPACTOR_UNITS', 5, 'DASHED')
            if (pu.type !== 'DFFU' && sCfg.handleDepthMm > 0) {
              drawHandle3Arm(hEdgeX, faceStart + halfD, hNormX, 0, sCfg.handleDepthMm)
            }
            const nonHdlEdgeX = sCfg.handleSide === 'start' ? bx1 : bx0
            const halfDimInX = sCfg.handleSide === 'start' ? bx1 - 75 : bx0 + 75
            dxf.dimV(nonHdlEdgeX, halfDimInX, faceStart, faceStart + halfD, String(halfD), 'DIMENSIONS', 58, 7)
            dxf.dimV(nonHdlEdgeX, halfDimInX, faceStart + halfD, faceEnd, String(Math.round(faceEnd - faceStart - halfD)), 'DIMENSIONS', 58, 7)
          }
          if (pu.type === 'DFFU') {
            for (let b = 0; b < sNumBays; b++) {
              dxf.line(bx0 + sBayCum[b], uY1, bx0 + sBayCum[b + 1], uY2, 'COMPACTOR_UNITS', 5, 'DASHED')
              dxf.line(bx0 + sBayCum[b], uY2, bx0 + sBayCum[b + 1], uY1, 'COMPACTOR_UNITS', 5, 'DASHED')
            }
          }
        } else if (pu.type === 'SFMU' && sCfg.handleDepthMm > 0) {
          drawHandle3Arm(hEdgeX, uY1 + uH / 2, hNormX, 0, sCfg.handleDepthMm)
        }
        const hasSideDimH = pu.unit.faces > 1 && (pu.type === 'DFMU' || pu.type === 'DFMU-D' || pu.type === 'DFFU')
        const lblH = fitPlanLabelHeight(pu.label, sSpan, uH, 110, hasSideDimH, getExplicitTextSize(pu.label))
        dxf.text(bx0 + sSpan * 0.5, uY1 + uH / 2, pu.label, lblH, 'TEXT', { color: 1, hAlign: 1, vAlign: 2 })
      }

      for (const ab of sCfg.aisleBoxes || [sCfg.aisleBox]) {
        if (ab.width < 350) continue
        const ay1 = ry1 + ab.y1
        const ay2 = ry1 + ab.y2
        const aisleStrH = `AISLE SPACE (${ab.width})`
        dxf.text(bx0 + sSpan * 0.5, (ay1 + ay2) * 0.5, aisleStrH, fitPlanLabelHeight(aisleStrH, sSpan, ab.width, 115, false, getExplicitTextSize('AISLE')), 'AISLE', { color: 6, hAlign: 1, vAlign: 2 })
      }

      const hTipX = sCfg.handleSide === 'start' ? bx0 - Math.min(220, sCfg.handleDepthMm) : bx1 + Math.min(220, sCfg.handleDepthMm)
      const dfmuListH = sCfg.positionedUnits.filter((p) => p.type === 'DFMU' || p.type === 'DFMU-D')
      const midMovH = dfmuListH[Math.floor(dfmuListH.length / 2)] || sCfg.positionedUnits[0]
      if (sCfg.handleDepthMm > 0 && midMovH) {
        drawOperatorPlan(hTipX + hNormX * 195, ry1 + (midMovH.y1 + midMovH.y2) / 2, -hNormX, 0)
      }

      if (isSharedMulti) {
        const minUy = sCfg.positionedUnits.length ? Math.min(...sCfg.positionedUnits.map((u) => ry1 + u.y1)) : ry1
        const maxUy = sCfg.positionedUnits.length ? Math.max(...sCfg.positionedUnits.map((u) => ry1 + u.y2)) : ry2
        const depthOnRight = sCfg.handleSide === 'start'
        const unitDimOriginX = depthOnRight ? (bx1 >= rx2 - 500 ? rx2 : bx1) : (bx0 <= rx1 + 500 ? rx1 : bx0)
        const unitDimX = depthOnRight ? Math.max(rx2 + 620, unitDimOriginX + 340) + sIdx * 240 : Math.min(rx1 - 520, unitDimOriginX - 340) - sIdx * 240
        for (const pu of sCfg.positionedUnits) {
          dxf.dimV(unitDimOriginX, unitDimX, ry1 + pu.y1, ry1 + pu.y2, String(Math.round(pu.y2 - pu.y1)), 'DIMENSIONS', 82, 1)
        }
        for (const ab of sCfg.aisleBoxes || [sCfg.aisleBox]) {
          if (ab.width < 200) continue
          dxf.dimV(unitDimOriginX, unitDimX, ry1 + ab.y1, ry1 + ab.y2, String(ab.width), 'DIMENSIONS', 82, 6)
        }
        const baysOnStartSideH = sCfg.aisleSide !== 'end'
        const useTopShared = baysOnStartSideH ? maxUy >= ry2 - 500 || minUy >= ry1 + 400 : minUy > ry1 + 500 && maxUy >= ry2 - 500
        const bayOrigY = useTopShared ? ry2 : ry1
        const bayDirY = useTopShared ? 1 : -1
        const bayDimY = bayOrigY + bayDirY * (420 + sIdx * 220)
        for (let b = 0; b < sNumBays; b++) {
          dxf.dimH(bx0 + sBayCum[b], bx0 + sBayCum[b + 1], bayOrigY, bayDimY, String(sBayWidths[b]), 'DIMENSIONS', 88, 1)
        }
        const cx = bx0 + Math.round(sSpan * 0.2)
        const cy = (minUy + maxUy) * 0.5
        dxf.circle(cx, cy, 190, 'TEXT', 3)
        dxf.text(cx, cy, sysLetter, 180, 'TEXT', { color: 3, hAlign: 1, vAlign: 2 })
      } else {
        // Place unit-by-unit & total depth dimension chain cleanly on the side OPPOSITE the handles ("against the handle")
        const depthOnRight = sCfg.handleSide === 'start'
        const unitDimOriginX = sCfg.hasRoom ? (depthOnRight ? rx2 : rx1) : (depthOnRight ? bx1 : bx0)
        const unitDimX = unitDimOriginX + (depthOnRight ? 430 : -430)
        const totalDepthDimX = unitDimOriginX + (depthOnRight ? 800 : -800)
        for (const pu of sCfg.positionedUnits) {
          dxf.dimV(unitDimOriginX, unitDimX, ry1 + pu.y1, ry1 + pu.y2, String(Math.round(pu.y2 - pu.y1)), 'DIMENSIONS', 92, 1)
        }
        for (const ab of sCfg.aisleBoxes || [sCfg.aisleBox]) {
          if (ab.width <= 0) continue
          dxf.dimV(unitDimOriginX, unitDimX, ry1 + ab.y1, ry1 + ab.y2, String(ab.width), 'DIMENSIONS', 92, 6)
        }
        // Always place bay labels, bay widths, system span, track total & room width on the System Start (SFFU 01) side
        const baysOnTop = sCfg.aisleSide !== 'end'
        const bayOrigY = baysOnTop ? ry2 : ry1
        const bayDirY = baysOnTop ? 1 : -1
        if (sCfg.hasRoom) {
          const hcX1 = sCfg.handleSide === 'start' ? rx1 : bx1
          const hcX2 = sCfg.handleSide === 'start' ? bx0 : rx2
          const hClrVal = Math.round(hcX2 - hcX1)
          if (hClrVal >= 200) {
            const hcOrigY = baysOnTop ? ry1 : ry2
            const hcDimY = baysOnTop ? ry1 - 360 : ry2 + 360
            dxf.dimH(hcX1, hcX2, hcOrigY, hcDimY, String(hClrVal), 'DIMENSIONS', 90, 1)
            const hTipClrX1 = sCfg.handleSide === 'start' ? rx1 : bx1 + Math.min(220, sCfg.handleDepthMm)
            const hTipClrX2 = sCfg.handleSide === 'start' ? bx0 - Math.min(220, sCfg.handleDepthMm) : rx2
            const hTipClr = Math.round(hTipClrX2 - hTipClrX1)
            const corrY = ry1 + Math.round(sCfg.roomLengthY * 0.5)
            if (hTipClr >= 180) {
              dxf.dimH(hTipClrX1, hTipClrX2, corrY, corrY, String(hTipClr), 'DIMENSIONS', 86, 1)
            }
          }
          dxf.dimV(unitDimOriginX, totalDepthDimX, ry1, ry2, String(sCfg.roomLengthY), 'DIMENSIONS', 125, 1)
          dxf.dimH(rx1, rx2, bayOrigY, bayOrigY + bayDirY * 1120, String(sCfg.roomWidthX), 'DIMENSIONS', 125, 1)
        } else {
          dxf.dimV(unitDimOriginX, totalDepthDimX, ry1, ry2, String(sCfg.roomLengthY), 'DIMENSIONS', 120, 1)
        }
        const bayLabelY = bayOrigY + bayDirY * (sCfg.hasRoom ? 355 : 125)
        const bayDimY = bayOrigY + bayDirY * (sCfg.hasRoom ? 535 : 305)
        const spanDimY = bayOrigY + bayDirY * (sCfg.hasRoom ? 745 : 515)
        const trackDimY = bayOrigY + bayDirY * (sCfg.hasRoom ? 945 : 715)
        for (let b = 0; b < sNumBays; b++) {
          const x1 = bx0 + sBayCum[b]
          const x2 = bx0 + sBayCum[b + 1]
          const bayTxtH = getExplicitTextSize('BAY') || 92
          dxf.text((x1 + x2) / 2, bayLabelY, `BAY 0${b + 1}`, bayTxtH, 'TEXT', { color: 7, hAlign: 1, vAlign: 2 })
          dxf.dimH(x1, x2, bayOrigY, bayDimY, String(sBayWidths[b]), 'DIMENSIONS', 100, 1)
        }
        dxf.dimH(bx0, bx1, bayOrigY, spanDimY, String(sSpan), 'DIMENSIONS', 110, 1)
        dxf.dimH(trStart, trEnd, bayOrigY, trackDimY, String(sTrackTotal), 'DIMENSIONS', 115, 1)
        planCenterX = bx0 + sSpan / 2
        planTitleY = ry1 - (baysOnTop ? (sCfg.hasRoom ? 780 : 580) : (sCfg.hasRoom ? 1560 : 1240))
      }
    } else {
      const by0 = ry1 + sCfg.bayStartOffset
      const by1 = by0 + sSpan
      const trStart = by0 - sOverStart
      const trEnd = by1 + sOverEnd
      const unitDepthSpansV = sCfg.positionedUnits.map((pu) => [rx1 + pu.x1, rx1 + pu.x2] as [number, number])
      for (const toff of sCfg.trackOffsets) {
        if (sCfg.blockZones && sCfg.blockZones.length > 0) {
          for (const bz of sCfg.blockZones) {
            const { dA, dB } = cadTrackRun(sCfg, bz)
            drawPlanTrackRun(by0 + toff, rx1 + dA, rx1 + dB, sTrackBarW, false, unitDepthSpansV)
          }
        } else {
          const { dA, dB } = cadTrackRun(sCfg, { depthStart: 0, depthEnd: sCfg.roomWidthX })
          drawPlanTrackRun(by0 + toff, rx1 + dA, rx1 + dB, sTrackBarW, false, unitDepthSpansV)
        }
      }

      const hNormY = sCfg.handleSide === 'start' ? -1 : 1
      const hEdgeY = sCfg.handleSide === 'start' ? by0 : by1
      for (const pu of sCfg.positionedUnits) {
        const uX1 = rx1 + pu.x1
        const uX2 = rx1 + pu.x2
        const uW = pu.x2 - pu.x1
        dxf.rect(uX1, by0, uW, sSpan, 'COMPACTOR_UNITS', 5)
        for (let b = 1; b < sNumBays; b++) dxf.line(uX1, by0 + sBayCum[b], uX2, by0 + sBayCum[b], 'COMPACTOR_UNITS', 5)
        if (pu.type === 'SFFU') {
          for (let b = 0; b < sNumBays; b++) {
            dxf.line(uX1, by0 + sBayCum[b], uX2, by0 + sBayCum[b + 1], 'COMPACTOR_UNITS', 5, 'DASHED')
            dxf.line(uX1, by0 + sBayCum[b + 1], uX2, by0 + sBayCum[b], 'COMPACTOR_UNITS', 5, 'DASHED')
          }
        }
        const doorDir = pu.type === 'DFMU-D'
          ? drawDfmuBayDoors(uX1, by0, uX2, by1, false, pu.y1, pu.y2, pu.x1, pu.x2)
          : 0
        if (pu.type === 'DFMU' || pu.type === 'DFMU-D' || pu.type === 'DFFU') {
          if (pu.unit.faces > 1) {
            const halfD = pu.unit.faceDepths?.[0] ?? Math.round(pu.unit.depth / 2)
            const door = doorDir && pu.unit.faceDepths?.length === 2 ? uW - pu.unit.faceDepths[0] - pu.unit.faceDepths[1] : 0
            const faceStart = uX1 + (doorDir < 0 ? door : 0)
            const faceEnd = uX2 - (doorDir > 0 ? door : 0)
            dxf.line(faceStart + halfD, by0, faceStart + halfD, by1, 'COMPACTOR_UNITS', 5, 'DASHED')
            if (pu.type !== 'DFFU' && sCfg.handleDepthMm > 0) {
              drawHandle3Arm(faceStart + halfD, hEdgeY, 0, hNormY, sCfg.handleDepthMm)
            }
            const edge = sCfg.handleSide === 'start' ? by1 : by0
            if (door > 0) {
              const y = edge + (sCfg.handleSide === 'start' ? -92 : 92)
              const split = faceStart + halfD
              for (const x of [faceStart, split, faceEnd]) {
                dxf.line(x, y - 28, x, y + 28, 'DIMENSIONS', 1)
              }
              for (const [a, b] of [[faceStart, split], [split, faceEnd]]) {
                const mid = (a + b) / 2
                const font = Math.min(66, (b - a) / 4)
                const gap = font * 1.22
                dxf.line(a, y, mid - gap, y, 'DIMENSIONS', 1)
                dxf.line(mid + gap, y, b, y, 'DIMENSIONS', 1)
                dxf.text(mid, y, String(Math.round(b - a)), font, 'DIMENSIONS', { color: 7, hAlign: 1, vAlign: 2 })
              }
            } else {
              const y = edge + (sCfg.handleSide === 'start' ? -155 : 155)
              for (const [a, b] of [[faceStart, faceStart + halfD], [faceStart + halfD, faceEnd]]) {
                dxf.line(a, edge, b, edge, 'DIMENSIONS', 1)
                dxf.text((a + b) / 2, y, String(Math.round(b - a)), 68, 'DIMENSIONS', { color: 7, rotation: 90, hAlign: 1, vAlign: 2 })
              }
            }
          }
          if (pu.type === 'DFFU') {
            for (let b = 0; b < sNumBays; b++) {
              dxf.line(uX1, by0 + sBayCum[b], uX2, by0 + sBayCum[b + 1], 'COMPACTOR_UNITS', 5, 'DASHED')
              dxf.line(uX1, by0 + sBayCum[b + 1], uX2, by0 + sBayCum[b], 'COMPACTOR_UNITS', 5, 'DASHED')
            }
          }
        } else if (pu.type === 'SFMU' && sCfg.handleDepthMm > 0) {
          drawHandle3Arm(uX1 + uW / 2, hEdgeY, 0, hNormY, sCfg.handleDepthMm)
        }
        const hasSideDimV = pu.unit.faces > 1 && (pu.type === 'DFMU' || pu.type === 'DFMU-D' || pu.type === 'DFFU')
        const lblV = fitPlanLabelHeight(pu.label, sSpan, uW, 110, hasSideDimV, getExplicitTextSize(pu.label))
        dxf.text(uX1 + uW / 2, by0 + sSpan * 0.5, pu.label, lblV, 'TEXT', { color: 1, rotation: 90, hAlign: 1, vAlign: 2 })
      }

      for (const ab of sCfg.aisleBoxes || [sCfg.aisleBox]) {
        if (ab.width < 350) continue
        const ax1 = rx1 + ab.x1
        const ax2 = rx1 + ab.x2
        const aisleStrV = `AISLE SPACE (${ab.width})`
        dxf.text((ax1 + ax2) * 0.5, by0 + sSpan * 0.5, aisleStrV, fitPlanLabelHeight(aisleStrV, sSpan, ab.width, 115, false, getExplicitTextSize('AISLE')), 'AISLE', { color: 6, rotation: 90, hAlign: 1, vAlign: 2 })
      }

      const hTipY = sCfg.handleSide === 'start' ? by0 - Math.min(220, sCfg.handleDepthMm) : by1 + Math.min(220, sCfg.handleDepthMm)
      const midMovV = sCfg.positionedUnits.find((p) => p.type === 'DFMU') || sCfg.positionedUnits[0]
      if (sCfg.handleDepthMm > 0 && midMovV) {
        drawOperatorPlan(rx1 + (midMovV.x1 + midMovV.x2) / 2, hTipY + hNormY * 195, 0, -hNormY)
      }

      if (isSharedMulti) {
        const minUx = sCfg.positionedUnits.length ? Math.min(...sCfg.positionedUnits.map((u) => rx1 + u.x1)) : rx1
        const maxUx = sCfg.positionedUnits.length ? Math.max(...sCfg.positionedUnits.map((u) => rx1 + u.x2)) : rx2
        const depthOnTop = sCfg.handleSide === 'start'
        const unitDimOriginY = depthOnTop ? ry2 : ry1
        const unitDimY = depthOnTop ? ry2 + 340 + sIdx * 240 : ry1 - 340 - sIdx * 240
        for (const pu of sCfg.positionedUnits) {
          dxf.dimH(rx1 + pu.x1, rx1 + pu.x2, unitDimOriginY, unitDimY, String(Math.round(pu.x2 - pu.x1)), 'DIMENSIONS', 86, 1)
        }
        for (const ab of sCfg.aisleBoxes || [sCfg.aisleBox]) {
          if (ab.width < 200) continue
          dxf.dimH(rx1 + ab.x1, rx1 + ab.x2, unitDimOriginY, unitDimY, String(ab.width), 'DIMENSIONS', 86, 6)
        }
        const sysMidX = (minUx + maxUx) * 0.5
        const baysOnRight = sCfg.handleDepthMm <= 0 ? sCfg.aisleSide !== 'end' && sysMidX > rx1 + sCfg.roomWidthX * 0.5 : sCfg.aisleSide !== 'end' || sysMidX > rx1 + sCfg.roomWidthX * 0.55
        const bayOrigX = baysOnRight ? rx2 : rx1
        const bayDirX = baysOnRight ? 1 : -1
        const stackStep = sIdx * 220
        const bayLabelX = bayOrigX + bayDirX * (baysOnRight ? 540 : 340 + stackStep)
        const bayDimX = bayOrigX + bayDirX * (baysOnRight ? 740 : 540 + stackStep)
        const spanDimX = bayOrigX + bayDirX * (baysOnRight ? 940 : 740 + stackStep)
        for (let b = 0; b < sNumBays; b++) {
          const y1 = by0 + sBayCum[b]
          const y2 = by0 + sBayCum[b + 1]
          dxf.text(bayLabelX, (y1 + y2) / 2, `BAY 0${b + 1}`, 82, 'TEXT', { color: 7, rotation: 90, hAlign: 1, vAlign: 2 })
          dxf.dimV(bayOrigX, bayDimX, y1, y2, String(sBayWidths[b]), 'DIMENSIONS', 88, 1)
        }
        dxf.dimV(bayOrigX, spanDimX, by0, by1, String(sSpan), 'DIMENSIONS', 96, 1)
        const cx = (minUx + maxUx) * 0.5
        const cy = by0 + Math.round(sSpan * 0.16)
        dxf.circle(cx, cy, 190, 'TEXT', 3)
        dxf.text(cx, cy, sysLetter, 180, 'TEXT', { color: 3, hAlign: 1, vAlign: 2 })
      } else {
        const depthOnTop = sCfg.handleSide === 'start'
        const unitDimOriginY = sCfg.hasRoom ? (depthOnTop ? ry2 : ry1) : (depthOnTop ? by1 : by0)
        const unitDimY = unitDimOriginY + (depthOnTop ? 430 : -430)
        const totalWidthDimY = unitDimOriginY + (depthOnTop ? 800 : -800)
        for (const pu of sCfg.positionedUnits) {
          dxf.dimH(rx1 + pu.x1, rx1 + pu.x2, unitDimOriginY, unitDimY, String(Math.round(pu.x2 - pu.x1)), 'DIMENSIONS', 92, 1)
        }
        for (const ab of sCfg.aisleBoxes || [sCfg.aisleBox]) {
          if (ab.width <= 0) continue
          dxf.dimH(rx1 + ab.x1, rx1 + ab.x2, unitDimOriginY, unitDimY, String(ab.width), 'DIMENSIONS', 92, 6)
        }
        // Always place bay labels, bay widths, system span, track total & room length on the System Start (SFFU 01) side
        const baysOnRight = sCfg.aisleSide !== 'end'
        const bayOrigX = baysOnRight ? rx2 : rx1
        const bayDirX = baysOnRight ? 1 : -1
        if (sCfg.hasRoom) {
          const hcY1 = sCfg.handleSide === 'start' ? ry1 : by1
          const hcY2 = sCfg.handleSide === 'start' ? by0 : ry2
          if (Math.round(hcY2 - hcY1) >= 200) {
            const hcOrigX = baysOnRight ? rx1 : rx2
            const hcDimX = baysOnRight ? rx1 - 360 : rx2 + 360
            dxf.dimV(hcOrigX, hcDimX, hcY1, hcY2, String(Math.round(hcY2 - hcY1)), 'DIMENSIONS', 90, 1)
          }
          dxf.dimH(rx1, rx2, unitDimOriginY, totalWidthDimY, String(sCfg.roomWidthX), 'DIMENSIONS', 125, 1)
          dxf.dimV(bayOrigX, bayOrigX + bayDirX * 1140, ry1, ry2, String(sCfg.roomLengthY), 'DIMENSIONS', 125, 1)
        } else {
          dxf.dimH(rx1, rx2, unitDimOriginY, totalWidthDimY, String(sCfg.roomWidthX), 'DIMENSIONS', 120, 1)
        }
        const bayLabelX = bayOrigX + bayDirX * (sCfg.hasRoom ? 355 : 125)
        const bayDimX = bayOrigX + bayDirX * (sCfg.hasRoom ? 535 : 305)
        const spanDimX = bayOrigX + bayDirX * (sCfg.hasRoom ? 745 : 515)
        const trackDimX = bayOrigX + bayDirX * (sCfg.hasRoom ? 945 : 715)
        for (let b = 0; b < sNumBays; b++) {
          const y1 = by0 + sBayCum[b]
          const y2 = by0 + sBayCum[b + 1]
          const bayTxtV = getExplicitTextSize('BAY') || 92
          dxf.text(bayLabelX, (y1 + y2) / 2, `BAY 0${b + 1}`, bayTxtV, 'TEXT', { color: 7, rotation: 90, hAlign: 1, vAlign: 2 })
          dxf.dimV(bayOrigX, bayDimX, y1, y2, String(sBayWidths[b]), 'DIMENSIONS', 100, 1)
        }
        dxf.dimV(bayOrigX, spanDimX, by0, by1, String(sSpan), 'DIMENSIONS', 110, 1)
        dxf.dimV(bayOrigX, trackDimX, trStart, trEnd, String(sTrackTotal), 'DIMENSIONS', 115, 1)
        planCenterX = rx1 + sCfg.roomWidthX / 2
        planTitleY = sCfg.hasRoom
          ? Math.min(depthOnTop ? ry1 - wallT - 540 : ry1 - 1220, by0 - 720)
          : Math.min(unitDimOriginY - (depthOnTop ? 720 : 1220), by0 - 720)
      }
    }
  }

  if (allPlanSystems.length === 0 && cfg.hasRoom) {
    dxf.dimH(rx1, rx2, ry1, ry1 - 450, String(cfg.roomWidthX), 'DIMENSIONS', 125, 1)
    dxf.dimV(rx1, rx1 - 450, ry1, ry2, String(cfg.roomLengthY), 'DIMENSIONS', 125, 1)
    dxf.text(rx1 + cfg.roomWidthX * 0.5, ry1 + cfg.roomLengthY * 0.5 + 140, `EMPTY ROOM (${cfg.roomWidthX} x ${cfg.roomLengthY} MM)`, 160, 'AISLE', { color: 6, hAlign: 1, vAlign: 2 })
    dxf.text(rx1 + cfg.roomWidthX * 0.5, ry1 + cfg.roomLengthY * 0.5 - 160, 'SELECT AREA ON ROOM TO PLACE SYSTEM', 130, 'TEXT', { color: 3, hAlign: 1, vAlign: 2 })
    planCenterX = rx1 + cfg.roomWidthX / 2
    planTitleY = ry1 - 780
  } else if (isSharedMulti) {
    if (cfg.hasRoom) {
      dxf.dimH(rx1, rx2, ry2, ry2 + 440 + allPlanSystems.length * 240, String(cfg.roomWidthX), 'DIMENSIONS', 125, 1)
      dxf.dimV(rx1, rx1 - 980, ry1, ry2, String(cfg.roomLengthY), 'DIMENSIONS', 125, 1)
    }
    planCenterX = rx1 + cfg.roomWidthX / 2
    planTitleY = ry1 - (cfg.hasRoom ? 960 : 760)
  }

  const bottomOutwardDoorClear = cfg.hasRoom
    ? Math.max(
        0,
        ...cfg.doors
          .filter((d) => d.wall === 'bottom' && (d.swing === 'outward' || d.swing === 'double_outward'))
          .map((d) => (d.swing === 'double_outward' ? d.width * 0.5 : d.width)),
      )
    : 0
  if (bottomOutwardDoorClear > 0) {
    planTitleY = Math.min(planTitleY, ry1 - wallT - bottomOutwardDoorClear - 420)
  }

  dxf.text(planCenterX, planTitleY, 'PLAN', 200, 'TEXT', { color: 1, hAlign: 1, vAlign: 2 })
  dxf.line(planCenterX - 340, planTitleY - 135, planCenterX + 340, planTitleY - 135, 'DIMENSIONS', 1)

  if (summary.rows.length) {
    const setsLabel = summary.rows.map(({ name, sets }) =>
      `${isSharedMulti ? name + ' - ' : ''}${sets} ${sets === 1 ? 'SET' : 'SETS'}`).join('   /   ')
    const size = Math.max(60, Math.min(160, Math.floor(Math.max(2000, cfg.roomWidthX) / (setsLabel.length * 0.65))))
    dxf.text(planCenterX, planTitleY - 290, setsLabel, size, 'TEXT', { color: 1, hAlign: 1, vAlign: 2 })
  }

  if (allPlanSystems.length === 0) {
    dxf.rect(rxT1, 2280 + tblDy, rW, 920, 'TITLE_BLOCK', 7)
    dxf.text((rxT1 + rxT2) / 2, 2860 + tblDy, cfg.clientName ? `CLIENT: ${cfg.clientName}` : 'CLIENT:', 155, 'TITLE_BLOCK', { color: 5, hAlign: 1, vAlign: 2 })
    dxf.text((rxT1 + rxT2) / 2, 2500 + tblDy, drawingTitle ? `DRAWING: ${drawingTitle}` : `PROJECT: ${systemTitle}`, 108, 'TITLE_BLOCK', { color: 5, hAlign: 1, vAlign: 2 })
    dxf.rect(rxT1, 1140 + tblDy, rW, 1020, 'TITLE_BLOCK', 7)
    dxf.text((rxT1 + rxT2) / 2, 1650 + tblDy, 'MYRIAD STORAGE SYSTEM LLP', 148, 'TITLE_BLOCK', { color: 1, hAlign: 1, vAlign: 2 })
    dxf.rect(rxT1, 740 + tblDy, rW, 330, 'TITLE_BLOCK', 7)
    dxf.text((rxT1 + rxT2) / 2, 905 + tblDy, `DATE: ${cfg.date}`, 120, 'TITLE_BLOCK', { color: 5, hAlign: 1, vAlign: 2 })
    dxf.rect(rxT1, 340 + tblDy, rW, 330, 'TITLE_BLOCK', 7)
    dxf.text((rxT1 + rxT2) / 2, 505 + tblDy, `DRAWING NO: ${cfg.drawingNo}`, 115, 'TITLE_BLOCK', { color: 5, hAlign: 1, vAlign: 2 })
    return dxf.build(layers)
  }

  // Front Elevation (double-line structural frame & shelves matching reference AutoCAD drawing, plus optional user-toggled dashed mode)
  const eyTrackTop = eyFloor + cfg.trackHeightMm
  const eyBaseTop = eyTrackTop + cfg.baseHeightMm
  const eyTop = eyFloor + cfg.heightMm
  const useDashedElev = Boolean(cfg.dashedElevation)
  const elevPostHalf = 12
  const elevPlateHalf = 9

  // Crisp continuous floor line & compact wheel-on-track profiles at trackOffsets
  dxf.line(ex0 - Math.max(140, elevOverLeft + 40), eyFloor, ex0 + systemSpan + Math.max(620, elevOverRight + 480), eyFloor, 'TRACKS', 7)
  // Base trolley box in black/white (color 7) sitting cleanly at trackTop .. baseTop
  dxf.rect(ex0, eyTrackTop, systemSpan, cfg.baseHeightMm, 'TRACKS', 7)

  const eRailBarW = Math.max(20, Math.min(120, Math.round(cfg.trackBarWidthMm ?? 28)))
  for (const toff of cfg.trackOffsets) {
    const tCx = ex0 + toff + eRailBarW * 0.5
    const flangeH = Math.max(12, Math.min(20, Math.round(cfg.trackHeightMm * 0.3)))
    const wheelR = Math.max(10, Math.min(18, Math.round((cfg.trackHeightMm - flangeH) * 0.55)))
    const flangeW = Math.max(64, eRailBarW + 34)
    dxf.rect(tCx - flangeW * 0.5, eyFloor, flangeW, flangeH, 'TRACKS', 7)
    dxf.rect(tCx - eRailBarW * 0.5, eyFloor + flangeH, eRailBarW, Math.max(10, cfg.trackHeightMm - flangeH), 'TRACKS', 7)
    dxf.circle(tCx, eyTrackTop - wheelR - 2, wheelR, 'TRACKS', 7)
  }

  // Outer blue body frame + full-height continuous double upright corner & bay divider posts + per-bay top & bottom deck channels
  const elevPostY1 = eyBaseTop + elevPlateHalf * 2
  const elevPostY2 = eyTop - elevPlateHalf * 2
  const elevInnerX1 = ex0 + elevPostHalf * 2
  const elevInnerX2 = ex0 + systemSpan - elevPostHalf * 2
  dxf.rect(ex0, eyBaseTop, systemSpan, cfg.bodyHeightMm, 'ELEVATION', 5)
  dxf.line(elevInnerX1, eyBaseTop, elevInnerX1, eyTop, 'ELEVATION', 5)
  dxf.line(elevInnerX2, eyBaseTop, elevInnerX2, eyTop, 'ELEVATION', 5)
  for (let b = 1; b < numBays; b++) {
    const bx = ex0 + bayCum[b]
    dxf.line(bx - elevPostHalf, eyBaseTop, bx - elevPostHalf, eyTop, 'ELEVATION', 5)
    dxf.line(bx + elevPostHalf, eyBaseTop, bx + elevPostHalf, eyTop, 'ELEVATION', 5)
  }
  for (let b = 0; b < numBays; b++) {
    const sLeft = ex0 + bayCum[b] + (b === 0 ? elevPostHalf * 2 : elevPostHalf)
    const sRight = ex0 + bayCum[b + 1] - (b === numBays - 1 ? elevPostHalf * 2 : elevPostHalf)
    if (sRight > sLeft + 10) {
      dxf.line(sLeft, elevPostY2, sRight, elevPostY2, 'ELEVATION', 5)
      dxf.line(sLeft, elevPostY1, sRight, elevPostY1, 'ELEVATION', 5)
    }
  }

  // Shelves: double solid blue lines broken cleanly between posts by default; red dashed lines only when explicitly toggled
  for (let c = 1; c < cfg.compartments; c++) {
    const sy = eyBaseTop + c * cfg.compartmentPitchMm
    if (useDashedElev) {
      dxf.line(ex0, sy, ex0 + systemSpan, sy, 'ELEVATION', 1, 'DASHED')
    } else {
      for (let b = 0; b < numBays; b++) {
        const sLeft = ex0 + bayCum[b] + (b === 0 ? elevPostHalf * 2 : elevPostHalf)
        const sRight = ex0 + bayCum[b + 1] - (b === numBays - 1 ? elevPostHalf * 2 : elevPostHalf)
        if (sRight > sLeft + 10) {
          dxf.line(sLeft, sy - elevPlateHalf, sRight, sy - elevPlateHalf, 'ELEVATION', 5)
          dxf.line(sLeft, sy + elevPlateHalf, sRight, sy + elevPlateHalf, 'ELEVATION', 5)
        }
      }
    }
  }

  // Compartment numbers (1..N) large & clearly readable in RED inside rightmost bay, + ONE clean pitch dim inside leftmost bay
  const midBayX = ex0 + systemSpan / 2
  const rightBayCenterX = ex0 + (bayCum[numBays - 1] + bayCum[numBays]) * 0.5
  const compNumH = Math.max(150, Math.min(220, Math.round(cfg.compartmentPitchMm * 0.52)))
  for (let c = 0; c < cfg.compartments; c++) {
    dxf.text(rightBayCenterX, eyBaseTop + (c + 0.5) * cfg.compartmentPitchMm, String(c + 1), compNumH, 'TEXT', { color: 1, hAlign: 1, vAlign: 2 })
  }
  if (cfg.compartments >= 2) {
    const pC1 = eyBaseTop + cfg.compartmentPitchMm + (useDashedElev ? 0 : elevPlateHalf)
    const pC2 = eyBaseTop + 2 * cfg.compartmentPitchMm - (useDashedElev ? 0 : elevPlateHalf)
    const pOrigX = ex0 + elevPostHalf * 2 + 125
    dxf.dimTickV(ex0 + elevPostHalf * 2 + 40, pOrigX, pC1, pC2, String(Math.round(cfg.compartmentPitchMm)), 'DIMENSIONS', 82, 1, 7)
  }

  // Full-height Mechanism Box (trolley floor -> roof) + 3-Arm Handle + Sleek Walking Architect Silhouette
  const mechW = 46
  const ehY = eyBaseTop + cfg.bodyHeightMm * 0.44
  const eHandleW = Math.max(80, Math.min(200, cfg.handleDepthMm || 200))
  dxf.rect(ex0 + systemSpan, eyTrackTop, mechW, cfg.baseHeightMm + cfg.bodyHeightMm, 'TRACKS', 7)
  dxf.line(ex0 + systemSpan + mechW, ehY, ex0 + systemSpan + Math.round(eHandleW * 0.56), ehY, 'TRACKS', 7)
  dxf.line(ex0 + systemSpan + Math.round(eHandleW * 0.56), ehY, ex0 + systemSpan + eHandleW, ehY + 105, 'TRACKS', 7)
  dxf.line(ex0 + systemSpan + Math.round(eHandleW * 0.56), ehY, ex0 + systemSpan + eHandleW, ehY, 'TRACKS', 7)
  dxf.line(ex0 + systemSpan + Math.round(eHandleW * 0.56), ehY, ex0 + systemSpan + eHandleW, ehY - 105, 'TRACKS', 7)
  dxf.circle(ex0 + systemSpan + eHandleW, ehY + 105, 14, 'TRACKS', 7)
  dxf.circle(ex0 + systemSpan + eHandleW, ehY, 14, 'TRACKS', 7)
  dxf.circle(ex0 + systemSpan + eHandleW, ehY - 105, 14, 'TRACKS', 7)
  drawOperatorElevation(ex0 + systemSpan + eHandleW + 30, eyFloor)

  // Architectural tick dimensions with black/white labels matching AutoCAD Elevation reference
  if (numBays > 1) {
    for (let b = 0; b < numBays; b++) dxf.dimTickH(ex0 + bayCum[b], ex0 + bayCum[b + 1], eyTop, eyTop + 230, String(bayWidths[b]), 'DIMENSIONS', 100, 1, 7)
    dxf.dimTickH(ex0, ex0 + systemSpan, eyTop, eyTop + 455, String(systemSpan), 'DIMENSIONS', 115, 1, 7)
    dxf.dimTickH(ex0 - elevOverLeft, ex0 + systemSpan + elevOverRight, eyTop, eyTop + 685, String(trackTotal), 'DIMENSIONS', 120, 1, 7)
  } else {
    dxf.dimTickH(ex0, ex0 + systemSpan, eyTop, eyTop + 230, String(systemSpan), 'DIMENSIONS', 115, 1, 7)
    dxf.dimTickH(ex0 - elevOverLeft, ex0 + systemSpan + elevOverRight, eyTop, eyTop + 465, String(trackTotal), 'DIMENSIONS', 120, 1, 7)
  }

  dxf.dimTickV(ex0, ex0 - 260, eyBaseTop, eyTop, String(cfg.bodyHeightMm), 'DIMENSIONS', 110, 1, 7)
  dxf.dimTickV(ex0, ex0 - 540, eyFloor, eyTop, String(cfg.heightMm), 'DIMENSIONS', 120, 1, 7)
  if (cfg.baseTrackMm > 0) {
    dxf.dimTickV(
      ex0,
      ex0 - 90,
      eyTrackTop,
      eyBaseTop,
      String(cfg.baseHeightMm),
      'DIMENSIONS',
      85,
      1,
      7,
      { x: ex0 - 250, y: eyFloor - 110, rot: 0 },
    )
    dxf.line(ex0 - 90, eyTrackTop, ex0 - 90, eyFloor - 110, 'DIMENSIONS', 1)
    dxf.line(ex0 - 90, eyFloor - 110, ex0 - 175, eyFloor - 110, 'DIMENSIONS', 1)

    dxf.dimTickV(
      ex0 + systemSpan,
      ex0 + systemSpan + 42,
      eyFloor,
      eyTrackTop,
      String(cfg.trackHeightMm),
      'DIMENSIONS',
      85,
      1,
      7,
      { x: ex0 + systemSpan - 125, y: eyFloor - 135, rot: 0 },
    )
    dxf.line(ex0 + systemSpan + 42, eyFloor, ex0 + systemSpan + 42, eyFloor - 135, 'DIMENSIONS', 1)
    dxf.line(ex0 + systemSpan + 42, eyFloor - 135, ex0 + systemSpan - 55, eyFloor - 135, 'DIMENSIONS', 1)
  }
  dxf.text(midBayX, eyFloor - 475, 'FRONT ELEVATION', 200, 'TEXT', { color: 1, hAlign: 1, vAlign: 2 })
  dxf.line(midBayX - 1100, eyFloor - 610, midBayX + 1100, eyFloor - 610, 'DIMENSIONS', 1)

  // Front isometric view, matching PLAN LAYOUT 3141
  // b = bay span going UP-LEFT (-cos30, +sin30); d = unit depth going UP-RIGHT (+cos30, +sin30); z = vertical height
  const cos30 = Math.cos(Math.PI / 6)
  const sin30 = Math.sin(Math.PI / 6)
  const isoRightBaseX = isoX0 + systemSpan * cos30
  const iso = (b: number, d: number, z: number): [number, number] => [
    isoRightBaseX + (d - b) * cos30,
    isoY0 + (b + d) * sin30 + z,
  ]
  const zTr = cfg.trackHeightMm
  const zB = cfg.trackHeightMm + cfg.baseHeightMm
  const zT = cfg.heightMm
  const postT = 32
  const shelfT = 28
  const shelfVisDepth = Math.min(dFull / 2, cfg.compartmentPitchMm - shelfT - 32)

  // Floor Guide Track Rails protruding cleanly in front of the trolley matching cfg.trackOffsets, trackBarWidthMm & trackLengthExtraMm
  const isoTrackW = Math.max(22, Math.min(120, Math.round(Number(cfg.trackBarWidthMm ?? 28))))
  const isoTrackProj = Math.max(300, Math.min(1400, 750 + Math.round((cfg.trackLengthExtraMm ?? 0) * 0.35)))
  const railPositions = cfg.trackOffsets.length > 0
    ? cfg.trackOffsets.map((t) => Math.max(20, Math.min(systemSpan - isoTrackW - 20, Math.round(systemSpan - t - isoTrackW))))
    : [Math.min(260, systemSpan * 0.14), Math.max(280, systemSpan - Math.min(260, systemSpan * 0.14))]

  // The cover projects towards the viewer. At b=0 the far silhouette
  // falls at covD2 + covOut, so the trolley and panel edges resume there.
  const covOut = Math.min(50, dFull / 18)
  const halfCover = Math.min(100, dFull / 9)
  const covD1 = dFull / 2 - halfCover
  const covD2 = dFull / 2 + halfCover
  const coverEnd = covD2 + covOut
  const covZ1 = zTr
  const covZ2 = zT
  dxf.polyline([iso(0, 0, zTr), iso(systemSpan, 0, zTr), iso(systemSpan, 0, zB), iso(0, 0, zB)], 'ISOMETRIC', true, 7)
  for (const [start, end] of [[0, covD1], [coverEnd, dFull]]) {
    dxf.line(...iso(0, start, zTr), ...iso(0, end, zTr), 'ISOMETRIC', 7)
    dxf.line(...iso(0, start, zB), ...iso(0, end, zB), 'ISOMETRIC', 7)
  }
  dxf.line(...iso(0, dFull, zTr), ...iso(0, dFull, zB), 'ISOMETRIC', 7)
  dxf.line(...iso(0, dFull, zB), ...iso(0, dFull, zT), 'ISOMETRIC', 5)
  dxf.polyline([iso(0, 0, zT), iso(systemSpan, 0, zT), iso(systemSpan, dFull, zT), iso(0, dFull, zT)], 'ISOMETRIC', true, 5)
  dxf.line(...iso(0, dFull / 2, zT), ...iso(systemSpan, dFull / 2, zT), 'ISOMETRIC', 7, 'DASHED')

  for (const bRail of railPositions) {
    // Close the exposed end across the full flange, including the two outer lines.
    const outer = bRail - 10
    const width = isoTrackW + 20
    for (const b of [outer, outer + width / 2, outer + width]) {
      dxf.line(...iso(b, -isoTrackProj, zTr), ...iso(b, 0, zTr), 'TRACKS', 7)
    }
    dxf.line(...iso(outer, -isoTrackProj, zTr), ...iso(outer + width, -isoTrackProj, zTr), 'TRACKS', 7)
  }

  // Outer left gable post & Bay divider upright strips (Blue color 5) + dashed bay splits across roof
  for (let bi = 0; bi <= numBays; bi++) {
    const bPos = bayCum[bi]
    const bL = bi === numBays ? bPos - postT : bPos
    const bR = bi === 0 ? bPos + postT : bi === numBays ? bPos : bPos + postT
    // The roof and trolley already provide the horizontal edges.
    for (const b of [bL, bR]) dxf.line(...iso(b, 0, zB), ...iso(b, 0, zT), 'ISOMETRIC', 5)
    if (bi > 0 && bi < numBays) {
      dxf.line(...iso(bPos, 0, zT), ...iso(bPos, dFull, zT), 'ISOMETRIC', 7, 'DASHED')
    }
  }

  // Short hidden lines trace the depth and rear edge inside each pair of posts.
  for (let bi = 0; bi < numBays; bi++) {
    const right = bayCum[bi] + postT
    const left = bayCum[bi + 1] - (bi === numBays - 1 ? postT : 0)
    const recess = Math.max(0, Math.min(shelfVisDepth, left - right))
    for (let c = 0; c < cfg.compartments; c++) {
      const z = zB + c * cfg.compartmentPitchMm
      if (c > 0) {
        dxf.line(...iso(right, 0, z), ...iso(left, 0, z), 'ISOMETRIC', 5)
        dxf.line(...iso(right, 0, z - shelfT), ...iso(left, 0, z - shelfT), 'ISOMETRIC', 5)
      }
      if (recess > 0) {
        // Clip the hidden back edge at the inside face of the right post.
        const back = iso(left, recess, z)
        dxf.line(...iso(left, 0, z), ...back, 'ISOMETRIC', 7, 'DASHED')
        if (right + recess < left) {
          dxf.line(...back, ...iso(right + recess, recess, z), 'ISOMETRIC', 7, 'DASHED')
        }
        dxf.line(...back, ...iso(left, recess, z + Math.min(32, cfg.compartmentPitchMm - recess)), 'ISOMETRIC', 7, 'DASHED')
      }
      if (bi === numBays - 1) {
        const pitch = cfg.compartmentPitchMm
        const b = left - Math.min(95, (left - right) * 0.16)
        const mid = z + pitch / 2
        const font = Math.min(115, pitch * 0.29, (left - right) * 0.17)
        const gap = font * 1.18
        dxf.line(...iso(b, 0, z), ...iso(b, 0, mid - gap), 'DIMENSIONS', 1)
        dxf.line(...iso(b, 0, mid + gap), ...iso(b, 0, z + pitch), 'DIMENSIONS', 1)
        for (const level of c === 0 ? [z, z + pitch] : [z + pitch]) {
          dxf.line(...iso(b - 30, 0, level), ...iso(b + 30, 0, level), 'DIMENSIONS', 1)
        }
        dxf.text(...iso(b, 0, mid), String(Math.round(pitch)), font, 'DIMENSIONS', { color: 7, rotation: 90, hAlign: 1, vAlign: 2 })
      }
      if (bi === 0) {
        const pos = iso(right + (left - right) / 3, 0, z + (cfg.compartmentPitchMm - shelfT) / 2)
        const size = Math.min(280, cfg.compartmentPitchMm * 0.84, (left - right) * 0.48)
        dxf.text(...pos, String(c + 1), size, 'TEXT', { color: 1, hAlign: 1, vAlign: 2 })
      }
    }
    dxf.line(...iso(right, 0, zT - shelfT), ...iso(left, 0, zT - shelfT), 'ISOMETRIC', 5)
  }

  // Draw each visible edge once, including the short return at the bottom.
  dxf.polyline([iso(-covOut, covD1, covZ1), iso(-covOut, covD2, covZ1),
    iso(-covOut, covD2, covZ2), iso(-covOut, covD1, covZ2)], 'TRACKS', true, 7)
  dxf.polyline([iso(-covOut, covD1, covZ1), iso(0, covD1, covZ1),
    iso(0, covD1, covZ2), iso(-covOut, covD1, covZ2)], 'TRACKS', false, 7)
  // The rear edge of the cap is already part of the roof perimeter.
  dxf.line(...iso(0, covD2, covZ2), ...iso(-covOut, covD2, covZ2), 'TRACKS', 7)

  // True 3D Isometric 3-Spoke Rotating Handle on Drive Mechanism Cover (aligned in d-z plane)
  const hCenterZ = zB + Math.round(cfg.bodyHeightMm * 0.38)
  const hCenterD = dFull / 2
  const isoHub = iso(-covOut, hCenterD, hCenterZ)
  const radius = Math.min(145, dFull * 0.19)
  const hubRadius = radius * 0.16
  const gripRadius = radius * 0.09
  dxf.circle(...isoHub, hubRadius, 'TRACKS', 7)
  // Trim each spoke to the hub and grip instead of crossing their centres.
  for (const degrees of [30, 150, 270]) {
    const angle = degrees * Math.PI / 180
    const point = (distance: number): [number, number] =>
      [isoHub[0] + distance * Math.cos(angle), isoHub[1] + distance * Math.sin(angle)]
    dxf.line(...point(hubRadius), ...point(radius - gripRadius), 'TRACKS', 7)
    dxf.circle(...point(radius), gripRadius, 'TRACKS', 7)
  }

  // Slim index holders with a folded top edge and a plain front face.
  const idxZ1 = zB + Math.round(cfg.bodyHeightMm * 0.55)
  const idxZ2 = Math.min(covZ2 - 24, idxZ1 + 250)
  const drawIndexPocket = (lo: number, hi: number) => {
    const mid = (lo + hi) / 2
    const half = Math.min(65, (hi - lo) * 0.32)
    const left = mid - half
    const right = mid + half
    const base = iso(-10, left, idxZ1)
    const top = iso(-10, left, idxZ2)
    const corner = iso(-10, right, idxZ2)
    const notch = Math.min(13, half / 4)
    const rim = Array.from({ length: 9 }, (_, i) => {
      const a = Math.PI * i / 8
      return iso(-10, mid + notch * Math.cos(a), idxZ2 - notch * Math.sin(a))
    })
    dxf.polyline([base, iso(-10, right, idxZ1), corner, ...rim, top], 'TEXT', true, 7)
    dxf.polyline([base, iso(0, left, idxZ1), iso(0, left, idxZ2), top], 'TEXT', false, 7)
    dxf.polyline([iso(0, left, idxZ2), iso(0, right, idxZ2), corner], 'TEXT', false, 7)
    return iso(-10, mid, (idxZ1 + idxZ2) / 2)
  }
  drawIndexPocket(0, covD1)
  const pocket = drawIndexPocket(coverEnd, dFull)

  // Keep leaders clear of the end panel dimensions.
  const drawIsoLeader = (tipPt: [number, number], endPt: [number, number], labelTxt: string) => {
    const dx = endPt[0] - tipPt[0]
    const dy = endPt[1] - tipPt[1]
    const len = Math.max(1, Math.hypot(dx, dy))
    const ux = dx / len
    const uy = dy / len
    const px = -uy
    const py = ux
    const aLen = 90
    const aHalf = 19
    dxf.line(tipPt[0], tipPt[1], endPt[0], endPt[1], 'TEXT', 7)
    dxf.solidTriangle(
      tipPt[0],
      tipPt[1],
      tipPt[0] + ux * aLen + px * aHalf,
      tipPt[1] + uy * aLen + py * aHalf,
      tipPt[0] + ux * aLen - px * aHalf,
      tipPt[1] + uy * aLen - py * aHalf,
      'TEXT',
      7,
    )
    dxf.text(endPt[0] + 24, endPt[1], labelTxt, 184, 'TEXT', { color: 7, vAlign: 2 })
  }

  const rightMostIsoX = Math.max(iso(0, dFull, zB)[0], isoHub[0])
  const handleY = Math.max(isoY0 + 440, isoHub[1] - 610)
  drawIsoLeader(pocket, [rightMostIsoX + 350, Math.max(handleY + 290, pocket[1] - 580)], 'Index')
  drawIsoLeader(isoHub, [rightMostIsoX + 400, handleY], 'Handle')
  drawIsoLeader(iso(-covOut, hCenterD, zB + cfg.bodyHeightMm * 0.21),
    [rightMostIsoX + 350, handleY - 260], 'Mechanism Box')
  if (cfg.compartments > 1) {
    drawIsoLeader(iso(bayCum[1] * 0.19, 0, zB + cfg.compartmentPitchMm),
      [rightMostIsoX + 310, isoY0 - 60], 'Shelf')
  }
  drawIsoLeader(iso(0, 34, zTr + cfg.baseHeightMm / 2), [isoRightBaseX + 445, isoY0 - 205], 'Trolley')
  const rail = Math.min(...railPositions)
  const railTip = iso(rail, -isoTrackProj * 0.58, zTr)
  const trackLabelY = Math.min(isoY0 - 510, railTip[1] - 210)
  drawIsoLeader(railTip, [isoRightBaseX + 420, trackLabelY], 'Track')

  // Oblique 30° Isometric Architectural Dimension Helper (Red extension/dim lines + ticks, Black/White label)
  const isoDim = (pA: [number, number], pB: [number, number], offX: number, offY: number, label: string, txtH = 85) => {
    const qA: [number, number] = [pA[0] + offX, pA[1] + offY]
    const qB: [number, number] = [pB[0] + offX, pB[1] + offY]
    const exDirLen = Math.hypot(offX, offY) || 1
    const exExtra = 55
    dxf.line(pA[0], pA[1], qA[0] + (offX / exDirLen) * exExtra, qA[1] + (offY / exDirLen) * exExtra, 'DIMENSIONS', 1)
    dxf.line(pB[0], pB[1], qB[0] + (offX / exDirLen) * exExtra, qB[1] + (offY / exDirLen) * exExtra, 'DIMENSIONS', 1)
    dxf.line(qA[0], qA[1], qB[0], qB[1], 'DIMENSIONS', 1)
    const tickS = offY > 0 ? 24 : 42
    dxf.line(qA[0] - tickS, qA[1] - tickS, qA[0] + tickS, qA[1] + tickS, 'DIMENSIONS', 1)
    dxf.line(qB[0] - tickS, qB[1] - tickS, qB[0] + tickS, qB[1] + tickS, 'DIMENSIONS', 1)
    const angle = offY > 0 && pA[1] !== pB[1] ? (offX < 0 ? 30 : -30) : 0
    const normal = angle * Math.PI / 180
    const gap = angle ? txtH * 0.62 : 36
    dxf.text((qA[0] + qB[0]) / 2 - gap * Math.sin(normal), (qA[1] + qB[1]) / 2 + gap * Math.cos(normal), label, txtH, 'DIMENSIONS',
      { color: 7, rotation: angle, hAlign: 1, vAlign: 2 })
  }

  // 3141 roof and side dimensions:
  // 1) Left Total Height (2200) — oblique UP-LEFT (-cos30, +sin30) extension ticks parallel to front bay edge
  const hBotIso = iso(systemSpan, 0, 0)
  const hTopIso = iso(systemSpan, 0, zT)
  const hOffX = -cos30 * 165
  const hOffY = sin30 * 165
  dxf.line(hBotIso[0], hBotIso[1], hBotIso[0] + hOffX - cos30 * 50, hBotIso[1] + hOffY + sin30 * 50, 'DIMENSIONS', 1)
  dxf.line(hTopIso[0], hTopIso[1], hTopIso[0] + hOffX - cos30 * 50, hTopIso[1] + hOffY + sin30 * 50, 'DIMENSIONS', 1)
  dxf.line(hBotIso[0] + hOffX, hBotIso[1] + hOffY, hTopIso[0] + hOffX, hTopIso[1] + hOffY, 'DIMENSIONS', 1)
  dxf.line(hBotIso[0] + hOffX - 36, hBotIso[1] + hOffY - 36, hBotIso[0] + hOffX + 36, hBotIso[1] + hOffY + 36, 'DIMENSIONS', 1)
  dxf.line(hTopIso[0] + hOffX - 36, hTopIso[1] + hOffY - 36, hTopIso[0] + hOffX + 36, hTopIso[1] + hOffY + 36, 'DIMENSIONS', 1)
  dxf.text(hBotIso[0] + hOffX - 92, (hBotIso[1] + hTopIso[1]) * 0.5 + hOffY, String(cfg.heightMm), 158, 'DIMENSIONS', { color: 7, rotation: 90, hAlign: 1, vAlign: 2 })

  // 2) Top-Left Half Depths (305 | 305) & Total Depth (610)
  const halfDIso = cfg.units.find((u) => u.type.startsWith('DFMU'))?.faceDepths?.[0] ?? Math.round(dFull / 2)
  const halfText = Math.min(152, Math.min(halfDIso, dFull - halfDIso) * 0.37)
  isoDim(iso(systemSpan, 0, zT), iso(systemSpan, halfDIso, zT), -cos30 * 105, sin30 * 105, String(Math.round(halfDIso)), halfText)
  isoDim(iso(systemSpan, halfDIso, zT), iso(systemSpan, dFull, zT), -cos30 * 105, sin30 * 105, String(Math.round(dFull - halfDIso)), halfText)
  isoDim(iso(systemSpan, 0, zT), iso(systemSpan, dFull, zT), -cos30 * 345, sin30 * 345, String(dFull), 152)

  // 3) Top-Right Per-Bay Widths (915 | 915 | 915) & System Span (2745)
  for (let bi = 0; numBays > 1 && bi < numBays; bi++) {
    isoDim(iso(bayCum[bi], dFull, zT), iso(bayCum[bi + 1], dFull, zT), cos30 * 150, sin30 * 150, String(bayWidths[bi]), 152)
  }
  isoDim(iso(0, dFull, zT), iso(systemSpan, dFull, zT), cos30 * 380, sin30 * 380, String(systemSpan), 152)

  // 4) Right Cladding Body Height (2040) — oblique extension ticks along (cos30, sin30), text positioned cleanly in upper zone
  const rbPtB = iso(0, dFull, zB)
  const rbPtT = iso(0, dFull, zT)
  const rbOffX = cos30 * 170
  const rbOffY = sin30 * 170
  dxf.line(rbPtB[0], rbPtB[1], rbPtB[0] + rbOffX + cos30 * 50, rbPtB[1] + rbOffY + sin30 * 50, 'DIMENSIONS', 1)
  dxf.line(rbPtT[0], rbPtT[1], rbPtT[0] + rbOffX + cos30 * 50, rbPtT[1] + rbOffY + sin30 * 50, 'DIMENSIONS', 1)
  const heightX = rbPtB[0] + rbOffX
  const heightY = rbPtB[1] + rbOffY + cfg.bodyHeightMm * 0.58
  const heightGap = Math.min(215, cfg.bodyHeightMm * 0.2)
  dxf.line(heightX, rbPtB[1] + rbOffY, heightX, heightY - heightGap, 'DIMENSIONS', 1)
  dxf.line(heightX, heightY + heightGap, heightX, rbPtT[1] + rbOffY, 'DIMENSIONS', 1)
  dxf.line(rbPtB[0] + rbOffX - 36, rbPtB[1] + rbOffY - 36, rbPtB[0] + rbOffX + 36, rbPtB[1] + rbOffY + 36, 'DIMENSIONS', 1)
  dxf.line(rbPtT[0] + rbOffX - 36, rbPtT[1] + rbOffY - 36, rbPtT[0] + rbOffX + 36, rbPtT[1] + rbOffY + 36, 'DIMENSIONS', 1)
  dxf.text(heightX, heightY, String(cfg.bodyHeightMm), 158, 'DIMENSIONS', { color: 7, rotation: 90, hAlign: 1, vAlign: 2 })

  // 5) Bottom-Right Trolley Height (100 = zTr..zB) & Front-Corner Track Clearance (60 = 0..zTr)
  const rbPtTr = iso(0, dFull, zTr)
  dxf.line(rbPtTr[0], rbPtTr[1], rbPtTr[0] + rbOffX + cos30 * 50, rbPtTr[1] + rbOffY + sin30 * 50, 'DIMENSIONS', 1)
  dxf.line(rbPtTr[0] + rbOffX, rbPtTr[1] + rbOffY, rbPtB[0] + rbOffX, rbPtB[1] + rbOffY, 'DIMENSIONS', 1)
  dxf.line(rbPtTr[0] + rbOffX - 36, rbPtTr[1] + rbOffY - 36, rbPtTr[0] + rbOffX + 36, rbPtTr[1] + rbOffY + 36, 'DIMENSIONS', 1)
  const baseDimX = rbPtTr[0] + rbOffX
  // Keep the dimension below the projected bottom of even a shallow cover.
  const baseDimY = Math.min(rbPtTr[1] + rbOffY - 240, isoY0 + 5)
  dxf.line(baseDimX, rbPtTr[1] + rbOffY, baseDimX, baseDimY, 'DIMENSIONS', 1)
  dxf.line(baseDimX, baseDimY, baseDimX - 54, baseDimY, 'DIMENSIONS', 1)
  dxf.text(baseDimX - 70, baseDimY, String(cfg.baseHeightMm), 148, 'DIMENSIONS', { color: 7, hAlign: 2, vAlign: 2 })

  const fCornerB = iso(0, 0, 0)
  const fCornerTr = iso(0, 0, zTr)
  const fDimX = fCornerB[0] - 42
  dxf.line(fCornerB[0], fCornerB[1], fDimX - 24, fCornerB[1], 'DIMENSIONS', 1)
  dxf.line(fCornerTr[0], fCornerTr[1], fDimX - 24, fCornerTr[1], 'DIMENSIONS', 1)
  dxf.line(fDimX, fCornerB[1] - 45, fDimX, fCornerTr[1], 'DIMENSIONS', 1)
  dxf.line(fDimX - 22, fCornerB[1] - 22, fDimX + 22, fCornerB[1] + 22, 'DIMENSIONS', 1)
  dxf.line(fDimX - 22, fCornerTr[1] - 22, fDimX + 22, fCornerTr[1] + 22, 'DIMENSIONS', 1)
  dxf.line(fDimX, fCornerB[1] - 45, fDimX - 55, fCornerB[1] - 45, 'DIMENSIONS', 1)
  dxf.text(fDimX - 75, fCornerB[1] - 90, String(cfg.trackHeightMm), 158, 'DIMENSIONS', { color: 7, hAlign: 2, vAlign: 2 })

  const isoTitleY = Math.min(isoY0 - 860, trackLabelY - 360)
  const isoTitleX = (isoX0 + rightMostIsoX + 780) / 2
  const titleSize = Math.min(330, (rightMostIsoX - isoX0 + 1420) / 12)
  dxf.text(isoTitleX, isoTitleY, 'FRONT ISOMETRIC VIEW', titleSize, 'TEXT', { color: 1, hAlign: 1, vAlign: 2 })

  // BOX FILE Isometric Inset Diagram (350 H x 290 D x 85 W mm — exact replica of PLAN_LAYOUT_1726.dwg with beveled inner top rim, spine ruled label + oval finger hole)
  const bfX = bfBaseX
  const bfY = bfBaseY
  const bfS = 2.35
  const bfIso = (u: number, v: number, z: number): [number, number] => [
    bfX + (u + v) * cos30 * bfS,
    bfY + (v - u) * sin30 * bfS + z * bfS,
  ]
  // Front 85mm spine face (going down-right along +u), Right 290mm side face (going up-right along +v), and Open-Back Left Flap (top is open U-shape with NO rear bar)
  dxf.polyline([bfIso(0, 0, 0), bfIso(85, 0, 0), bfIso(85, 0, 350), bfIso(0, 0, 350)], 'TEXT', true, 7)
  dxf.polyline([bfIso(85, 0, 0), bfIso(85, 290, 0), bfIso(85, 290, 350), bfIso(85, 0, 350)], 'TEXT', true, 7)
  dxf.line(...bfIso(0, 0, 350), ...bfIso(0, 290, 350), 'TEXT', 7)
  dxf.line(...bfIso(0, 290, 350), ...bfIso(0, 290, 265), 'TEXT', 7)
  // Upper Spine Document Label Window (blank top half + 6 ruled lines below)
  dxf.polyline([bfIso(10, 0, 145), bfIso(75, 0, 145), bfIso(75, 0, 330), bfIso(10, 0, 330)], 'TEXT', true, 7)
  dxf.line(...bfIso(10, 0, 248), ...bfIso(75, 0, 248), 'TEXT', 7)
  for (let rl = 0; rl < 6; rl++) {
    const rz = 160 + rl * 15
    dxf.line(...bfIso(14, 0, rz), ...bfIso(71, 0, rz), 'TEXT', 7)
  }
  // Finger Pull Hole & Outer Trim Ring near bottom of 85mm spine + 4kg label on 290mm side face
  const bfHoleC = bfIso(42.5, 0, 72)
  dxf.circle(bfHoleC[0], bfHoleC[1], 14 * bfS, 'TEXT', 7)
  dxf.circle(bfHoleC[0], bfHoleC[1], 18 * bfS, 'TEXT', 7)
  const bf4kg = bfIso(85, 145, 175)
  dxf.text(bf4kg[0], bf4kg[1], '4kg', 105, 'TEXT', { color: 7, hAlign: 1, vAlign: 2 })
  // Exact 30° Oblique Dimensions matching reference BOX FILE: angled 85, angled 290, vertical 350
  isoDim(bfIso(0, 0, 0), bfIso(85, 0, 0), -cos30 * 95, -sin30 * 95, '85', 80)
  isoDim(bfIso(85, 0, 0), bfIso(85, 290, 0), cos30 * 115, -sin30 * 115, '290', 80)
  isoDim(bfIso(85, 290, 0), bfIso(85, 290, 350), 135, 0, '350', 80)
  dxf.text(bfX + 260, bfY - 460, 'BOX FILE', 175, 'TEXT', { color: 1, hAlign: 1, vAlign: 2 })
  dxf.line(bfX - 160, bfY - 580, bfX + 680, bfY - 580, 'DIMENSIONS', 1)

  // Right Panel Schedule Table + Technical Specification + Important Note + Title Block (1:1 match to reference)
  const fitCellTextH = (txt: string, maxCellW: number, maxH: number, widthFactor = 0.58): number => {
    const cleanLen = Math.max(1, txt.replace(/%%p/gi, ' ').length)
    return Math.max(36, Math.min(maxH, Math.floor(maxCellW / (cleanLen * widthFactor))))
  }

  const tableRows = cadScheduleRows(allPlanSystems).map((row, i) => {
    const ov = tov?.rowOverrides?.[i + 1]
    return { desc: ov?.description ?? row.desc, size: ov?.size ?? row.size, qty: ov?.qty ?? row.qty }
  })
  if (tov?.extraRows && tov.extraRows.length > 0) {
    for (const er of tov.extraRows) {
      if (er.description.trim() || er.size.trim() || er.qty.trim()) {
        tableRows.push({ desc: er.description.trim(), size: er.size.trim(), qty: er.qty.trim() })
      }
    }
  }

  // Mixed set counts must be multiplied per system before adding the room totals.
  const breakdown = isSharedMulti && summary.multiple ? summary.rows : []
  // Uniform equal-height grid rows matching PLAN_LAYOUT_1940.pdf / 1726 proportions
  const tblTopY = 12350 + tblDy
  const hdrNoteH = 260
  const colHdrTopY = tblTopY - hdrNoteH
  const totalGridRows = 1 + Math.max(1, tableRows.length) + breakdown.length + 2
  const uniformRowH = Math.min(242, Math.floor((colHdrTopY - (10540 + tblDy)) / totalGridRows))
  const tblBotY = colHdrTopY - totalGridRows * uniformRowH
  const yColHdrMid = colHdrTopY - uniformRowH * 0.5
  const yDataTop = colHdrTopY - uniformRowH
  const yBreakdown = yDataTop - Math.max(1, tableRows.length) * uniformRowH
  const yTotalTop = yBreakdown - breakdown.length * uniformRowH
  const yBodiesTop = yTotalTop - uniformRowH
  const col1X = rxT1 + 415
  const col2X = rxT1 + 3210
  const col3X = rxT1 + 4425
  const colMidX = rxT1 + Math.round(rW * (summary.multiple ? 0.5 : 0.314))
  const tblCenterX = rxT1 + Math.round(rW * 0.5)

  dxf.rect(rxT1, tblBotY, rW, tblTopY - tblBotY, 'TABLE', 7)
  dxf.line(rxT1, colHdrTopY, rxT2, colHdrTopY, 'TABLE', 7)
  const hdrNoteTxt = (tov?.headerNote ?? 'ALL DIMENSION ARE IN MM').trim() || 'ALL DIMENSION ARE IN MM'
  dxf.text(tblCenterX, colHdrTopY + hdrNoteH * 0.5, hdrNoteTxt, fitCellTextH(hdrNoteTxt, rW - 300, 92, 0.55), 'TEXT', { color: 7, hAlign: 1, vAlign: 2 })

  // Column dividers & horizontal equal-height row lines
  dxf.line(rxT1, yDataTop, rxT2, yDataTop, 'TABLE', 7)
  dxf.line(col1X, yBreakdown, col1X, colHdrTopY, 'TABLE', 7)
  for (const x of [col2X, col3X]) {
    dxf.line(x, yBreakdown, x, colHdrTopY, 'TABLE', 7)
    dxf.line(x, yBodiesTop, x, yTotalTop, 'TABLE', 7)
  }
  dxf.line(colMidX, tblBotY, colMidX, yBodiesTop, 'TABLE', 7)

  dxf.text(rxT1 + 207, yColHdrMid, 'SR.NO', fitCellTextH('SR.NO', 360, 86, 0.55), 'TEXT', { color: 7, hAlign: 1, vAlign: 2 })
  dxf.text((col1X + col2X) * 0.5, yColHdrMid, 'DESCRIPTION', fitCellTextH('DESCRIPTION', col2X - col1X - 160, 134, 0.55), 'TEXT', { color: 7, hAlign: 1, vAlign: 2 })
  dxf.text((col2X + col3X) * 0.5, yColHdrMid, 'SIZE (HT X W X D)%%p3%', fitCellTextH('SIZE (HT X W X D)%%p3%', col3X - col2X - 55, 86, 0.55), 'TEXT', { color: 7, hAlign: 1, vAlign: 2 })
  dxf.text((col3X + rxT2) * 0.5, yColHdrMid, 'QTY', 86, 'TEXT', { color: 7, hAlign: 1, vAlign: 2 })

  const rowBaseTextH = uniformRowH < 170 ? 68 : uniformRowH < 215 ? 78 : 92
  tableRows.forEach((row, rIdx) => {
    const rTop = yDataTop - rIdx * uniformRowH
    const rBot = rTop - uniformRowH
    const rMid = (rTop + rBot) * 0.5
    dxf.line(rxT1, rBot, rxT2, rBot, 'TABLE', 7)
    dxf.text(rxT1 + 207, rMid, String(rIdx + 1), rowBaseTextH, 'TEXT', { color: 7, hAlign: 1, vAlign: 2 })
    dxf.text(col1X + 55, rMid, row.desc, fitCellTextH(row.desc, col2X - col1X - 90, rowBaseTextH, 0.55), 'TEXT', { color: 7, vAlign: 2 })
    dxf.text((col2X + col3X) * 0.5, rMid, row.size, fitCellTextH(row.size, col3X - col2X - 60, rowBaseTextH, 0.55), 'TEXT', { color: 7, hAlign: 1, vAlign: 2 })
    dxf.text((col3X + rxT2) * 0.5, rMid, row.qty, fitCellTextH(row.qty, rxT2 - col3X - 45, rowBaseTextH, 0.55), 'TEXT', { color: 7, hAlign: 1, vAlign: 2 })
  })

  breakdown.forEach((row, i) => {
    const y = yBreakdown - (i + 0.5) * uniformRowH
    const terms = (['bodies', 'shelves', 'files'] as const).map(k =>
      `${row[k]} x ${row.sets} = ${row[k] * row.sets} ${k.toUpperCase()}`)
    const text = `${row.name} (${row.sets} ${row.sets === 1 ? 'SET' : 'SETS'})   ${terms.join('   /   ')}`
    dxf.text(tblCenterX, y, text, fitCellTextH(text, rW - 160, rowBaseTextH, 0.62), 'TEXT', { color: 7, hAlign: 1, vAlign: 2 })
    dxf.line(rxT1, y - uniformRowH / 2, rxT2, y - uniformRowH / 2, 'TABLE', 7)
  })
  const sumUnits = summary.units
  const yTotalMid = yTotalTop - uniformRowH * 0.5
  const yBodiesMid = yBodiesTop - uniformRowH * 0.5
  const footerLeftTxt = tov?.footerLeft?.trim() || summary.filesText
  dxf.line(rxT1, yBodiesTop, rxT2, yBodiesTop, 'TABLE', 7)
  dxf.text(rxT1 + 95, yTotalMid, footerLeftTxt, fitCellTextH(footerLeftTxt, col2X - rxT1 - 120, 90, 0.54), 'TEXT', { color: 1, vAlign: 2 })
  dxf.text((col2X + col3X) * 0.5, yTotalMid, 'TOTAL', 88, 'TEXT', { color: 1, hAlign: 1, vAlign: 2 })
  dxf.text((col3X + rxT2) * 0.5, yTotalMid, `${sumUnits} NOS`, fitCellTextH(`${sumUnits} NOS`, rxT2 - col3X - 40, 86, 0.54), 'TEXT', { color: 1, hAlign: 1, vAlign: 2 })

  const bodiesTxt = tov?.bodiesText?.trim() || summary.bodiesText
  const shelvesTxt = tov?.shelvesText?.trim() || summary.shelvesText
  dxf.text((rxT1 + colMidX) * 0.5, yBodiesMid, bodiesTxt, fitCellTextH(bodiesTxt, colMidX - rxT1 - 100, 88, 0.55), 'TEXT', { color: 1, hAlign: 1, vAlign: 2 })
  dxf.text((colMidX + rxT2) * 0.5, yBodiesMid, shelvesTxt, fitCellTextH(shelvesTxt, rxT2 - colMidX - 140, 88, 0.55), 'TEXT', { color: 1, hAlign: 1, vAlign: 2 })

  const specBoxBot = 6020 + tblDy
  const specBoxTop = Math.min(10460 + tblDy, tblBotY - 160)
  dxf.rect(rxT1, specBoxBot, rW, specBoxTop - specBoxBot, 'TABLE', 7)
  dxf.text(tblCenterX, specBoxTop - 150, 'TECHNICAL SPECIFICATION', 92, 'TEXT', { color: 7, hAlign: 1, vAlign: 2 })
  const specLines = tov?.techSpecsText?.trim()
    ? tov.techSpecsText.split(/\r?\n/)
    : getDefaultTechSpecLines(cfg)
  const specAvailH = Math.max(1200, specBoxTop - specBoxBot - 440)
  const specLinePitch = specLines.length > 0 ? Math.min(176, Math.floor(specAvailH / specLines.length)) : 176
  const maxSpecFont = specLinePitch < 140 ? 74 : 92
  const longestSpec = specLines.reduce((m, s) => Math.max(m, s.replace(/%%p/gi, ' ').length), 1)
  const specFontH = Math.max(50, Math.min(maxSpecFont, Math.floor((rW - 220) / (longestSpec * 0.53))))
  specLines.forEach((t, i) => {
    const yy = specBoxTop - 340 - i * specLinePitch
    if (!t.trim() || yy < specBoxBot + 100) return
    const isHeading = t.includes(':-')
    dxf.text(rxT1 + 135, yy, t, specFontH, 'TEXT', { color: isHeading ? 1 : 7, vAlign: 2 })
  })

  dxf.rect(rxT1, 3920 + tblDy, rW, 1960, 'TABLE', 7)
  dxf.text(rxT1 + 135, 5675 + tblDy, 'FLOORING FOR IMPORTANT NOTE', 92, 'TEXT', { color: 1, vAlign: 2 })
  const isCustomImpNotes = Boolean(tov?.importantNotesText?.trim())
  const impLines = isCustomImpNotes
    ? tov!.importantNotesText!.split(/\r?\n/).filter((l) => l.trim())
    : [
        'WE REQUIRED MINIMUM 4" (100 MM) CLEARANCE IN HEIGHT ABOVE OUR',
        'MENTION HEIGHT OF COMPACTOR SYSTEM',
        'LOAD BEARING CAPACITY BY THE CUSTOMER, NOT OUR RESPONSIBILITY',
        'FOR A MINIMUM GRID SIZE OF 1000 X 1000, THE DIFFERENCE IN FLOOR',
        'LEVEL BETWEEN ANY TWO SURVEY POINT SHOULD BE LESS THAN 4 MM',
        'THE MAX VARIATION BETWEEN ANY TWO SURVEY POINT SHOULD NOT',
        'EXCEED 10 MM',
      ]
  const impPitch = impLines.length > 7 ? Math.max(145, Math.floor(1140 / impLines.length)) : 172
  const longestImp = impLines.reduce((m, s) => Math.max(m, s.trim().length), 1)
  const impFontH = Math.max(50, Math.min(92, Math.floor((rW - 210) / (longestImp * 0.53))))
  if (!isCustomImpNotes && impLines.length === 7) {
    const groupedImpYs = [5430 + tblDy, 5265 + tblDy, 5015 + tblDy, 4765 + tblDy, 4600 + tblDy, 4350 + tblDy, 4185 + tblDy]
    impLines.forEach((line, lIdx) => {
      dxf.text(rxT1 + 135, groupedImpYs[lIdx], line.trim(), impFontH, 'TEXT', { color: 7, vAlign: 2 })
    })
  } else {
    impLines.forEach((line, lIdx) => {
      const yy = 5430 + tblDy - lIdx * impPitch
      if (yy >= 4120 + tblDy) dxf.text(rxT1 + 135, yy, line.trim(), impFontH, 'TEXT', { color: 7, vAlign: 2 })
    })
  }
  const mergedExtraNotes = (sharedCtx?.extraNotes ?? cfg.extraNotes ?? []).filter((n) => n && n.trim()).slice(0, 2)
  mergedExtraNotes.forEach((nText, nIdx) => {
    dxf.text(rxT1 + 135, 4100 + tblDy - nIdx * 120, nText.trim().slice(0, 72), 54, 'TEXT', { color: 5, vAlign: 2 })
  })
  if (!cfg.hasRoom || cfg.clashes.length > 0) {
    const statusTxt = !cfg.hasRoom ? 'OPEN FLOOR (NO ROOM) - SYSTEM FOOTPRINT ONLY' : cfg.clashes[0]
    dxf.text(
      rxT1 + 135,
      (mergedExtraNotes.length > 0 ? 3975 : 4005) + tblDy,
      statusTxt,
      fitCellTextH(statusTxt, rW - 260, 56),
      'TEXT',
      { color: !cfg.hasRoom ? 3 : 1, vAlign: 2 },
    )
  }

  const clientTxt = cfg.clientName ? `CLIENT:${cfg.clientName}` : 'CLIENT:'
  const clientH = fitCellTextH(clientTxt, rW - 140, 208, 0.54)
  const projectLine = tov?.projectText?.trim() || `PROJECT: ${systemTitle}`
  const drawingLine = `DRAWING: ${drawingTitle}`
  dxf.rect(rxT1, 2810 + tblDy, rW, 1000, 'TITLE_BLOCK', 7)
  dxf.text(tblCenterX, (drawingTitle ? 3555 : 3480) + tblDy, clientTxt, Math.min(188, clientH), 'TITLE_BLOCK', { color: 5, hAlign: 1, vAlign: 2 })
  if (drawingTitle) {
    dxf.text(tblCenterX, 3255 + tblDy, drawingLine, fitCellTextH(drawingLine, rW - 200, 136, 0.65), 'TITLE_BLOCK', { color: 1, hAlign: 1, vAlign: 2 })
  }
  dxf.text(tblCenterX, (drawingTitle ? 2985 : 3020) + tblDy, projectLine, fitCellTextH(projectLine, rW - 200, 128, 0.65), 'TITLE_BLOCK', { color: 5, hAlign: 1, vAlign: 2 })

  // MYRIAD Company Brand Box + Real Emblem Bounds (MYRIAD_LOGO_VEC for DXF; Canvas/PDF replace with exact PNG MYRIAD_EMBLEM_DATA_URL)
  const companyTitle = tov?.companyName?.trim() || 'MYRIAD STORAGE SYSTEM LLP'
  dxf.rect(rxT1, 1645 + tblDy, rW, 1100, 'TITLE_BLOCK', 7)
  dxf.text(tblCenterX, 2515 + tblDy, companyTitle, fitCellTextH(companyTitle, rW - 140, 205, 0.56), 'TITLE_BLOCK', { color: 1, hAlign: 1, vAlign: 2 })
  const logoCx = rxT1 + 1160
  const logoCy = 2005 + tblDy
  // Vector fallback entities inside MYRIAD_LOGO_VEC box (x=logoCx-225..logoCx+225, y=logoCy-240..logoCy+240)
  const gCy = logoCy + 105
  const gR = 112
  dxf.circle(logoCx, gCy, gR, 'MYRIAD_LOGO_VEC', 23)
  dxf.line(logoCx - gR, gCy, logoCx + gR, gCy, 'MYRIAD_LOGO_VEC', 23)
  dxf.line(logoCx - gR * 0.86, gCy + gR * 0.5, logoCx + gR * 0.86, gCy + gR * 0.5, 'MYRIAD_LOGO_VEC', 23)
  dxf.line(logoCx, gCy - gR * 0.55, logoCx, gCy + gR, 'MYRIAD_LOGO_VEC', 23)
  dxf.arc(logoCx + gR * 0.52, gCy, gR * 0.92, 128, 222, 'MYRIAD_LOGO_VEC', 23)
  dxf.arc(logoCx - gR * 0.52, gCy, gR * 0.92, -42, 52, 'MYRIAD_LOGO_VEC', 23)
  dxf.solidTriangle(logoCx - 210, logoCy - 145, logoCx - 210, logoCy + 85, logoCx - 135, logoCy + 128, 'MYRIAD_LOGO_VEC', 30)
  dxf.solidTriangle(logoCx - 210, logoCy - 145, logoCx - 135, logoCy + 128, logoCx - 135, logoCy - 205, 'MYRIAD_LOGO_VEC', 30)
  dxf.solidTriangle(logoCx - 210, logoCy + 85, logoCx - 110, logoCy + 138, logoCx, logoCy + 30, 'MYRIAD_LOGO_VEC', 23)
  dxf.solidTriangle(logoCx - 210, logoCy + 85, logoCx, logoCy + 30, logoCx, logoCy - 60, 'MYRIAD_LOGO_VEC', 30)
  dxf.solidTriangle(logoCx, logoCy - 110, logoCx, logoCy + 30, logoCx + 135, logoCy + 128, 'MYRIAD_LOGO_VEC', 9)
  dxf.solidTriangle(logoCx + 135, logoCy + 128, logoCx + 210, logoCy + 85, logoCx + 210, logoCy - 145, 'MYRIAD_LOGO_VEC', 9)
  dxf.solidTriangle(logoCx + 135, logoCy + 128, logoCx + 210, logoCy - 145, logoCx + 135, logoCy - 205, 'MYRIAD_LOGO_VEC', 9)

  const addrLines = tov?.companyAddress?.trim()
    ? tov.companyAddress.split(/\r?\n/).filter((l) => l.trim()).slice(0, 4)
    : ['Gala No. 5, Vakan Compound,', 'Near Dynamic Co., Vakan Pada Road,', 'Vasai Phata, Vasai (E),', 'Dist. Palghar- 401208']
  addrLines.forEach((aLine, aIdx) => {
    const t = aLine.trim()
    dxf.text(rxT1 + 1600, 2245 + tblDy - aIdx * 138, t, fitCellTextH(t, rW - 1740, 88, 0.55), 'TITLE_BLOCK', { color: 5, vAlign: 2 })
  })

  const dateStr = `DATE: ${cfg.date}`
  dxf.rect(rxT1, 1200 + tblDy, rW, 380, 'TITLE_BLOCK', 7)
  dxf.text(tblCenterX, 1390 + tblDy, dateStr, fitCellTextH(dateStr, rW - 220, 172, 0.55), 'TITLE_BLOCK', { color: 5, hAlign: 1, vAlign: 2 })

  const dwgNoStr = `DRAWING NO:${cfg.drawingNo}`
  dxf.rect(rxT1, 755 + tblDy, rW, 380, 'TITLE_BLOCK', 7)
  dxf.text(tblCenterX, 945 + tblDy, dwgNoStr, fitCellTextH(dwgNoStr, rW - 140, 168, 0.55), 'TITLE_BLOCK', { color: 5, hAlign: 1, vAlign: 2 })

  // Custom Mini-AutoCAD Sketch Entities (sheet DXF millimeter coordinates)
  const sketches = sharedCtx?.sketchEntities ?? cfg.sketchEntities ?? []
  for (const sk of sketches) {
    const col = sk.color || 7
    if (sk.kind === 'line') {
      dxf.line(sk.x1, sk.y1, sk.x2, sk.y2, 'SKETCH', col, sk.dashed ? 'DASHED' : undefined)
    } else if (sk.kind === 'rect') {
      const rxMin = Math.min(sk.x1, sk.x2)
      const rxMax = Math.max(sk.x1, sk.x2)
      const ryMin = Math.min(sk.y1, sk.y2)
      const ryMax = Math.max(sk.y1, sk.y2)
      const lt = sk.dashed ? 'DASHED' : undefined
      dxf.line(rxMin, ryMin, rxMax, ryMin, 'SKETCH', col, lt)
      dxf.line(rxMax, ryMin, rxMax, ryMax, 'SKETCH', col, lt)
      dxf.line(rxMax, ryMax, rxMin, ryMax, 'SKETCH', col, lt)
      dxf.line(rxMin, ryMax, rxMin, ryMin, 'SKETCH', col, lt)
    } else if (sk.kind === 'circle') {
      dxf.circle(sk.cx, sk.cy, Math.max(10, sk.r), 'SKETCH', col)
    } else if (sk.kind === 'text') {
      if (sk.text.trim()) {
        dxf.text(sk.x, sk.y, sk.text.trim(), Math.max(40, sk.height || 105), 'TEXT', { color: col, vAlign: 2 })
      }
    } else if (sk.kind === 'dim') {
      const dx = Math.abs(sk.x2 - sk.x1)
      const dy = Math.abs(sk.y2 - sk.y1)
      const off = sk.offsetMm ?? 260
      if (dx >= dy) {
        const yOrig = Math.round((sk.y1 + sk.y2) * 0.5)
        dxf.dimH(sk.x1, sk.x2, yOrig, yOrig + off, String(Math.round(dx)), 'DIMENSIONS', 95, col)
      } else {
        const xOrig = Math.round((sk.x1 + sk.x2) * 0.5)
        dxf.dimV(xOrig, xOrig + off, sk.y1, sk.y2, String(Math.round(dy)), 'DIMENSIONS', 95, col)
      }
    }
  }

  return dxf.build(layers)
}

/**
 * Generates a single unified DXF drawing displaying ALL systems placed together inside ONE shared
 * master room plan (e.g. System A beside Pillar + System B in another zone), with per-system
 * (A)/(B)/(C) badges, combined Schedule Table totals, and active system's Elevation & Isometric.
 */
export function buildSharedRoomCompactorDxfString(
  results: CompactorCadResult[],
  opts?: { activeIdx?: number; sketchEntities?: CadSketchEntity[]; extraNotes?: string[]; viewOffsets?: CadViewOffsets; tableOverrides?: CadTableOverrides },
): string {
  const valid = (results || []).filter(Boolean)
  if (valid.length === 0) return ''
  const placed = valid.filter((r) => !r.zoneUnplaced && r.positionedUnits.length > 0)
  if (placed.length === 0) return buildCompactorDxfString(valid[0], { sketchEntities: opts?.sketchEntities, extraNotes: opts?.extraNotes, viewOffsets: opts?.viewOffsets, tableOverrides: opts?.tableOverrides })
  const rawIdx = Math.min(valid.length - 1, Math.max(0, opts?.activeIdx ?? 0))
  const pickedCfg = (!valid[rawIdx]?.zoneUnplaced && valid[rawIdx]?.positionedUnits.length ? valid[rawIdx] : placed[0])
  const sharedPoly = pickedCfg.roomPolygon ?? valid.find((r) => r.roomPolygon && r.roomPolygon.length >= 3)?.roomPolygon
  const activeCfg = sharedPoly && !pickedCfg.roomPolygon ? { ...pickedCfg, roomPolygon: sharedPoly } : pickedCfg
  return buildCompactorDxfString(activeCfg, {
    extraSystems: valid,
    activeIdx: rawIdx,
    sketchEntities: opts?.sketchEntities ?? activeCfg.sketchEntities,
    extraNotes: opts?.extraNotes ?? activeCfg.extraNotes,
    viewOffsets: opts?.viewOffsets ?? activeCfg.viewOffsets,
    tableOverrides: opts?.tableOverrides ?? activeCfg.tableOverrides,
  })
}

/**
 * Combines multiple system CAD drawings side-by-side into ONE single valid AC1009 .DXF file
 * so engineers can open all systems together in a single AutoCAD / LibreCAD workspace.
 */
export function buildMultiSystemCompactorDxfString(results: CompactorCadResult[]): string {
  const valid = (results || []).filter(Boolean)
  if (valid.length === 0) return ''
  if (valid.length === 1) return buildCompactorDxfString(valid[0])

  const dxf = new DxfBuilder()
  const layers = [
    { name: '0', color: 7 },
    { name: 'BORDER', color: 7 },
    { name: 'WALLS', color: 3 },
    { name: 'DOORS', color: 3 },
    { name: 'TRACKS', color: 7 },
    { name: 'COMPACTOR_UNITS', color: 5 },
    { name: 'AISLE', color: 6 },
    { name: 'DIMENSIONS', color: 1 },
    { name: 'ELEVATION', color: 5 },
    { name: 'ISOMETRIC', color: 5 },
    { name: 'TABLE', color: 7 },
    { name: 'TEXT', color: 7 },
    { name: 'TITLE_BLOCK', color: 7 },
  ]

  let offsetX = 0
  valid.forEach((res) => {
    const dx = offsetX
    const single = buildCompactorDxfString(res)
    const parsed = parseDxfEntities(single)
    let sheetMaxX = 19000
    for (const e of parsed.entities) {
      if (e.x1 !== undefined && e.x1 > sheetMaxX) sheetMaxX = e.x1
      if (e.x2 !== undefined && e.x2 > sheetMaxX) sheetMaxX = e.x2
      if (e.pts) {
        for (const [px] of e.pts) {
          if (px > sheetMaxX) sheetMaxX = px
        }
      }
      if (e.type === 'LINE' && e.x1 !== undefined && e.y1 !== undefined && e.x2 !== undefined && e.y2 !== undefined) {
        dxf.line(e.x1 + dx, e.y1, e.x2 + dx, e.y2, e.layer, e.color, e.ltype)
      } else if (e.type === 'POLYLINE' && e.pts.length >= 2) {
        dxf.polyline(
          e.pts.map(([px, py]) => [px + dx, py]),
          e.layer,
          Boolean(e.closed),
          e.color,
        )
      } else if (e.type === 'CIRCLE' && e.x1 !== undefined && e.y1 !== undefined && e.h !== undefined) {
        dxf.circle(e.x1 + dx, e.y1, e.h, e.layer, e.color)
      } else if (
        e.type === 'ARC' &&
        e.x1 !== undefined &&
        e.y1 !== undefined &&
        e.h !== undefined &&
        e.a1 !== undefined &&
        e.a2 !== undefined
      ) {
        dxf.arc(e.x1 + dx, e.y1, e.h, e.a1, e.a2, e.layer, e.color)
      } else if (
        e.type === 'SOLID' &&
        e.x1 !== undefined &&
        e.y1 !== undefined &&
        e.x2 !== undefined &&
        e.y2 !== undefined &&
        e.x3 !== undefined &&
        e.y3 !== undefined
      ) {
        dxf.solidTriangle(e.x1 + dx, e.y1, e.x2 + dx, e.y2, e.x3 + dx, e.y3, e.layer, e.color)
      } else if (e.type === 'TEXT' && e.str && e.h !== undefined) {
        const rx = (e.hAlign ? (e.x2 ?? e.x1 ?? 0) : (e.x1 ?? 0)) + dx
        const ry = e.hAlign ? (e.y2 ?? e.y1 ?? 0) : (e.y1 ?? 0)
        dxf.text(rx, ry, e.str, e.h, e.layer, {
          color: e.color,
          rotation: e.a1 || 0,
          hAlign: e.hAlign || 0,
          vAlign: 2,
        })
      }
    }
    offsetX += Math.max(20000, sheetMaxX + 2000)
  })

  return dxf.build(layers)
}

export function parseDxfEntities(txt: string): ParsedDxf {
  const raw = txt.replace(/\r\n/g, '\n').split('\n')
  const entities: DxfEntity[] = []
  const layerSet = new Set<string>()
  let inIsometric = false
  let i = 0
  while (i + 1 < raw.length && !(raw[i].trim() === '2' && raw[i + 1].trim() === 'ENTITIES')) i += 2
  if (i + 1 < raw.length) i += 2

  while (i + 1 < raw.length) {
    const c = Number(raw[i].trim())
    const v = raw[i + 1].trim()
    i += 2
    if (c === 0 && (v === 'ENDSEC' || v === 'EOF')) break
    if (c === 0 && (v === 'LINE' || v === 'CIRCLE' || v === 'ARC' || v === 'SOLID' || v === 'TEXT' || v === 'POLYLINE')) {
      const ent: DxfEntity = { type: v, layer: '0', color: 7, pts: [] }
      if (v === 'POLYLINE') {
        while (i + 1 < raw.length && Number(raw[i].trim()) !== 0) {
          const pc = Number(raw[i].trim())
          const pv = raw[i + 1].trim()
          i += 2
          if (pc === 8) ent.layer = pv
          if (pc === 62) ent.color = Number(pv)
          if (pc === 70) ent.closed = (Number(pv) & 1) === 1
        }
        while (i + 1 < raw.length) {
          const vc = Number(raw[i].trim())
          const vv = raw[i + 1].trim()
          if (vc === 0 && vv === 'SEQEND') {
            i += 2
            while (i + 1 < raw.length && Number(raw[i].trim()) !== 0) i += 2
            break
          }
          if (vc === 0 && vv === 'VERTEX') {
            i += 2
            let vx = 0
            let vy = 0
            while (i + 1 < raw.length && Number(raw[i].trim()) !== 0) {
              const wc = Number(raw[i].trim())
              const wv = raw[i + 1].trim()
              i += 2
              if (wc === 10) vx = Number(wv)
              if (wc === 20) vy = Number(wv)
            }
            ent.pts.push([vx, vy])
          } else {
            i += 2
          }
        }
      } else {
        while (i + 1 < raw.length && Number(raw[i].trim()) !== 0) {
          const ec = Number(raw[i].trim())
          const ev = raw[i + 1].trim()
          i += 2
          if (ec === 8) ent.layer = ev
          else if (ec === 6) ent.ltype = ev === 'ISO_HIDDEN' ? 'DASHED' : ev
          else if (ec === 62) ent.color = Number(ev)
          else if (ec === 10) ent.x1 = Number(ev)
          else if (ec === 20) ent.y1 = Number(ev)
          else if (ec === 11) ent.x2 = Number(ev)
          else if (ec === 21) ent.y2 = Number(ev)
          else if (ec === 12) ent.x3 = Number(ev)
          else if (ec === 22) ent.y3 = Number(ev)
          else if (ec === 40) ent.h = Number(ev)
          else if (ec === 50) ent.a1 = Number(ev)
          else if (ec === 51) ent.a2 = Number(ev)
          else if (ec === 1) ent.str = ev
          else if (ec === 72) ent.hAlign = Number(ev)
        }
      }
      layerSet.add(ent.layer)
      // The isometric block spans several independently toggleable DXF layers.
      if (ent.layer === 'ISOMETRIC') inIsometric = true
      if (ent.str === 'FRONT ISOMETRIC VIEW') inIsometric = false
      if (inIsometric) ent.isometric = true
      entities.push(ent)
    }
  }
  return { entities, layers: Array.from(layerSet) }
}

export interface QtnCadSpecs {
  clientName: string
  dwgNo: string
  roomH: number
  systemHeightMm: number
  compartments: number | 'auto'
  totalWidthMm: number
  bayWidths: number[]
  bestBayScenarios: BayScenarioOption[]
  dfmuDepth: number
  sffuDepth: number
  sfmuDepth: number
  dfmuQty: number
  sffuQty: number
  sfmuQty: number
  dfmudQty: number
  totalFaces: number
  includeStartSffu: boolean
  endUnitPref: Exclude<EndUnitPref, 'auto'>
  trackCount: number
  isManualSystem: boolean
  hasExplicitBays: boolean
  hasExplicitHeight: boolean
  hasExplicitCompartments: boolean
  hasExplicitDfmuDepth: boolean
  hasExplicitSffuDepth: boolean
  hasExplicitSfmuDepth: boolean
  hasExplicitDfmuQty: boolean
  hasExplicitTracks: boolean
  systemName: string
  availableSystems: Array<{ index: number; name: string }>
}

/**
 * Accurately extracts dimensions, bay count, per-bay width, compartment count,
 * depths, faces, and tracks from single-system or multi-system Myriad quotations.
 */
export function extractQtnSpecsForCad(
  proj: Partial<Project>,
  wb?: Workbook | null,
  systemIndex = 0,
  fallbackClientName = '',
): QtnCadSpecs {
  const sum = proj?.summary || {}
  const systems: any[] = Array.isArray(sum.systems) ? sum.systems : []
  const safeIdx = systems.length > 0 ? Math.min(Math.max(0, systemIndex), systems.length - 1) : 0
  const sys = systems[safeIdx] || {}

  const rootInputs = (proj?.inputs || {}) as Overrides
  const ov: Overrides =
    safeIdx === 0
      ? { ...rootInputs, ...(sys?.overrides || {}) }
      : { ...(sys?.overrides || {}) }

  // Build isolated template defaults strictly for THIS quotation's template snapshot
  // (never read wb.num() because shared baseWb.overrides may still hold another open project's values!).
  const tplDefs: Record<string, number | null> = {
    ...(wb ? wb.getTemplateDefaults() : {}),
    ...(proj?.template_snapshot?.definition ? extractTemplateDefaults(proj.template_snapshot.definition) : {}),
  }

  const hasOvNum = (key: string): boolean => {
    const raw: unknown = ov[key]
    return raw !== undefined && raw !== null && raw !== '' && Number.isFinite(Number(raw))
  }

  const numFromOvOrWb = (key: string, fallback = 0): number => {
    const raw: unknown = ov[key]
    if (raw !== undefined && raw !== null && raw !== '' && Number.isFinite(Number(raw))) {
      return Number(raw)
    }
    const tplVal = tplDefs[key]
    if (tplVal !== undefined && tplVal !== null && Number.isFinite(Number(tplVal))) {
      return Number(tplVal)
    }
    if (wb) {
      const [sheet, addr] = key.split('!')
      try {
        const { row, col } = parseAddr(addr)
        const rawCell = wb.raw(sheet, row, col)
        if (typeof rawCell === 'number' && Number.isFinite(rawCell)) return rawCell
      } catch {
        /* ignore invalid cell ref */
      }
    }
    return fallback
  }

  const isManualSystem = Boolean(
    sys?.is_manual ||
      Number(sys?.bay) === 0 ||
      (systems.length === 0 && (sum?.is_manual || Number(sum?.bay) === 0)),
  )

  const calc = calculateSystemBodies(sys && Object.keys(sys).length > 0 ? sys : sum, ov, null, false)
  const rawA3 = numFromOvOrWb('Total cal!A3', 0)
  const explicitA3Bay = rawA3 >= 2 ? Math.max(1, Math.round(rawA3 / 2)) : 0
  const explicitPropBay = Number(
    sys?.bay ?? sys?.bay_count ?? sys?.breakdown?.bay_count ?? ov?.bayInput ?? ov?.bay ?? ov?.bay_count ?? sys?.bayInput,
  )
  const cleanPropBay = Number.isFinite(explicitPropBay) && explicitPropBay > 0 && explicitPropBay <= 20 ? Math.round(explicitPropBay) : 0
  const explicitModelBay = (() => {
    if (!Array.isArray(sys?.items)) return 0
    for (const it of sys.items) {
      const c = String(it?.model_code || it?.model_name || '').toUpperCase()
      const rpu = Number(it?.rows_per_unit || 0)
      if (rpu > 0) {
        if (c.includes('DFMU') || c.includes('DFFU')) return Math.max(1, Math.round(rpu / 2))
        if (c.includes('SFMU') || c.includes('SFFU')) return Math.max(1, Math.round(rpu))
      }
    }
    return 0
  })()
  // Note: avoid detectSystemBayCount()'s 915mm-only D3 heuristic when Total cal!A3/bay isn't explicitly set,
  // otherwise 3510mm (3x1170) is misclassified as 4 bays -> [878, 878, 878, 878].
  const explicitBay = explicitA3Bay || cleanPropBay || explicitModelBay

  const rawD3 = numFromOvOrWb('Total cal!D3', (explicitBay || 3) * 915)
  const bestBayScenarios = findBestBayScenarios(rawD3, [1170, 915, 750], explicitBay || undefined)
  let bayWidths: number[]
  const exactScenario =
    bestBayScenarios.find((s) => s.diffMm === 0 && (!explicitBay || s.bayCount === explicitBay)) ||
    bestBayScenarios.find((s) => s.diffMm === 0)
  if (rawD3 > 1500 && exactScenario?.bayWidths?.length) {
    // Prefer exact [1170, 915, 750] bay breakdown (e.g. 2835 -> 1170+915+750, 3510 -> 1170x3, 2745 -> 915x3)
    bayWidths = exactScenario.bayWidths
  } else if (explicitBay > 1 && rawD3 >= explicitBay * 480 && rawD3 / explicitBay <= 1500) {
    const perBay = Math.max(500, Math.round(rawD3 / explicitBay))
    bayWidths = Array.from({ length: explicitBay }, () => perBay)
  } else if (rawD3 > 1500) {
    if (bestBayScenarios[0]?.bayWidths?.length) {
      bayWidths = bestBayScenarios[0].bayWidths
    } else {
      const fallbackCount = explicitBay > 1 ? explicitBay : (detectSystemBayCount(sys, ov) || 3)
      const perBay = Math.min(1500, Math.max(500, Math.round(rawD3 / fallbackCount)))
      bayWidths = Array.from({ length: fallbackCount }, () => perBay)
    }
  } else {
    const fallbackCount = explicitBay || detectSystemBayCount(sys, ov) || 3
    const perBayWidth = Math.max(500, Math.round(rawD3 || 915))
    bayWidths = Array.from({ length: Math.max(1, fallbackCount) }, () => perBayWidth)
  }

  const rawB3 = numFromOvOrWb('Total cal!B3', 0)
  const compartments: number | 'auto' = rawB3 >= 2 && rawB3 <= 12 ? Math.round(rawB3) : 'auto'

  const qtnSet = Array.isArray(sum?.quotation_sets) ? sum.quotation_sets[safeIdx] : undefined
  const parseFirstItemDim = (idx: 0 | 1 | 2): number => {
    const itemLists = [sys?.items, qtnSet?.items]
    for (const list of itemLists) {
      if (!Array.isArray(list)) continue
      for (const it of list) {
        const dim = String(it?.dimensions || '')
        const m = dim.match(/(\d{3,4})\s*(?:mm)?\s*\([Hh]\)?[^0-9]+(\d{3,4})\s*(?:mm)?\s*\([Ww]\)?[^0-9]+(\d{3,4})/) ||
                  dim.match(/(\d{3,4})\s*[xX×]\s*(\d{3,4})\s*[xX×]\s*(\d{3,4})/)
        if (m && m[idx + 1]) {
          const val = Number(m[idx + 1])
          if (Number.isFinite(val) && val > 0) return val
        }
      }
    }
    return 0
  }
  const itemDimH = parseFirstItemDim(0)
  const itemDimDfmuD = (() => {
    const itemLists = [sys?.items, qtnSet?.items]
    for (const list of itemLists) {
      if (!Array.isArray(list)) continue
      for (const it of list) {
        const code = String(it?.model_code || it?.model_name || '').toUpperCase()
        if (!code.includes('DFMU') || code.includes('SFMU') || code.includes('SFFU')) continue
        const m = String(it?.dimensions || '').match(/(\d{3,4})\s*[xX×]\s*(\d{3,4})\s*[xX×]\s*(\d{3,4})/) ||
                  String(it?.dimensions || '').match(/(\d{3,4})\s*(?:mm)?\s*\([Dd]\)/)
        const val = m ? Number(m[3] ?? m[1]) : 0
        if (Number.isFinite(val) && val >= 300) return val
      }
    }
    return 0
  })()

  const rawC3 = hasOvNum('Total cal!C3')
    ? numFromOvOrWb('Total cal!C3', 2200)
    : (Number(sys?.height_mm) >= 600
        ? Number(sys.height_mm)
        : (itemDimH >= 600 ? itemDimH : numFromOvOrWb('Total cal!C3', 2200)))
  const systemHeightMm = rawC3 >= 600 ? Math.round(rawC3) : 2200
  const roomH = systemHeightMm + 40

  const rawDfmuD = hasOvNum('Total cal!E3')
    ? numFromOvOrWb('Total cal!E3', 610)
    : (itemDimDfmuD >= 300 ? itemDimDfmuD : numFromOvOrWb('Total cal!E3', 610))
  const dfmuDepth = rawDfmuD > 0 ? Math.round(rawDfmuD) : 610
  const rawSfmuD = numFromOvOrWb('Total cal!E7', 475)
  const sfmuDepth = rawSfmuD > 0 ? Math.round(rawSfmuD) : 475
  const rawSffuD = numFromOvOrWb('Total cal!E11', 330)
  const sffuDepth = rawSffuD > 0 ? Math.round(rawSffuD) : 330

  const qtyOf = (code: string, fallbackCell: string) => {
    const m = calc.models.find((x) => x.code === code)
    if (m && m.qty >= 0) return m.qty
    return Math.max(0, numFromOvOrWb(fallbackCell, 0))
  }
  const dfmuQty = qtyOf('DFMU', 'Total cal!G4')
  const sfmuQty = qtyOf('SFMU', 'Total cal!G8')
  const sffuQty = qtyOf('SFFU', 'Total cal!G12')
  const dffuQty = qtyOf('DFFU', 'Total cal!G16')
  const dfmudQty = qtyOf('DFMU-D', 'Total cal!G20')

  const totalFaces = sffuQty * 1 + sfmuQty * 1 + dfmuQty * 2 + dffuQty * 2 + dfmudQty * 2
  const hasAnyUnits = sffuQty > 0 || dfmuQty > 0 || sfmuQty > 0 || dfmudQty > 0
  const includeStartSffu = sffuQty >= 1 || !hasAnyUnits
  const endUnitPref: Exclude<EndUnitPref, 'auto'> =
    dfmudQty > 0
      ? 'dfmu_door'
      : sfmuQty > 0
        ? 'sfmu'
        : sffuQty >= 2
          ? 'dual_sffu'
          : hasAnyUnits
            ? 'none'
            : 'dfmu_door'

  const rawTrack = numFromOvOrWb('Total cal!I3', 2)
  const trackCount = Math.max(2, Math.min(8, Math.round(rawTrack || 2)))

  const cName = String(
    sum.client_info?.buyer_name ||
      sum.client_info?.name ||
      sum.client_info?.company_name ||
      sum.client_info?.client_name ||
      sum.client_name ||
      sum.buyer_name ||
      (proj.inputs as any)?.buyer_name ||
      (proj.inputs as any)?.client_name ||
      fallbackClientName ||
      '',
  ).trim()
  const qNo = String(sum.client_info?.qtn_no || proj.name || '').trim()
  const ordNo = String(sum.order_details?.order_no || '').trim()
  const sysLabel = systems.length > 1 ? String(sys?.name || `System ${String.fromCharCode(65 + safeIdx)}`) : ''

  return {
    clientName: cName,
    dwgNo: ordNo && qNo ? `${ordNo} / ${qNo}` : ordNo || qNo || '',
    roomH,
    systemHeightMm,
    compartments,
    totalWidthMm: Math.round(rawD3),
    bayWidths,
    bestBayScenarios,
    dfmuDepth,
    sffuDepth,
    sfmuDepth,
    dfmuQty,
    sffuQty,
    sfmuQty,
    dfmudQty,
    totalFaces,
    includeStartSffu,
    endUnitPref,
    trackCount,
    isManualSystem,
    hasExplicitBays: !isManualSystem || explicitBay > 0 || hasOvNum('Total cal!A3') || hasOvNum('Total cal!D3'),
    hasExplicitHeight: !isManualSystem || hasOvNum('Total cal!C3') || Number(sys?.height_mm) > 0,
    hasExplicitCompartments: !isManualSystem || hasOvNum('Total cal!B3'),
    hasExplicitDfmuDepth: !isManualSystem || hasOvNum('Total cal!E3'),
    hasExplicitSffuDepth: !isManualSystem || hasOvNum('Total cal!E11'),
    hasExplicitSfmuDepth: !isManualSystem || hasOvNum('Total cal!E7'),
    hasExplicitDfmuQty: !isManualSystem || hasOvNum('Total cal!G4'),
    hasExplicitTracks: !isManualSystem || hasOvNum('Total cal!I3'),
    systemName: sysLabel || 'Main System',
    availableSystems: systems.map((s, i) => ({
      index: i,
      name: String(s?.name || `System ${String.fromCharCode(65 + i)}`),
    })),
  }
}

/**
 * Converts a solved CAD layout system into Calculator `Total cal!*` cell overrides
 * (Bay rows, compartments, HT, total width, DFMU/SFMU/SFFU depths, tracks, and unit quantities).
 */
export function buildQtnSystemOverridesFromCad(
  res: CompactorCadResult,
  depths: { sffuDepth: number; dfmuDepth: number; sfmuDepth: number },
  options?: { profitPct?: number; includeInstallation?: boolean },
): Overrides {
  const numBays = Math.max(1, res.bayWidths.length)
  let dfmuQty = 0
  let sfmuQty = 0
  let sffuQty = 0
  let dfmudQty = 0
  for (const u of res.units) {
    if (u.type === 'DFMU') dfmuQty += 1
    else if (u.type === 'SFMU') sfmuQty += 1
    else if (u.type === 'SFFU') sffuQty += 1
    else if (u.type === 'DFMU-D') dfmudQty += 1
  }
  const ov: Overrides = {
    'Total cal!A3': numBays * 2,
    'Total cal!B3': Math.max(2, Math.round(res.compartments || 5)),
    'Total cal!C3': Math.max(600, Math.round(res.heightMm || 2200)),
    'Total cal!D3': Math.max(500, Math.round(res.systemSpan || numBays * 915)),
    'Total cal!E3': Math.max(200, Math.round(depths.dfmuDepth || 610)),
    'Total cal!E7': Math.max(150, Math.round(depths.sfmuDepth || 475)),
    'Total cal!E11': Math.max(150, Math.round(depths.sffuDepth || 330)),
    'Total cal!I3': Math.max(2, Math.min(8, Math.round(res.trackCount || 2))),
    'Total cal!G4': dfmuQty,
    'Total cal!G8': sfmuQty,
    'Total cal!G12': sffuQty,
    'Total cal!G16': 0,
    'Total cal!G20': dfmudQty,
    __include_installation: options?.includeInstallation === false ? 0 : 1,
  }
  if (options?.profitPct !== undefined && Number.isFinite(options.profitPct)) {
    ov.__profit_pct = options.profitPct
    ov['Total cal!C26'] = options.profitPct
  }
  return ov
}
