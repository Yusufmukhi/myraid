import { computeCadSheetLayoutMetrics, getDoorSwingZone, type CadSheetBorderRect, type CadSketchEntity, type CompactorCadResult } from './cadLayoutEngine'

export type CadViewKey = 'plan' | 'elev' | 'iso' | 'boxFile' | 'table'
export type SheetBorderDragMode = 'move' | 'n' | 's' | 'e' | 'w' | 'nw' | 'ne' | 'sw' | 'se'

export type CadHitPart =
  | { kind: 'track'; trackIndex: number; label: string; box: { x1: number; y1: number; x2: number; y2: number } }
  | { kind: 'door'; doorIndex: number; label: string; box: { x1: number; y1: number; x2: number; y2: number } }
  | { kind: 'pillar'; pillarIndex: number; label: string; box: { x1: number; y1: number; x2: number; y2: number } }
  | { kind: 'unit'; unitIndex: number; unitLabel: string; label: string; box: { x1: number; y1: number; x2: number; y2: number } }
  | { kind: 'aisle'; aisleIndex: number; label: string; box: { x1: number; y1: number; x2: number; y2: number } }
  | { kind: 'bay'; bayIndex: number; label: string; box: { x1: number; y1: number; x2: number; y2: number } }
  | { kind: 'elevation'; label: string; box: { x1: number; y1: number; x2: number; y2: number } }
  | { kind: 'view_box'; viewKey: CadViewKey; label: string; box: { x1: number; y1: number; x2: number; y2: number } }
  | { kind: 'table_specs'; label: string; box: { x1: number; y1: number; x2: number; y2: number } }
  | { kind: 'sheet_border'; edge: SheetBorderDragMode; label: string; box: CadSheetBorderRect }

export interface SnapPoint {
  x: number
  y: number
  kind: 'corner' | 'mid' | 'center'
}

export function collectSnapPoints(
  cfg: CompactorCadResult | undefined,
  roomOrigin: { rx1: number; ry1: number },
  sketches: CadSketchEntity[] = [],
): SnapPoint[] {
  const pts: SnapPoint[] = []
  const add = (x: number, y: number, kind: SnapPoint['kind'] = 'corner') => {
    if (Number.isFinite(x) && Number.isFinite(y)) pts.push({ x: Math.round(x), y: Math.round(y), kind })
  }

  if (cfg) {
    const { rx1, ry1 } = roomOrigin
    if (cfg.hasRoom) {
      const rx2 = rx1 + cfg.roomWidthX
      const ry2 = ry1 + cfg.roomLengthY
      add(rx1, ry1, 'corner')
      add(rx2, ry1, 'corner')
      add(rx2, ry2, 'corner')
      add(rx1, ry2, 'corner')
      add((rx1 + rx2) / 2, ry1, 'mid')
      add((rx1 + rx2) / 2, ry2, 'mid')
      add(rx1, (ry1 + ry2) / 2, 'mid')
      add(rx2, (ry1 + ry2) / 2, 'mid')
    }

    for (const d of cfg.doors || []) {
      const off = d.offset
      const w = d.width
      if (d.wall === 'left') {
        add(rx1, ry1 + off)
        add(rx1, ry1 + off + w)
      } else if (d.wall === 'right') {
        add(rx1 + cfg.roomWidthX, ry1 + off)
        add(rx1 + cfg.roomWidthX, ry1 + off + w)
      } else if (d.wall === 'bottom') {
        add(rx1 + off, ry1)
        add(rx1 + off + w, ry1)
      } else {
        add(rx1 + off, ry1 + cfg.roomLengthY)
        add(rx1 + off + w, ry1 + cfg.roomLengthY)
      }
    }

    for (const p of cfg.pillars || []) {
      const px1 = rx1 + p.x
      const py1 = ry1 + p.y
      const px2 = px1 + p.w
      const py2 = py1 + p.h
      add(px1, py1)
      add(px2, py1)
      add(px2, py2)
      add(px1, py2)
      add((px1 + px2) / 2, (py1 + py2) / 2, 'center')
    }

    for (const u of cfg.positionedUnits || []) {
      const ux1 = rx1 + u.x1
      const uy1 = ry1 + u.y1
      const ux2 = rx1 + u.x2
      const uy2 = ry1 + u.y2
      add(ux1, uy1)
      add(ux2, uy1)
      add(ux2, uy2)
      add(ux1, uy2)
    }
  }

  for (const sk of sketches) {
    if (sk.kind === 'line' || sk.kind === 'dim') {
      add(sk.x1, sk.y1)
      add(sk.x2, sk.y2)
      add((sk.x1 + sk.x2) / 2, (sk.y1 + sk.y2) / 2, 'mid')
    } else if (sk.kind === 'rect') {
      add(sk.x1, sk.y1)
      add(sk.x2, sk.y1)
      add(sk.x2, sk.y2)
      add(sk.x1, sk.y2)
    } else if (sk.kind === 'circle') {
      add(sk.cx, sk.cy, 'center')
      add(sk.cx + sk.r, sk.cy)
      add(sk.cx - sk.r, sk.cy)
      add(sk.cx, sk.cy + sk.r)
      add(sk.cx, sk.cy - sk.r)
    } else if (sk.kind === 'text') {
      add(sk.x, sk.y)
    }
  }

  return pts
}

export function findNearestSnap(x: number, y: number, snaps: SnapPoint[], maxDistMm: number): SnapPoint | null {
  let best: SnapPoint | null = null
  let bestD = maxDistMm
  for (const s of snaps) {
    const d = Math.hypot(s.x - x, s.y - y)
    if (d <= bestD) {
      bestD = d
      best = s
    }
  }
  return best
}

export function applyOrthoConstraint(x1: number, y1: number, x2: number, y2: number): { x: number; y: number } {
  const dx = Math.abs(x2 - x1)
  const dy = Math.abs(y2 - y1)
  if (dx >= dy) return { x: Math.round(x2), y: Math.round(y1) }
  return { x: Math.round(x1), y: Math.round(y2) }
}

export function pointAlongDirection(
  x1: number,
  y1: number,
  dirX: number,
  dirY: number,
  exactLengthMm: number,
): { x: number; y: number } {
  const len = Math.max(1, Math.round(exactLengthMm))
  const dx = dirX - x1
  const dy = dirY - y1
  const d = Math.hypot(dx, dy)
  if (d < 1e-3) return { x: Math.round(x1 + len), y: Math.round(y1) }
  return {
    x: Math.round(x1 + (dx / d) * len),
    y: Math.round(y1 + (dy / d) * len),
  }
}

function pointToSegmentDist(px: number, py: number, x1: number, y1: number, x2: number, y2: number): number {
  const vx = x2 - x1
  const vy = y2 - y1
  const lenSq = vx * vx + vy * vy
  if (lenSq <= 1e-6) return Math.hypot(px - x1, py - y1)
  const t = Math.max(0, Math.min(1, ((px - x1) * vx + (py - y1) * vy) / lenSq))
  return Math.hypot(px - (x1 + t * vx), py - (y1 + t * vy))
}

export function hitTestSketchEntity(entity: CadSketchEntity, x: number, y: number, tolMm: number): boolean {
  if (entity.kind === 'line' || entity.kind === 'dim') {
    return pointToSegmentDist(x, y, entity.x1, entity.y1, entity.x2, entity.y2) <= tolMm
  }
  if (entity.kind === 'rect') {
    const x1 = Math.min(entity.x1, entity.x2)
    const x2 = Math.max(entity.x1, entity.x2)
    const y1 = Math.min(entity.y1, entity.y2)
    const y2 = Math.max(entity.y1, entity.y2)
    return (
      pointToSegmentDist(x, y, x1, y1, x2, y1) <= tolMm ||
      pointToSegmentDist(x, y, x2, y1, x2, y2) <= tolMm ||
      pointToSegmentDist(x, y, x2, y2, x1, y2) <= tolMm ||
      pointToSegmentDist(x, y, x1, y2, x1, y1) <= tolMm
    )
  }
  if (entity.kind === 'circle') {
    const dEdge = Math.abs(Math.hypot(x - entity.cx, y - entity.cy) - entity.r)
    const dCenter = Math.hypot(x - entity.cx, y - entity.cy)
    return dEdge <= tolMm || dCenter <= tolMm
  }
  if (entity.kind === 'text') {
    const estW = Math.max(300, entity.text.length * (entity.height || 105) * 0.65)
    const estH = Math.max(150, (entity.height || 105) * 1.4)
    return x >= entity.x - tolMm && x <= entity.x + estW + tolMm && Math.abs(y - entity.y) <= estH + tolMm
  }
  return false
}

export function moveSketchEntity(entity: CadSketchEntity, dx: number, dy: number): CadSketchEntity {
  const rdx = Math.round(dx)
  const rdy = Math.round(dy)
  if (entity.kind === 'line' || entity.kind === 'rect' || entity.kind === 'dim') {
    return {
      ...entity,
      x1: Math.round(entity.x1 + rdx),
      y1: Math.round(entity.y1 + rdy),
      x2: Math.round(entity.x2 + rdx),
      y2: Math.round(entity.y2 + rdy),
    }
  }
  if (entity.kind === 'circle') {
    return { ...entity, cx: Math.round(entity.cx + rdx), cy: Math.round(entity.cy + rdy) }
  }
  return { ...entity, x: Math.round(entity.x + rdx), y: Math.round(entity.y + rdy) }
}

export function getCadSheetLayoutCoords(cfg: CompactorCadResult) {
  const m = computeCadSheetLayoutMetrics(cfg)
  const { rx1, ry1, ex0, eyFloor, isoX0, isoY0, bfBaseX: bfX, bfBaseY: bfY, rxT1, rxT2, systemSpan, dFull, tblMinY, tblMaxY, tightSheet, sheet } = m

  const viewBoxes: Record<CadViewKey, { x1: number; y1: number; x2: number; y2: number; label: string }> = {
    plan: { x1: rx1 - 450, y1: ry1 - 1550, x2: rx1 + cfg.roomWidthX + 450, y2: ry1 + cfg.roomLengthY + 450, label: 'PLAN' },
    elev: { x1: ex0 - 650, y1: eyFloor - 700, x2: ex0 + systemSpan + 950, y2: eyFloor + cfg.heightMm + 750, label: 'FRONT VIEW (ELEVATION)' },
    iso: {
      x1: isoX0 - 380,
      y1: isoY0 - 680,
      x2: isoX0 + Math.round((systemSpan + dFull) * 0.87) + 950,
      y2: isoY0 + Math.round((systemSpan + dFull) * 0.5) + cfg.heightMm + 300,
      label: 'FRONT ISOMETRIC VIEW',
    },
    boxFile: { x1: bfX - 240, y1: bfY - 720, x2: bfX + 1150, y2: bfY + 1200, label: 'BOX FILE' },
    table: { x1: rxT1 - 140, y1: tblMinY - 120, x2: rxT2 + 140, y2: tblMaxY + 160, label: 'TABLE & SPECS' },
  }

  return {
    rx1,
    ry1,
    ex0,
    eyFloor,
    isoX0,
    isoY0,
    bfX,
    bfY,
    rxT1,
    rxT2,
    systemSpan,
    tableSpecsBox: { x1: rxT1, y1: tblMinY, x2: rxT2, y2: tblMaxY },
    sheetBox: sheet,
    tightSheetBox: tightSheet,
    viewBoxes,
  }
}

export function hitTestCadSheetBorderEdge(
  cfg: CompactorCadResult | undefined,
  x: number,
  y: number,
  tolMm: number,
): { edge: SheetBorderDragMode; box: CadSheetBorderRect } | null {
  if (!cfg || cfg.zoneUnplaced) return null
  const { sheetBox } = getCadSheetLayoutCoords(cfg)
  const { x1, y1, x2, y2 } = sheetBox
  const cornerTol = Math.max(480, tolMm * 4)
  const edgeTol = Math.max(300, tolMm * 2.5)
  const nearL = Math.abs(x - x1) <= cornerTol
  const nearR = Math.abs(x - x2) <= cornerTol
  const nearB = Math.abs(y - y1) <= cornerTol
  const nearT = Math.abs(y - y2) <= cornerTol
  if (nearL && nearT) return { edge: 'nw', box: sheetBox }
  if (nearR && nearT) return { edge: 'ne', box: sheetBox }
  if (nearL && nearB) return { edge: 'sw', box: sheetBox }
  if (nearR && nearB) return { edge: 'se', box: sheetBox }
  if (x >= x1 - edgeTol && x <= x2 + edgeTol) {
    if (Math.abs(y - y2) <= edgeTol || Math.abs(y - (y2 - 250)) <= edgeTol) return { edge: 'n', box: sheetBox }
    if (Math.abs(y - y1) <= edgeTol || Math.abs(y - (y1 + 250)) <= edgeTol) return { edge: 's', box: sheetBox }
  }
  if (y >= y1 - edgeTol && y <= y2 + edgeTol) {
    if (Math.abs(x - x1) <= edgeTol || Math.abs(x - (x1 + 250)) <= edgeTol) return { edge: 'w', box: sheetBox }
    if (Math.abs(x - x2) <= edgeTol || Math.abs(x - (x2 - 250)) <= edgeTol) return { edge: 'e', box: sheetBox }
  }
  return null
}

export function hitTestCadViewBox(
  cfg: CompactorCadResult | undefined,
  x: number,
  y: number,
): { viewKey: CadViewKey; label: string; box: { x1: number; y1: number; x2: number; y2: number } } | null {
  if (!cfg || cfg.zoneUnplaced) return null
  const { viewBoxes } = getCadSheetLayoutCoords(cfg)
  for (const k of ['table', 'boxFile', 'elev', 'iso', 'plan'] as CadViewKey[]) {
    const b = viewBoxes[k]
    if (x >= b.x1 && x <= b.x2 && y >= b.y1 && y <= b.y2) {
      return { viewKey: k, label: b.label, box: { x1: b.x1, y1: b.y1, x2: b.x2, y2: b.y2 } }
    }
  }
  return null
}

export function hitTestCadPart(cfg: CompactorCadResult | undefined, x: number, y: number, tolMm: number): CadHitPart | null {
  if (!cfg || cfg.zoneUnplaced) return null
  const { rx1, ry1, ex0, eyFloor, systemSpan, tableSpecsBox, viewBoxes } = getCadSheetLayoutCoords(cfg)
  const rx = x - rx1
  const ry = y - ry1
  const barW = Math.max(10, Math.round(cfg.trackBarWidthMm ?? 28))
  const trackTol = Math.max(45, Math.min(85, tolMm))
  const bayCum = [0]
  for (const bw of cfg.bayWidths) bayCum.push(bayCum[bayCum.length - 1] + bw)

  // 0. Right-hand Schedule Table, Technical Specification, Important Note & Title Block
  if (x >= tableSpecsBox.x1 && x <= tableSpecsBox.x2 && y >= tableSpecsBox.y1 && y <= tableSpecsBox.y2) {
    return { kind: 'table_specs', label: 'Table & Technical Specifications', box: tableSpecsBox }
  }

  // 0b. Box File or Front Isometric diagram block
  if (x >= viewBoxes.boxFile.x1 && x <= viewBoxes.boxFile.x2 && y >= viewBoxes.boxFile.y1 && y <= viewBoxes.boxFile.y2) {
    return { kind: 'view_box', viewKey: 'boxFile', label: 'BOX FILE Position', box: viewBoxes.boxFile }
  }
  if (x >= viewBoxes.iso.x1 && x <= viewBoxes.iso.x2 && y >= viewBoxes.iso.y1 && y <= viewBoxes.iso.y2) {
    return { kind: 'view_box', viewKey: 'iso', label: 'FRONT ISOMETRIC Position', box: viewBoxes.iso }
  }

  // 1. Front Elevation Bay or Elevation body
  if (x >= ex0 - 60 && x <= ex0 + systemSpan + 60 && y >= eyFloor - 40 && y <= eyFloor + cfg.heightMm + 320) {
    if (y >= eyFloor + cfg.heightMm - 80 && y <= eyFloor + cfg.heightMm + 320) {
      for (let bi = 0; bi < cfg.bayWidths.length; bi++) {
        const bxA = ex0 + bayCum[bi]
        const bxB = ex0 + bayCum[bi + 1]
        if (x >= bxA && x <= bxB) {
          return { kind: 'bay', bayIndex: bi, label: `BAY 0${bi + 1} (${cfg.bayWidths[bi]} mm)`, box: { x1: bxA, y1: eyFloor, x2: bxB, y2: eyFloor + cfg.heightMm } }
        }
      }
    }
    return { kind: 'elevation', label: `Front Elevation (${cfg.heightMm} mm H)`, box: { x1: ex0, y1: eyFloor, x2: ex0 + systemSpan, y2: eyFloor + cfg.heightMm } }
  }

  // 2. Plan Pillars & Doors
  for (let i = 0; i < (cfg.pillars || []).length; i++) {
    const p = cfg.pillars[i]
    if (rx >= p.x - 60 && rx <= p.x + p.w + 60 && ry >= p.y - 60 && ry <= p.y + p.h + 60) {
      return { kind: 'pillar', pillarIndex: i, label: `Pillar ${p.label || `P${i + 1}`} (${p.w}×${p.h})`, box: { x1: rx1 + p.x, y1: ry1 + p.y, x2: rx1 + p.x + p.w, y2: ry1 + p.y + p.h } }
    }
  }
  for (let i = 0; i < (cfg.doors || []).length; i++) {
    const z = getDoorSwingZone(cfg.doors[i], cfg.roomWidthX, cfg.roomLengthY)
    if (rx >= z.x1 - 60 && rx <= z.x2 + 60 && ry >= z.y1 - 60 && ry <= z.y2 + 60) {
      return { kind: 'door', doorIndex: i, label: `Door D${i + 1} (${cfg.doors[i].width} mm)`, box: { x1: rx1 + z.x1, y1: ry1 + z.y1, x2: rx1 + z.x2, y2: ry1 + z.y2 } }
    }
  }

  // 3. Plan Tracks (check directly on any track rail line)
  const bzs = cfg.blockZones && cfg.blockZones.length > 0 ? cfg.blockZones : [{ depthStart: 0, depthEnd: cfg.orientation === 'horizontal' ? cfg.roomLengthY : cfg.roomWidthX, bayStart: cfg.bayStartOffset, baySpan: cfg.systemSpan }]
  const trackExtra = Math.round(cfg.trackLengthExtraMm ?? 0)
  for (const bz of bzs) {
    const dA = cfg.hasRoom ? Math.max(0, bz.depthStart - Math.max(0, Math.round(trackExtra * 0.25))) : bz.depthStart
    const maxD = cfg.orientation === 'horizontal' ? cfg.roomLengthY : cfg.roomWidthX
    const dB = cfg.hasRoom ? Math.min(maxD, Math.max(dA + 200, bz.depthEnd + trackExtra)) : Math.max(dA + 200, bz.depthEnd + trackExtra)
    for (let ti = 0; ti < cfg.trackOffsets.length; ti++) {
      const tPos = bz.bayStart + cfg.trackOffsets[ti]
      if (cfg.orientation === 'horizontal') {
        if (rx >= tPos - trackTol && rx <= tPos + barW + trackTol && ry >= dA - trackTol && ry <= dB + trackTol) {
          return { kind: 'track', trackIndex: ti, label: `Track ${ti + 1} (${barW} mm wide, @${cfg.trackOffsets[ti]} mm)`, box: { x1: rx1 + tPos, y1: ry1 + dA, x2: rx1 + tPos + barW, y2: ry1 + dB } }
        }
      } else {
        if (ry >= tPos - trackTol && ry <= tPos + barW + trackTol && rx >= dA - trackTol && rx <= dB + trackTol) {
          return { kind: 'track', trackIndex: ti, label: `Track ${ti + 1} (${barW} mm wide, @${cfg.trackOffsets[ti]} mm)`, box: { x1: rx1 + dA, y1: ry1 + tPos, x2: rx1 + dB, y2: ry1 + tPos + barW } }
        }
      }
    }
  }

  // 4. Bay labels / Plan dimension bands (always on System Start / SFFU 01 side)
  if (cfg.orientation === 'horizontal') {
    const baysOnTop = cfg.aisleSide !== 'end'
    const inBayBandH = baysOnTop ? (ry >= cfg.roomLengthY + 30 && ry <= cfg.roomLengthY + 1250) : (ry >= -1250 && ry <= -30)
    if (inBayBandH) {
      for (let bi = 0; bi < cfg.bayWidths.length; bi++) {
        const bxA = cfg.bayStartOffset + bayCum[bi]
        const bxB = cfg.bayStartOffset + bayCum[bi + 1]
        if (rx >= bxA && rx <= bxB) {
          return { kind: 'bay', bayIndex: bi, label: `BAY 0${bi + 1} (${cfg.bayWidths[bi]} mm)`, box: { x1: rx1 + bxA, y1: ry1, x2: rx1 + bxB, y2: ry1 + cfg.roomLengthY } }
        }
      }
    }
  } else {
    const baysOnRight = cfg.aisleSide !== 'end'
    const inBayBandV = baysOnRight ? (rx >= cfg.roomWidthX + 30 && rx <= cfg.roomWidthX + 1250) : (rx >= -1250 && rx <= -30)
    if (inBayBandV) {
      for (let bi = 0; bi < cfg.bayWidths.length; bi++) {
        const byA = cfg.bayStartOffset + bayCum[bi]
        const byB = cfg.bayStartOffset + bayCum[bi + 1]
        if (ry >= byA && ry <= byB) {
          return { kind: 'bay', bayIndex: bi, label: `BAY 0${bi + 1} (${cfg.bayWidths[bi]} mm)`, box: { x1: rx1, y1: ry1 + byA, x2: rx1 + cfg.roomWidthX, y2: ry1 + byB } }
        }
      }
    }
  }

  // 5. Plan Units & Aisle
  for (let i = 0; i < cfg.positionedUnits.length; i++) {
    const pu = cfg.positionedUnits[i]
    if (rx >= pu.x1 && rx <= pu.x2 && ry >= pu.y1 && ry <= pu.y2) {
      return { kind: 'unit', unitIndex: i, unitLabel: pu.label, label: `${pu.label} (${Math.round(pu.depth)} mm)`, box: { x1: rx1 + pu.x1, y1: ry1 + pu.y1, x2: rx1 + pu.x2, y2: ry1 + pu.y2 } }
    }
  }
  const aisles = cfg.aisleBoxes || [cfg.aisleBox]
  for (let i = 0; i < aisles.length; i++) {
    const ab = aisles[i]
    if (ab.width > 0 && rx >= ab.x1 && rx <= ab.x2 && ry >= ab.y1 && ry <= ab.y2) {
      return { kind: 'aisle', aisleIndex: i, label: `Aisle Space (${ab.width} mm)`, box: { x1: rx1 + ab.x1, y1: ry1 + ab.y1, x2: rx1 + ab.x2, y2: ry1 + ab.y2 } }
    }
  }

  const borderHit = hitTestCadSheetBorderEdge(cfg, x, y, tolMm)
  if (borderHit) {
    return { kind: 'sheet_border', edge: borderHit.edge, label: `Sheet Border (${Math.round(borderHit.box.x2 - borderHit.box.x1)} × ${Math.round(borderHit.box.y2 - borderHit.box.y1)} mm)`, box: borderHit.box }
  }

  return null
}

export type AreaAnchorSide = 'auto' | 'left' | 'right' | 'top' | 'bottom' | 'center'

export interface ParsedAreaCommandResult {
  ok: boolean
  roomW?: number
  roomL?: number
  zoneRect?: { x: number; y: number; w: number; h: number }
  anchorUsed: AreaAnchorSide
  reason?: string
}

function toMmValue(rawVal: number, unit: string | undefined, fallbackUnit: 'ft' | 'mm'): number {
  const u = (unit || '').toLowerCase().trim()
  if (u === 'ft' || u === 'feet' || u === 'foot' || u === "'") return Math.round(rawVal * 304.8)
  if (u === 'm') return Math.round(rawVal * 1000)
  if (u === 'cm') return Math.round(rawVal * 10)
  if (u === 'mm') return Math.round(rawVal)
  return fallbackUnit === 'ft' || rawVal <= 65 ? Math.round(rawVal * 304.8) : Math.round(rawVal)
}

export function parseRoomAndAreaCommand(
  input: string,
  curRoomW: number,
  curRoomL: number,
  preferredAnchor: AreaAnchorSide = 'auto',
): ParsedAreaCommandResult {
  const raw = String(input || '').trim()
  if (!raw) {
    return { ok: false, anchorUsed: preferredAnchor, reason: 'Enter size like "5ft*12ft left" or "room 9ft*12ft only 5ft*12ft".' }
  }

  const lower = raw.toLowerCase()
  const pairRegex = /(\d+(?:\.\d+)?)\s*(ft|feet|foot|'|mm|cm|m)?\s*(?:x|×|\*|by)\s*(\d+(?:\.\d+)?)\s*(ft|feet|foot|'|mm|cm|m)?/gi
  const pairs: Array<{ w: number; h: number; idx: number }> = []
  let m: RegExpExecArray | null
  while ((m = pairRegex.exec(raw)) !== null) {
    const v1 = parseFloat(m[1])
    const v2 = parseFloat(m[3])
    if (!Number.isFinite(v1) || !Number.isFinite(v2) || v1 <= 0 || v2 <= 0) continue
    const u1 = m[2]
    const u2 = m[4]
    const fb: 'ft' | 'mm' = (u1 || u2 || '').toLowerCase().includes('ft') || (u1 || u2) === "'" ? 'ft' : v1 <= 65 && v2 <= 65 ? 'ft' : 'mm'
    pairs.push({
      w: toMmValue(v1, u1 || u2, fb),
      h: toMmValue(v2, u2 || u1, fb),
      idx: m.index,
    })
  }

  if (pairs.length === 0) {
    return { ok: false, anchorUsed: preferredAnchor, reason: 'Could not find dimensions (examples: "5ft * 12ft", "5x12 ft right", "room 9ft*12ft area 5ft*12ft").' }
  }

  let anchor: AreaAnchorSide = preferredAnchor
  if (anchor === 'auto') {
    if (/\bright\b/.test(lower)) anchor = 'right'
    else if (/\bleft\b/.test(lower)) anchor = 'left'
    else if (/\btop\b|\bup\b/.test(lower)) anchor = 'top'
    else if (/\bbottom\b|\bbot\b|\bdown\b/.test(lower)) anchor = 'bottom'
    else if (/\bcenter\b|\bcentre\b|\bmiddle\b/.test(lower)) anchor = 'center'
  }

  let roomW = curRoomW > 0 ? Math.round(curRoomW) : undefined
  let roomL = curRoomL > 0 ? Math.round(curRoomL) : undefined
  let targetPair: { w: number; h: number } | null = null

  if (pairs.length >= 2) {
    roomW = pairs[0].w
    roomL = pairs[0].h
    targetPair = { w: pairs[1].w, h: pairs[1].h }
  } else {
    const p = pairs[0]
    if (roomW && roomL && roomW > 0 && roomL > 0 && !/\broom\s+size\b|\bfull\s+room\b/i.test(lower)) {
      targetPair = { w: p.w, h: p.h }
    } else {
      roomW = p.w
      roomL = p.h
    }
  }

  if (!targetPair || !roomW || !roomL) {
    return { ok: true, roomW, roomL, anchorUsed: anchor }
  }

  // Fit targetPair cleanly inside (roomW, roomL), auto-swapping if rotated dimensions fit cleanly
  let zw = targetPair.w
  let zh = targetPair.h
  if ((zw > roomW + 50 || zh > roomL + 50) && zh <= roomW + 50 && zw <= roomL + 50) {
    const tmp = zw
    zw = zh
    zh = tmp
  }
  zw = Math.max(600, Math.min(roomW, zw))
  zh = Math.max(600, Math.min(roomL, zh))

  let x = 0
  let y = 0
  const effAnchor: AreaAnchorSide = anchor === 'auto' ? 'left' : anchor
  if (effAnchor === 'right') {
    x = Math.max(0, roomW - zw)
    y = 0
  } else if (effAnchor === 'top') {
    x = 0
    y = Math.max(0, roomL - zh)
  } else if (effAnchor === 'center') {
    x = Math.max(0, Math.round((roomW - zw) / 2))
    y = Math.max(0, Math.round((roomL - zh) / 2))
  } else {
    x = 0
    y = 0
  }

  return {
    ok: true,
    roomW,
    roomL,
    zoneRect: { x, y, w: zw, h: zh },
    anchorUsed: effAnchor,
  }
}
