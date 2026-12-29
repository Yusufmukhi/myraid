import type { CadSketchEntity, CompactorCadResult } from './cadLayoutEngine'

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
