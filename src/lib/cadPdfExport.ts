import { jsPDF } from 'jspdf'
import { MYRIAD_EMBLEM_DATA_URL, MYRIAD_WATERMARK_DATA_URL } from '../assets/companyAssets'
import { ACI_DARK, ACI_LIGHT, buildCompactorDxfString, CompactorCadResult, parseDxfEntities, resolveDxfTextFontStyle } from './cadLayoutEngine'

export interface CadPdfSheetInput {
  systemLabel: string
  result?: CompactorCadResult | null
  dxfStr?: string
  hiddenLayers?: Set<string>
  drawingName?: string
}

export interface CadPdfExportOptions {
  darkMode?: boolean
  drawingName?: string
  orientation?: 'auto' | 'landscape' | 'portrait'
}

function hexToRgb(hex: string): [number, number, number] {
  const clean = hex.replace('#', '').trim()
  if (clean.length !== 6) return [15, 23, 42]
  const n = parseInt(clean, 16)
  return [(n >> 16) & 255, (n >> 8) & 255, n & 255]
}

function computeDxfBounds(dxfStr: string, hiddenLayers?: Set<string>) {
  const parsed = parseDxfEntities(dxfStr)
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
    if (hiddenLayers?.has(e.layer)) continue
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
    return { parsed, minX: 0, minY: 0, maxX: 18500, maxY: 12800 }
  }
  const padX = Math.max(80, (maxX - minX) * 0.008)
  const padY = Math.max(80, (maxY - minY) * 0.008)
  return {
    parsed,
    minX: minX - padX,
    minY: minY - padY,
    maxX: maxX + padX,
    maxY: maxY + padY,
  }
}

export function buildCadPdfDocument(sheets: CadPdfSheetInput[], options?: CadPdfExportOptions): jsPDF {
  const isDark = Boolean(options?.darkMode)
  const palette = isDark ? ACI_DARK : ACI_LIGHT
  const oriPref = options?.orientation || 'auto'

  const prepped = sheets.map((sheet) => {
    const dxf = sheet.dxfStr ?? (sheet.result ? buildCompactorDxfString(sheet.result) : '')
    const bounds = computeDxfBounds(dxf, sheet.hiddenLayers)
    const spanX = Math.max(1, bounds.maxX - bounds.minX)
    const spanY = Math.max(1, bounds.maxY - bounds.minY)
    const margin = 3.5
    let pageW = 420
    let pageH = 297
    if (oriPref === 'portrait') {
      pageW = 297
      pageH = 420
    } else if (oriPref === 'landscape') {
      pageW = 420
      pageH = 297
    } else if (spanX >= spanY) {
      pageW = 420
      pageH = Math.max(180, Math.round((margin * 2 + ((420 - margin * 2) * spanY) / spanX) * 10) / 10)
    } else {
      pageH = 420
      pageW = Math.max(180, Math.round((margin * 2 + ((420 - margin * 2) * spanX) / spanY) * 10) / 10)
    }
    const pageOri: 'portrait' | 'landscape' = pageW >= pageH ? 'landscape' : 'portrait'
    return { sheet, ...bounds, spanX, spanY, pageW, pageH, pageOri, margin }
  })

  const first = prepped[0] || { pageW: 420, pageH: 297, pageOri: 'landscape' as const }
  const pdf = new jsPDF({
    orientation: first.pageOri,
    unit: 'mm',
    format: [Math.min(first.pageW, first.pageH), Math.max(first.pageW, first.pageH)],
    compress: true,
  })

  prepped.forEach(({ sheet, parsed, minX, minY, spanX, spanY, pageW: targetW, pageH: targetH, pageOri, margin }, idx) => {
    if (idx > 0) pdf.addPage([Math.min(targetW, targetH), Math.max(targetW, targetH)], pageOri)

    const pageW = pdf.internal.pageSize.getWidth()
    const pageH = pdf.internal.pageSize.getHeight()

    // Page background matching Paper White (exact PLAN_LAYOUT_1940 / 1935) or AutoCAD Dark
    if (isDark) pdf.setFillColor(11, 16, 23)
    else pdf.setFillColor(255, 255, 255)
    pdf.rect(0, 0, pageW, pageH, 'F')

    const drawLeft = margin
    const drawTop = margin
    const drawW = pageW - margin * 2
    const drawH = pageH - margin * 2
    const scale = Math.min(drawW / spanX, drawH / spanY)
    const ox = drawLeft + (drawW - spanX * scale) / 2 - minX * scale
    const oy = drawTop + drawH - (drawH - spanY * scale) / 2 + minY * scale

    const tx = (x: number) => ox + x * scale
    const ty = (y: number) => oy - y * scale

    // Compute exact logo placeholder bounds & panel left edge
    let logoMinX = Infinity, logoMaxX = -Infinity, logoMinY = Infinity, logoMaxY = -Infinity
    let panelLeftX = minX + spanX * 0.72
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
      } else if (e.layer === 'TABLE' && e.type === 'POLYLINE' && e.pts.length >= 4) {
        const xs = e.pts.map((p) => p[0])
        if (Math.max(...xs) - Math.min(...xs) > 3500) panelLeftX = Math.min(panelLeftX, Math.min(...xs))
      }
    }

    // Subtle paper watermark behind left drawing views on white PDF sheets (matching PLAN_LAYOUT_1940)
    if (!isDark && typeof (pdf as any).GState === 'function') {
      try {
        const wmH = Math.min(205, spanY * scale * 0.72)
        const wmW = wmH * (676 / 701)
        const wmCx = ox + ((minX + panelLeftX) * 0.5) * scale
        const wmCy = pageH * 0.5
        pdf.saveGraphicsState()
        pdf.setGState(new (pdf as any).GState({ opacity: 0.09 }))
        pdf.addImage(MYRIAD_WATERMARK_DATA_URL, 'PNG', wmCx - wmW * 0.5, wmCy - wmH * 0.5, wmW, wmH)
        pdf.restoreGraphicsState()
      } catch {
        // Ignore GState fallback
      }
    }

    // Stamp exact crisp Myriad M+Globe emblem PNG inside MYRIAD company brand box
    if (isFinite(logoMinX) && isFinite(logoMinY)) {
      const boxCx = (logoMinX + logoMaxX) * 0.5
      const boxCy = (logoMinY + logoMaxY) * 0.5
      const embDxfH = 510
      const embDxfW = embDxfH * (256 / 273)
      const imgW = embDxfW * scale
      const imgH = embDxfH * scale
      try {
        pdf.addImage(MYRIAD_EMBLEM_DATA_URL, 'PNG', tx(boxCx) - imgW * 0.5, ty(boxCy) - imgH * 0.5, imgW, imgH)
        pdf.setFont('helvetica', 'normal')
        pdf.setFontSize(Math.max(2.6, imgH * 0.22))
        pdf.setTextColor(75, 75, 75)
        pdf.text('®', tx(boxCx) + imgW * 0.44, ty(boxCy) - imgH * 0.43)
      } catch {
        // Ignore image fallback
      }
    }

    pdf.setFont('helvetica', 'normal')

    // The isometric block opens with the trolley and ends with its caption.
    // Keep the original DXF layers so tracks and dimensions remain independently toggleable.
    let inIsometric = false
    for (const e of parsed.entities) {
      if (e.layer === 'ISOMETRIC') inIsometric = true
      if (e.str === 'FRONT ISOMETRIC VIEW') inIsometric = false
      if (sheet.hiddenLayers?.has(e.layer) || e.layer === 'MYRIAD_LOGO_VEC') continue
      const lw = inIsometric ? 0.065 :
        e.layer === 'WALLS' && e.type === 'LINE' && Math.abs((e.x2 ?? 0) - (e.x1 ?? 0)) < 250 && Math.abs((e.y2 ?? 0) - (e.y1 ?? 0)) < 250
          ? 0.13
          : e.layer === 'TABLE' || e.layer === 'TITLE_BLOCK' || e.layer === 'BORDER'
            ? 0.40
            : e.layer === 'COMPACTOR_UNITS' || e.layer === 'ELEVATION'
              ? 0.28
              : 0.20
      pdf.setLineWidth(lw)
      const [r, g, b] = hexToRgb(palette[e.color] || palette[7])
      pdf.setDrawColor(r, g, b)
      pdf.setFillColor(r, g, b)
      pdf.setTextColor(r, g, b)

      if (e.type === 'LINE' && e.x1 !== undefined && e.y1 !== undefined && e.x2 !== undefined && e.y2 !== undefined) {
        if (e.ltype === 'DASHED') pdf.setLineDashPattern(e.layer === 'ISOMETRIC' ? [0.5, 0.45] : [1.2, 0.9], 0)
        pdf.line(tx(e.x1), ty(e.y1), tx(e.x2), ty(e.y2))
        if (e.ltype === 'DASHED') pdf.setLineDashPattern([], 0)
      } else if (e.type === 'POLYLINE' && e.pts.length >= 2) {
        for (let k = 1; k < e.pts.length; k++) {
          pdf.line(tx(e.pts[k - 1][0]), ty(e.pts[k - 1][1]), tx(e.pts[k][0]), ty(e.pts[k][1]))
        }
        if (e.closed && e.pts.length >= 3) {
          const last = e.pts[e.pts.length - 1]
          const first = e.pts[0]
          pdf.line(tx(last[0]), ty(last[1]), tx(first[0]), ty(first[1]))
        }
      } else if (e.type === 'CIRCLE' && e.x1 !== undefined && e.y1 !== undefined && e.h !== undefined) {
        pdf.circle(tx(e.x1), ty(e.y1), Math.max(0.25, e.h * scale), 'S')
      } else if (e.type === 'ARC' && e.x1 !== undefined && e.y1 !== undefined && e.h !== undefined && e.a1 !== undefined && e.a2 !== undefined) {
        const start = e.a1
        const end = e.a2 >= e.a1 ? e.a2 : e.a2 + 360
        const steps = Math.max(8, Math.ceil((end - start) / 8))
        let pxPrev = tx(e.x1 + e.h * Math.cos((start * Math.PI) / 180))
        let pyPrev = ty(e.y1 + e.h * Math.sin((start * Math.PI) / 180))
        for (let s = 1; s <= steps; s++) {
          const deg = start + ((end - start) * s) / steps
          const rad = (deg * Math.PI) / 180
          const pxNext = tx(e.x1 + e.h * Math.cos(rad))
          const pyNext = ty(e.y1 + e.h * Math.sin(rad))
          pdf.line(pxPrev, pyPrev, pxNext, pyNext)
          pxPrev = pxNext
          pyPrev = pyNext
        }
      } else if (
        e.type === 'SOLID' &&
        e.x1 !== undefined &&
        e.y1 !== undefined &&
        e.x2 !== undefined &&
        e.y2 !== undefined &&
        e.x3 !== undefined &&
        e.y3 !== undefined
      ) {
        pdf.triangle(tx(e.x1), ty(e.y1), tx(e.x2), ty(e.y2), tx(e.x3), ty(e.y3), 'F')
      } else if (e.type === 'TEXT' && e.str && e.h !== undefined) {
        const ptSize = Math.max(2.2, Math.min(22, e.h * scale * 2.83465))
        const rawX = e.hAlign ? (e.x2 ?? e.x1 ?? 0) : (e.x1 ?? 0)
        const rawY = e.hAlign ? (e.y2 ?? e.y1 ?? 0) : (e.y1 ?? 0)
        const fontStyle = resolveDxfTextFontStyle(e.str, e.layer)
        pdf.setFont(fontStyle.family === 'serif' ? 'times' : 'helvetica', fontStyle.bold ? 'bold' : 'normal')
        pdf.setFontSize(ptSize)
        const cleanStr = e.str.replace(/%%p/gi, '±').replace(/%%d/gi, '°').replace(/%%c/gi, 'Ø')
        const angle = e.a1 || 0
        const px = tx(rawX)
        const py = ty(rawY)
        if (Math.abs(angle) > 0.01) {
          // jsPDF subtracts align width in unrotated X before applying rotation, drifting every rotated label;
          // compute the exact rotated baseline-left anchor directly so PDF and Canvas match cleanly.
          const wMm = pdf.getTextWidth(cleanStr)
          const capHalfMm = (ptSize / 2.83464567) * 0.355
          const dxBase = e.hAlign === 1 ? wMm * 0.5 : e.hAlign === 2 ? wMm : 0
          const rad = (angle * Math.PI) / 180
          const ax = px - dxBase * Math.cos(rad) + capHalfMm * Math.sin(rad)
          const ay = py + dxBase * Math.sin(rad) + capHalfMm * Math.cos(rad)
          pdf.text(cleanStr, ax, ay, { angle })
        } else {
          pdf.text(cleanStr, px, py, {
            align: e.hAlign === 1 ? 'center' : e.hAlign === 2 ? 'right' : 'left',
            baseline: 'middle',
          })
        }
      }
    }
  })

  return pdf
}

export function formatPlanLayoutFileBase(rawBase: string): string {
  const trimmed = (rawBase || 'Layout').trim()
  // Extract trailing DWG code when full company prefix (e.g. "MSSLP/26-27/MT-SL/4200") is passed without a custom Drawing Name
  const shortPart = !trimmed.includes(' ') && trimmed.includes('/')
    ? (trimmed.split('/').filter(Boolean).pop() || trimmed)
    : trimmed
  const clean = shortPart
    .replace(/[^a-zA-Z0-9 _-]/g, '_')
    .replace(/\s+/g, ' ')
    .replace(/^_+|_+$/g, '')
    .trim() || 'Layout'
  return /^plan[\s_-]*layout(?:$|[\s_-])/i.test(clean) ? clean : `PLAN LAYOUT ${clean}`
}

export function downloadCadPdf(sheets: CadPdfSheetInput[], fileNameBase: string, options?: CadPdfExportOptions): void {
  if (!sheets.length) return
  const pdf = buildCadPdfDocument(sheets, options)
  const safeName = formatPlanLayoutFileBase(fileNameBase || 'Layout')
  pdf.save(`${safeName}.pdf`)
}
