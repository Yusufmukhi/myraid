import { jsPDF } from 'jspdf'
import { ACI_DARK, ACI_LIGHT, buildCompactorDxfString, CompactorCadResult, parseDxfEntities } from './cadLayoutEngine'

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
  const padX = Math.max(250, (maxX - minX) * 0.025)
  const padY = Math.max(250, (maxY - minY) * 0.025)
  return {
    parsed,
    minX: minX - padX,
    minY: minY - padY,
    maxX: maxX + padX,
    maxY: maxY + padY,
  }
}

export function buildCadPdfDocument(sheets: CadPdfSheetInput[], options?: CadPdfExportOptions): jsPDF {
  const pdf = new jsPDF({ orientation: 'landscape', unit: 'mm', format: 'a3', compress: true })
  const pageW = 420
  const pageH = 297
  const isDark = Boolean(options?.darkMode)
  const palette = isDark ? ACI_DARK : ACI_LIGHT

  sheets.forEach((sheet, idx) => {
    if (idx > 0) pdf.addPage('a3', 'landscape')

    const dxf = sheet.dxfStr ?? (sheet.result ? buildCompactorDxfString(sheet.result) : '')
    const { parsed, minX, minY, maxX, maxY } = computeDxfBounds(dxf, sheet.hiddenLayers)

    // Page background matching Paper White or AutoCAD Dark
    if (isDark) pdf.setFillColor(11, 16, 23)
    else pdf.setFillColor(255, 255, 255)
    pdf.rect(0, 0, pageW, pageH, 'F')

    // Outer drafting frame & top system banner
    if (isDark) pdf.setDrawColor(51, 65, 85)
    else pdf.setDrawColor(203, 213, 225)
    pdf.setLineWidth(0.3)
    pdf.rect(6, 6, pageW - 12, pageH - 12, 'S')

    if (isDark) pdf.setFillColor(17, 24, 39)
    else pdf.setFillColor(248, 250, 252)
    pdf.rect(6, 6, pageW - 12, 11, 'F')
    pdf.line(6, 17, pageW - 6, 17)

    pdf.setFont('helvetica', 'bold')
    pdf.setFontSize(9.5)
    if (isDark) pdf.setTextColor(248, 250, 252)
    else pdf.setTextColor(15, 23, 42)
    const sysTag = sheet.systemLabel ? sheet.systemLabel.toUpperCase() : 'LAYOUT'
    const dwgTitle = (sheet.drawingName || sheet.result?.drawingName || options?.drawingName || '').trim()
    const dwgNameSeg = dwgTitle ? `${dwgTitle}  ·  ` : ''
    const cName = sheet.result?.clientName ? `  ·  Client: ${sheet.result.clientName}` : ''
    const dwg = sheet.result?.drawingNo ? `  ·  Ref: ${sheet.result.drawingNo}` : ''
    pdf.text(`${dwgNameSeg}MYRIAD COMPACTOR CAD LAYOUT — ${sysTag}${cName}${dwg}`, 10, 12.8)

    pdf.setFont('helvetica', 'normal')
    pdf.setFontSize(8.5)
    if (isDark) pdf.setTextColor(148, 163, 184)
    else pdf.setTextColor(71, 85, 105)
    const stats = sheet.result
      ? `${sheet.result.bayWidths.length} Bays (${sheet.result.systemSpan} mm)  ·  ${sheet.result.bodies} Body  ·  ${sheet.result.approxFiles} Approx Files  ·  Page ${idx + 1} of ${sheets.length}`
      : `Page ${idx + 1} of ${sheets.length}`
    pdf.text(stats, pageW - 10, 12.8, { align: 'right' })

    const drawLeft = 9
    const drawTop = 19
    const drawW = pageW - 18
    const drawH = pageH - 27
    const spanX = Math.max(1, maxX - minX)
    const spanY = Math.max(1, maxY - minY)
    const scale = Math.min(drawW / spanX, drawH / spanY)
    const ox = drawLeft + (drawW - spanX * scale) / 2 - minX * scale
    const oy = drawTop + drawH - (drawH - spanY * scale) / 2 + minY * scale

    const tx = (x: number) => ox + x * scale
    const ty = (y: number) => oy - y * scale

    pdf.setLineWidth(0.2)
    pdf.setFont('helvetica', 'normal')

    for (const e of parsed.entities) {
      if (sheet.hiddenLayers?.has(e.layer)) continue
      const [r, g, b] = hexToRgb(palette[e.color] || palette[7])
      pdf.setDrawColor(r, g, b)
      pdf.setFillColor(r, g, b)
      pdf.setTextColor(r, g, b)

      if (e.type === 'LINE' && e.x1 !== undefined && e.y1 !== undefined && e.x2 !== undefined && e.y2 !== undefined) {
        if (e.ltype === 'DASHED') pdf.setLineDashPattern([1.2, 0.9], 0)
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
        const ptSize = Math.max(3.6, Math.min(16, e.h * scale * 2.83465))
        const rawX = e.hAlign ? (e.x2 ?? e.x1 ?? 0) : (e.x1 ?? 0)
        const rawY = e.hAlign ? (e.y2 ?? e.y1 ?? 0) : (e.y1 ?? 0)
        pdf.setFontSize(ptSize)
        const cleanStr = e.str.replace(/%%p/gi, '±').replace(/%%d/gi, '°').replace(/%%c/gi, 'Ø')
        pdf.text(cleanStr, tx(rawX), ty(rawY), {
          align: e.hAlign === 1 ? 'center' : e.hAlign === 2 ? 'right' : 'left',
          baseline: 'middle',
          angle: e.a1 || 0,
        })
      }
    }
  })

  return pdf
}

export function downloadCadPdf(sheets: CadPdfSheetInput[], fileNameBase: string, options?: CadPdfExportOptions): void {
  if (!sheets.length) return
  const pdf = buildCadPdfDocument(sheets, options)
  const safeName = (fileNameBase || 'Myriad_Layout').replace(/[^a-zA-Z0-9_-]/g, '_')
  pdf.save(`${safeName}.pdf`)
}
