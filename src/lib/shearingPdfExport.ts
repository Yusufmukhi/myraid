import { jsPDF } from 'jspdf'
import { SheetData, Workbook } from './engine'
import { withScaledWorkbookOverrides } from './excelExport'
import { getSheetMeta } from './excelStyles'

export interface ShearingPdfMeta {
  orderNo?: string
  bodyColor?: string
  trolleyColor?: string
  driveColor?: string
}

export interface EvaluatedShearingSystemInput {
  name: string
  setsQty: number
  modelSummaryStr: string
  hasBoxStiffener?: boolean
  hasShelfStiffener?: boolean
  hasDoorStiffener?: boolean
  sheet: SheetData
  hardwareSheet?: SheetData
}

function fmtCell(v: unknown): string {
  if (v === null || v === undefined || v === '') return ''
  if (typeof v === 'number') {
    if (!Number.isFinite(v)) return ''
    if (Math.abs(v - Math.round(v)) < 1e-6) return String(Math.round(v))
    return String(Number(v.toFixed(2)))
  }
  const s = String(v).trim()
  if (/^-{5,}$/.test(s)) return ''
  return s
}

function getTodayDdMmYyyy(): string {
  const now = new Date()
  const dd = String(now.getDate()).padStart(2, '0')
  const mm = String(now.getMonth() + 1).padStart(2, '0')
  return `${dd}-${mm}-${now.getFullYear()}`
}

function hexToRgb(hex?: string | null): [number, number, number] | null {
  if (!hex || typeof hex !== 'string') return null
  const clean = hex.replace(/^#/, '').trim()
  if (!/^[0-9a-fA-F]{6}$/.test(clean)) return null
  const n = parseInt(clean, 16)
  return [(n >> 16) & 255, (n >> 8) & 255, n & 255]
}

const TROLLEY_START_ROW = 55

type ShearingPageSection = 'body' | 'trolley'

function resolveSystemDisplay(entryName: string | undefined, sysIdx: number, totalSystems: number) {
  const letter = String.fromCharCode(65 + sysIdx)
  const raw = String(entryName || '').trim()
  const defaultTag = `SYSTEM ${letter}`
  if (!raw) {
    return { shortCell: totalSystems > 1 ? defaultTag : 'SYSTEM', badge: totalSystems > 1 ? defaultTag : '' }
  }
  const upper = raw.toUpperCase()
  if (/^SYSTEM\s+[A-Z0-9]+(\b|$)/.test(upper)) {
    return { shortCell: defaultTag, badge: upper }
  }
  if (totalSystems > 1) {
    return {
      shortCell: defaultTag,
      badge: /^system$/i.test(raw) ? defaultTag : `${defaultTag} — ${raw}`,
    }
  }
  return {
    shortCell: upper.length <= 14 ? upper : 'SYSTEM',
    badge: raw,
  }
}

function renderExactShearingGridPage(
  pdf: jsPDF,
  entry: EvaluatedShearingSystemInput,
  meta: ShearingPdfMeta | undefined,
  pageIndex: number,
  section: ShearingPageSection,
  sysIdx: number,
  totalSystems: number,
) {
  if (pageIndex > 0) pdf.addPage()

  const sheetName = entry.sheet?.name || 'Shearing'
  const sheetMeta = getSheetMeta(sheetName)
  const rawCells: any = entry.sheet?.cells || []
  const sheetStyles: Record<string, any> = {
    ...((entry.sheet as any)?.styles || {}),
    ...(sheetMeta?.styles || {}),
  }

  const getRaw = (r: number, c: number): unknown => {
    if (Array.isArray(rawCells)) return rawCells[r]?.[c] ?? null
    const ref = `${String.fromCharCode(65 + c)}${r + 1}`
    return rawCells[ref]?.v ?? null
  }

  const setsQty = Math.max(1, Number(entry.setsQty || getRaw(5, 4)) || 1)
  const setsUnitLabel = setsQty > 1 ? 'SETS' : 'SET'
  const modelSummaryStr = entry.modelSummaryStr || fmtCell(getRaw(5, 1)) || '1 SYSTEM'
  const orderNo = String(meta?.orderNo || fmtCell(getRaw(0, 7)) || '').trim()
  const dateStr = fmtCell(getRaw(1, 7)) || getTodayDdMmYyyy()
  const bodyColor = String(meta?.bodyColor ?? fmtCell(getRaw(3, 7))).trim()
  const trolleyColor = String(meta?.trolleyColor ?? fmtCell(getRaw(4, 7))).trim()
  const driveColor = String(meta?.driveColor ?? fmtCell(getRaw(5, 7))).trim()
  const sysDisplay = resolveSystemDisplay(entry.name, sysIdx, totalSystems)
  const isMultiSys = totalSystems > 1

  const boxVal = Number(getRaw(31, 7) ?? 0)
  const hasBox = entry.hasBoxStiffener ?? (Boolean(getRaw(31, 0)) && Number.isFinite(boxVal) && boxVal > 0)
  const shelfF = Number(getRaw(44, 5) ?? 0)
  const shelfH = Number(getRaw(44, 7) ?? 0)
  const hasShelf =
    entry.hasShelfStiffener ??
    (Boolean(getRaw(44, 0)) && ((Number.isFinite(shelfF) && shelfF > 0) || (Number.isFinite(shelfH) && shelfH > 0)))
  const doorVal = Number(getRaw(53, 7) ?? 0)
  const hasDoor =
    entry.hasDoorStiffener ??
    (Boolean(getRaw(53, 0) || getRaw(53, 1)) && Number.isFinite(doorVal) && doorVal > 0)

  // Column widths A..H matching exact Excel col proportions (G slightly widened for DRIVE COVER label, H widened for color text)
  const baseColWch = [14, 10.78, 9.11, 9.56, 9.11, 9.11, 6.23, 16.78]
  for (let c = 0; c < 8; c++) {
    const metaW = Number((sheetMeta?.cols?.[c] as any)?.wch)
    if (Number.isFinite(metaW) && metaW > 0) baseColWch[c] = metaW
  }
  baseColWch[6] = Math.max(baseColWch[6], 11.5)
  baseColWch[7] = Math.max(baseColWch[7], 25)
  const totalWch = baseColWch.reduce((a, b) => a + b, 0)

  const pageW = 210
  const pageH = 297
  const marginX = 7
  const marginY = 6
  const usableW = pageW - marginX * 2 // 196mm
  const colWidthsMm = baseColWch.map((w) => (w / totalWch) * usableW)
  const colXMm: number[] = []
  let accX = marginX
  for (let c = 0; c < 8; c++) {
    colXMm.push(accX)
    accX += colWidthsMm[c]
  }

  // Exact cell value resolver matching Excel grid (Body A1:H55 on page 1, Trolley A56:H80 on page 2)
  const getDisplay = (r: number, c: number): string => {
    if ((r === 0 || r === 55) && c === 7) return orderNo
    if ((r === 1 || r === 56) && c === 7) return dateStr
    if (r === 3 && c === 7) return bodyColor
    if (r === 4 && c === 7) return trolleyColor
    if (r === 5 && c === 7) return driveColor
    if (r === 58 && c === 6 && trolleyColor) return fmtCell(getRaw(r, c)) || 'TROLLY'
    if (r === 58 && c === 7 && trolleyColor) return fmtCell(getRaw(r, c)) || trolleyColor
    if ((r === 5 || r === 61) && c === 0) return sysDisplay.shortCell
    if (r === 60 && c === 0) {
      const baseTrolleyTitle = fmtCell(getRaw(60, 0)) || 'TROLLY'
      return isMultiSys ? `${baseTrolleyTitle} — ${sysDisplay.shortCell}` : baseTrolleyTitle
    }
    if ((r === 5 || r === 61) && c === 1) return modelSummaryStr
    if ((r === 5 || r === 61) && (c === 2 || c === 3)) return ''
    if ((r === 5 || r === 61) && c === 4) return String(setsQty)
    if ((r === 5 || r === 61) && c === 5) return setsUnitLabel
    if ((r === 47 || r === 48) && c === 7) return String(setsQty)
    if ((r === 47 || r === 48) && c === 6) return fmtCell(getRaw(r, c)) || 'SET'
    return fmtCell(getRaw(r, c))
  }

  // Render Body/Sheets (rows 0..54) on first page and Trolley (rows 55..79) on separate page
  const totalSheetRows = Math.min(80, Number(entry.sheet?.rows) || 80)
  const startRow = section === 'body' ? 0 : TROLLEY_START_ROW
  const endRow = section === 'body' ? Math.min(TROLLEY_START_ROW, totalSheetRows) : totalSheetRows
  const visibleRows: Array<{ r: number; isDivider: boolean; hMm: number }> = []
  for (let r = startRow; r < endRow; r++) {
    if (r === 31 && !hasBox) continue
    if (r === 44 && !hasShelf) continue
    if (r === 53 && !hasDoor) continue
    const rawA = getRaw(r, 0)
    const isDivider = typeof rawA === 'string' && /^-{5,}$/.test(rawA.trim())
    const hMm = isDivider
      ? 2.0
      : section === 'trolley'
        ? (r === 60 ? 5.8 : r === 55 || r === 56 ? 5.2 : 4.9)
        : 4.35
    visibleRows.push({ r, isDivider, hMm })
  }

  let curY = marginY
  // Show unmistakable System A / B / C banner at top whenever an order has multiple systems
  if (isMultiSys || section === 'trolley') {
    const bannerH = 5.4
    pdf.setFillColor(15, 23, 42)
    pdf.roundedRect(marginX, curY, usableW, bannerH, 1, 1, 'F')
    pdf.setTextColor(255, 255, 255)
    pdf.setFont('helvetica', 'bold')
    pdf.setFontSize(8.2)
    const sectionLabel = section === 'trolley' ? 'Trolley' : 'Body & Sheet'
    const leftText = isMultiSys
      ? `${sysDisplay.badge || sysDisplay.shortCell}  (${sysIdx + 1} of ${totalSystems})  —  ${sectionLabel}`
      : `${sysDisplay.badge || sysDisplay.shortCell}  —  ${sectionLabel}`
    pdf.text(leftText, marginX + 2.5, curY + 3.7)
    if (orderNo) {
      pdf.setFont('helvetica', 'normal')
      pdf.setFontSize(7.6)
      pdf.text(`Order: ${orderNo}`, marginX + usableW - 2.5, curY + 3.7, { align: 'right' })
    }
    curY += bannerH + 1.8
  }

  // Scale row heights smoothly if total exceeds remaining A4 height
  const totalH = visibleRows.reduce((s, x) => s + x.hMm, 0)
  const maxUsableH = pageH - curY - marginY
  const scaleY = totalH > maxUsableH ? maxUsableH / totalH : 1

  // Exact horizontal merges from Excel sheet: B6:D6 (r=5,c=1..3), A61:H61 (r=60,c=0..7), B62:D62 (r=61,c=1..3)
  const rowMerges: Record<number, Array<{ startC: number; endC: number }>> = {
    5: [{ startC: 1, endC: 3 }],
    60: [{ startC: 0, endC: 7 }],
    61: [{ startC: 1, endC: 3 }],
  }

  visibleRows.forEach(({ r, isDivider, hMm }) => {
    const rowH = hMm * scaleY
    if (isDivider) {
      pdf.setDrawColor(100, 116, 139)
      pdf.setLineWidth(0.25)
      pdf.line(marginX, curY + rowH * 0.5, marginX + usableW, curY + rowH * 0.5)
      curY += rowH
      return
    }

    const mergesForRow = rowMerges[r] || []
    const coveredByMerge = new Set<number>()
    const mergeSpanForStart = new Map<number, number>()
    for (const m of mergesForRow) {
      mergeSpanForStart.set(m.startC, m.endC)
      for (let mc = m.startC + 1; mc <= m.endC; mc++) coveredByMerge.add(mc)
    }

    for (let c = 0; c < 8; c++) {
      if (coveredByMerge.has(c)) continue
      const endC = mergeSpanForStart.get(c) ?? c
      const x = colXMm[c]
      let cellW = 0
      for (let k = c; k <= endC; k++) cellW += colWidthsMm[k]

      const ref = `${String.fromCharCode(65 + c)}${r + 1}`
      const st = sheetStyles[ref] || {}

      // Background fill (yellow on E6 & E62 sets qty, or any template fill)
      let fillRgb = hexToRgb(st?.fill?.fgColor?.rgb)
      if ((r === 5 || r === 61) && c === 4) fillRgb = [255, 255, 0]
      if (fillRgb && !(fillRgb[0] === 0 && fillRgb[1] === 0 && fillRgb[2] === 0)) {
        pdf.setFillColor(fillRgb[0], fillRgb[1], fillRgb[2])
        pdf.rect(x, curY, cellW, rowH, 'F')
      }

      // Standard light Excel gridline
      pdf.setDrawColor(212, 212, 216)
      pdf.setLineWidth(0.1)
      pdf.rect(x, curY, cellW, rowH)

      // Authentic Excel cell borders (checking start cell & end cell of merge)
      const endRef = `${String.fromCharCode(65 + endC)}${r + 1}`
      const endSt = sheetStyles[endRef] || st
      const drawEdge = (
        edgeSpec: any,
        x1: number,
        y1: number,
        x2: number,
        y2: number,
      ) => {
        if (!edgeSpec) return
        const rgb = hexToRgb(edgeSpec?.color?.rgb) || [0, 0, 0]
        pdf.setDrawColor(rgb[0], rgb[1], rgb[2])
        pdf.setLineWidth(edgeSpec.style === 'medium' || edgeSpec.style === 'thick' ? 0.42 : 0.2)
        pdf.line(x1, y1, x2, y2)
      }
      const isSystemBox = (r === 5 || r === 61) && c >= 1 && c <= 3
      const thinBlack = { style: 'thin', color: { rgb: '000000' } }
      drawEdge(st?.border?.top || (isSystemBox ? thinBlack : null), x, curY, x + cellW, curY)
      drawEdge(st?.border?.bottom || (isSystemBox ? thinBlack : null), x, curY + rowH, x + cellW, curY + rowH)
      drawEdge(st?.border?.left || (isSystemBox ? thinBlack : null), x, curY, x, curY + rowH)
      drawEdge(endSt?.border?.right || (isSystemBox ? thinBlack : null), x + cellW, curY, x + cellW, curY + rowH)

      // Cell text
      const txt = getDisplay(r, c)
      if (txt) {
        const fontRgb = hexToRgb(st?.font?.color?.rgb) || [0, 0, 0]
        pdf.setTextColor(fontRgb[0], fontRgb[1], fontRgb[2])
        const isBold =
          Boolean(st?.font?.bold) ||
          ((r === 5 || r === 61) && (c === 0 || c === 1 || c === 4 || c === 5)) ||
          r === 60 ||
          ((r === 1 || r === 56) && c === 7)
        pdf.setFont('helvetica', isBold ? 'bold' : 'normal')

        const rawSz = Number(st?.font?.sz) || 10
        let ptSz = rawSz * (section === 'trolley' ? 0.8 : 0.74)
        if (r === 5 || r === 61) ptSz = c === 1 ? 7.6 : 8.0
        if (r === 60) ptSz = 9.5
        ptSz = Math.max(6.2, Math.min(10.5, ptSz))
        pdf.setFontSize(ptSz)

        // Shrink slightly if single-line string is wider than column
        while (ptSz > 4.8 && pdf.getTextWidth(txt) > cellW - 1.4) {
          ptSz -= 0.4
          pdf.setFontSize(ptSz)
        }

        const horiz =
          st?.alignment?.horizontal === 'center' || (endC > c) || (r === 5 && c >= 4 && c <= 5) || (r === 61 && c >= 4 && c <= 5)
            ? 'center'
            : st?.alignment?.horizontal === 'right'
              ? 'right'
              : 'left'
        const tx = horiz === 'center' ? x + cellW / 2 : horiz === 'right' ? x + cellW - 1 : x + 1
        const ty = curY + rowH * 0.69
        pdf.text(txt, tx, ty, { align: horiz })
      }
    }

    curY += rowH
  })
}

export function buildShearingSizePDFDocument(
  systemsPayload: EvaluatedShearingSystemInput[],
  meta?: ShearingPdfMeta,
): jsPDF {
  const pdf = new jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a4' })
  let pageIndex = 0
  const totalSystems = systemsPayload.length
  systemsPayload.forEach((entry, sysIdx) => {
    renderExactShearingGridPage(pdf, entry, meta, pageIndex++, 'body', sysIdx, totalSystems)
    const totalSheetRows = Math.min(80, Number(entry.sheet?.rows) || 80)
    if (totalSheetRows > TROLLEY_START_ROW) {
      renderExactShearingGridPage(pdf, entry, meta, pageIndex++, 'trolley', sysIdx, totalSystems)
    }
  })
  return pdf
}

/**
 * Generates an A4 PDF Blob for the evaluated Shearing Size sheet(s) (Body & Trolley on separate pages).
 */
export function buildShearingSizePDFBlob(
  systemsPayload: EvaluatedShearingSystemInput[],
  meta?: ShearingPdfMeta,
): Blob {
  const pdf = buildShearingSizePDFDocument(systemsPayload, meta)
  return pdf.output('blob')
}

/**
 * Exports evaluated Shearing Size sheet(s) as an A4 PDF matching the exact Excel sheet grid (Body A1:H55 & Trolley A56:H80 on separate pages).
 */
export function exportShearingSizePDF(
  systemsPayload: EvaluatedShearingSystemInput[],
  filename: string,
  meta?: ShearingPdfMeta,
) {
  if (typeof window !== 'undefined' && typeof document !== 'undefined' && typeof Blob !== 'undefined') {
    const cleanName = filename.toLowerCase().endsWith('.pdf') ? filename : `${filename}.pdf`
    const blob = buildShearingSizePDFBlob(systemsPayload, meta)
    const url = URL.createObjectURL(blob)
    const link = document.createElement('a')
    link.href = url
    link.download = cleanName
    link.rel = 'noopener'
    document.body.appendChild(link)
    link.click()
    document.body.removeChild(link)
    setTimeout(() => URL.revokeObjectURL(url), 15000)
    return
  }
  const pdf = buildShearingSizePDFDocument(systemsPayload, meta)
  pdf.save(filename)
}

/**
 * Builds evaluated Shearing Size inputs from a loaded full Workbook (Admin/Owner).
 */
export function prepareShearingSizeInputsFromWorkbook(
  wb: Workbook,
  systemsData: Array<{ name?: string; quantity?: number; overrides?: Record<string, any>; formulaOverrides?: Record<string, string> }>,
): EvaluatedShearingSystemInput[] {
  const wbKeys = Array.from(wb.sheets.keys())
  const shKey = wbKeys.find((k) => /^shearing\b/i.test(k) && /\bsize$/i.test(k))
  const hwKey = wbKeys.find((k) => /^hardware\b/i.test(k) && /\blist$/i.test(k))
  const hwSheetDef = hwKey ? wb.sheets.get(hwKey) : undefined
  if (!shKey) {
    throw new Error('Shearing worksheet is not loaded yet.')
  }
  const shSheet = wb.sheets.get(shKey)!
  const list =
    systemsData.length > 0
      ? systemsData
      : [{ name: 'SYSTEM A', quantity: 1, overrides: wb.getOverrides(), formulaOverrides: wb.getFormulaOverrides() }]
  const origOv = wb.getOverrides()
  const origFo = wb.getFormulaOverrides()
  const evaluatedInputs: EvaluatedShearingSystemInput[] = []

  try {
    list.forEach((sys, idx) => {
      const sysLabel = (sys.name || `SYSTEM ${String.fromCharCode(65 + idx)}`).trim()
      const setsQty = Math.max(1, Number(sys.quantity) || 1)
      wb.setOverrides(sys.overrides || origOv)
      if (sys.formulaOverrides) wb.setFormulaOverrides(sys.formulaOverrides)

      const qtyRows = [3, 7, 11, 15, 19]
      const counts = qtyRows.map((row) => Number(wb.value('Total cal', row, 6) ?? wb.raw('Total cal', row, 6)) || 0)
      const parts: string[] = []
      if (counts[0] > 0) parts.push(`${Math.round(counts[0])} DFMU`)
      if (counts[2] > 0) parts.push(`${Math.round(counts[2])} SFFU`)
      if (counts[1] > 0) parts.push(`${Math.round(counts[1])} SFMU`)
      if (counts[3] > 0) parts.push(`${Math.round(counts[3])} DFFU`)
      if (counts[4] > 0) parts.push(`${Math.round(counts[4])} DFMU-D`)
      const modelSummaryStr = parts.length > 0 ? parts.join(' + ') : '1 SYSTEM'

      withScaledWorkbookOverrides(wb, setsQty, undefined, 0, 0, () => {
        const modelStiffPairs: Array<[number, number]> = [[3, 2], [7, 6], [11, 10], [15, 14], [19, 18]]
        const anyQtyPositive = modelStiffPairs.some(([qRow]) => Number(wb.value('Total cal', qRow, 6) ?? 0) > 0)
        const hasShelf = anyQtyPositive
          ? modelStiffPairs.some(([qRow, sRow]) => {
              const mQty = Number(wb.value('Total cal', qRow, 6) ?? 0)
              const mStiff = Number(wb.value('Total cal', sRow, 9) ?? 0)
              return mQty > 0 && Number.isFinite(mStiff) && mStiff > 0
            })
          : Number(wb.value('Total cal', 2, 9) ?? 0) > 0
        const boxQty = Number(wb.value(shKey, 31, 7) ?? 0)
        const boxGauge = Number(wb.value(shKey, 31, 5) ?? 1)
        const hasBox = Number.isFinite(boxQty) && boxQty > 0 && (!Number.isFinite(boxGauge) || boxGauge > 0)
        const doorQty = Number(wb.value(shKey, 53, 7) ?? 0)
        const doorGauge = Number(wb.value(shKey, 53, 5) ?? 1)
        const hasDoor = Number.isFinite(doorQty) && doorQty > 0 && (!Number.isFinite(doorGauge) || doorGauge > 0)
        const cells: Array<Array<string | number | null>> = []
        for (let r = 0; r < shSheet.rows; r++) {
          const rowArr: Array<string | number | null> = []
          for (let c = 0; c < shSheet.cols; c++) {
            if (r === 31 && c <= 7 && !hasBox) { rowArr.push(null); continue }
            if (r === 44 && c <= 7 && !hasShelf) { rowArr.push(null); continue }
            if (r === 53 && c <= 7 && !hasDoor) { rowArr.push(null); continue }
            const v = wb.value(shKey, r, c)
            if (typeof v === 'number' || typeof v === 'string') rowArr.push(v)
            else if (typeof v === 'boolean') rowArr.push(String(v))
            else {
              const rawCell = wb.raw(shKey, r, c)
              rowArr.push(typeof rawCell === 'number' ? rawCell : typeof rawCell === 'string' && !rawCell.startsWith('=') ? rawCell : null)
            }
          }
          cells.push(rowArr)
        }
        let hardwareSheet: SheetData | undefined
        if (hwKey && hwSheetDef) {
          const hwCells: Array<Array<string | number | null>> = []
          for (let r = 0; r < hwSheetDef.rows; r++) {
            const rowArr: Array<string | number | null> = []
            for (let c = 0; c < hwSheetDef.cols; c++) {
              const hv = wb.value(hwKey, r, c)
              if (typeof hv === 'number' || typeof hv === 'string') rowArr.push(hv)
              else if (typeof hv === 'boolean') rowArr.push(String(hv))
              else {
                const rawHw = wb.raw(hwKey, r, c)
                rowArr.push(typeof rawHw === 'number' || (typeof rawHw === 'string' && !rawHw.startsWith('=')) ? rawHw : null)
              }
            }
            hwCells.push(rowArr)
          }
          hardwareSheet = {
            name: hwKey,
            rows: hwSheetDef.rows,
            cols: hwSheetDef.cols,
            cells: hwCells,
            styles: hwSheetDef.styles,
            merges: hwSheetDef.merges,
          }
        }
        evaluatedInputs.push({
          name: sysLabel,
          setsQty,
          modelSummaryStr,
          hasBoxStiffener: hasBox,
          hasShelfStiffener: hasShelf,
          hasDoorStiffener: hasDoor,
          sheet: {
            name: shKey,
            rows: shSheet.rows,
            cols: shSheet.cols,
            cells,
            styles: shSheet.styles,
            merges: shSheet.merges,
          },
          ...(hardwareSheet ? { hardwareSheet } : {}),
        })
      })
    })
  } finally {
    wb.setOverrides(origOv)
    wb.setFormulaOverrides(origFo)
  }

  return evaluatedInputs
}

/**
 * Fallback: evaluates a loaded full Workbook (Admin/Owner) and downloads exact-format Shearing Size PDF.
 */
export function exportShearingSizePDFFromWorkbook(
  wb: Workbook,
  systemsData: Array<{ name?: string; quantity?: number; overrides?: Record<string, any>; formulaOverrides?: Record<string, string> }>,
  filename: string,
  meta?: ShearingPdfMeta,
) {
  const evaluatedInputs = prepareShearingSizeInputsFromWorkbook(wb, systemsData)
  exportShearingSizePDF(evaluatedInputs, filename, meta)
}
