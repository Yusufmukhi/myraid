import jsPDF from 'jspdf'
import { SheetData, Workbook } from './engine'
import { withScaledWorkbookOverrides } from './excelExport'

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

function extractShearingGridFromSheetData(
  entry: EvaluatedShearingSystemInput,
  meta?: ShearingPdfMeta,
): {
  title: string
  orderNo: string
  dateStr: string
  compValue: string
  compLabel: string
  bodyColor: string
  trolleyColor: string
  driveColor: string
  modelSummaryStr: string
  setsQty: number
  modelRows: Array<[string, string, string, string, string]>
  bodyRows: Array<{ cells: string[]; sectionStart?: boolean; highlight?: boolean }>
  trolleyRows: Array<{ cells: string[]; sectionStart?: boolean }>
} {
  const rawCells: any = entry.sheet?.cells || []
  const get = (r: number, c: number): unknown => {
    if (Array.isArray(rawCells)) {
      return rawCells[r]?.[c] ?? null
    }
    const colChar = String.fromCharCode(65 + c)
    return rawCells[`${colChar}${r + 1}`]?.v ?? null
  }

  const orderNo = String(meta?.orderNo || fmtCell(get(0, 7)) || '').trim()
  const dateStr = fmtCell(get(1, 7)) || getTodayDdMmYyyy()
  const compLabel = fmtCell(get(2, 7)) || 'COMPARTMENT'
  const compValue = fmtCell(get(2, 6))
  const bodyColor = String(meta?.bodyColor ?? fmtCell(get(3, 7))).trim()
  const trolleyColor = String(meta?.trolleyColor ?? fmtCell(get(4, 7))).trim()
  const driveColor = String(meta?.driveColor ?? fmtCell(get(5, 7))).trim()
  const setsQty = Math.max(1, Number(entry.setsQty || get(5, 4)) || 1)
  const modelSummaryStr = entry.modelSummaryStr || fmtCell(get(5, 1)) || '1 SYSTEM'

  const modelRows: Array<[string, string, string, string, string]> = []
  for (let r = 0; r <= 4; r++) {
    modelRows.push([
      fmtCell(get(r, 1)),
      fmtCell(get(r, 2)),
      fmtCell(get(r, 3)),
      fmtCell(get(r, 4)),
      fmtCell(get(r, 5)),
    ])
  }

  const boxVal = Number(get(31, 7) ?? 0)
  const hasBox = entry.hasBoxStiffener ?? (Number.isFinite(boxVal) && boxVal > 0)
  const shelfF = Number(get(44, 5) ?? 0)
  const shelfH = Number(get(44, 7) ?? 0)
  const hasShelf = entry.hasShelfStiffener ?? ((Number.isFinite(shelfF) && shelfF > 0) || (Number.isFinite(shelfH) && shelfH > 0))
  const doorVal = Number(get(53, 7) ?? 0)
  const hasDoor = entry.hasDoorStiffener ?? (Number.isFinite(doorVal) && doorVal > 0)

  const bodyRows: Array<{ cells: string[]; sectionStart?: boolean; highlight?: boolean }> = []
  let pendingSectionBreak = false
  for (let r = 7; r <= 54; r++) {
    if (r === 31 && !hasBox) continue
    if (r === 44 && !hasShelf) continue
    if (r === 53 && !hasDoor) continue
    const rawA = get(r, 0)
    if (typeof rawA === 'string' && /^-{5,}$/.test(rawA.trim())) {
      pendingSectionBreak = true
      continue
    }
    const vals = [0, 1, 2, 3, 5, 6, 7].map((c) => {
      if ((r === 47 || r === 48) && c === 6) return 'SET'
      if ((r === 47 || r === 48) && c === 7) return fmtCell(get(r, c) || setsQty)
      return fmtCell(get(r, c))
    })
    if (vals.every((v) => !v)) continue
    bodyRows.push({
      cells: vals,
      sectionStart: pendingSectionBreak || Boolean(vals[0]),
      highlight: r >= 46 && r <= 49,
    })
    pendingSectionBreak = false
  }

  const trolleyRows: Array<{ cells: string[]; sectionStart?: boolean }> = []
  let pendingTrolleyBreak = false
  for (let r = 62; r <= 79; r++) {
    const rawA = get(r, 0)
    if (typeof rawA === 'string' && /^-{5,}$/.test(rawA.trim())) {
      pendingTrolleyBreak = true
      continue
    }
    const vals = [0, 1, 2, 3, 5, 6, 7].map((c) => fmtCell(get(r, c)))
    if (vals.every((v) => !v)) continue
    trolleyRows.push({
      cells: vals,
      sectionStart: pendingTrolleyBreak || Boolean(vals[0]),
    })
    pendingTrolleyBreak = false
  }

  return {
    title: entry.name || 'SYSTEM A',
    orderNo,
    dateStr,
    compValue,
    compLabel,
    bodyColor,
    trolleyColor,
    driveColor,
    modelSummaryStr,
    setsQty,
    modelRows,
    bodyRows,
    trolleyRows,
  }
}

function renderSystemsToPdfDoc(
  parsedSystems: Array<ReturnType<typeof extractShearingGridFromSheetData>>,
  filename: string,
) {
  const pdf = new jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a4' })
  const margin = 8
  const pageW = 210
  const pageH = 297
  const usableW = pageW - margin * 2 // 194mm

  parsedSystems.forEach((sys, sysIdx) => {
    if (sysIdx > 0) pdf.addPage()

    let y = margin

    // Title Banner
    pdf.setFillColor(15, 23, 42)
    pdf.rect(margin, y, usableW, 7.5, 'F')
    pdf.setTextColor(255, 255, 255)
    pdf.setFont('helvetica', 'bold')
    pdf.setFontSize(10.5)
    pdf.text(`SHEARING SHEET — ${sys.title.toUpperCase()}`, margin + 3, y + 5.1)
    pdf.setFontSize(9)
    pdf.text(
      `Order: ${sys.orderNo || '—'}   |   Date: ${sys.dateStr}`,
      pageW - margin - 3,
      y + 5.1,
      { align: 'right' },
    )
    y += 9

    // Header Grid: Left Model Summary (DFMU..DFMU-D), Right Order/Color Box
    const leftW = 94
    const rightX = margin + leftW + 3
    const rightW = usableW - leftW - 3
    const hdrRowH = 4.2

    // Left table header
    const mCols = [22, 18, 18, 18, 18]
    const mHeaders = ['Model', 'L', 'D', 'H', 'Qty']
    pdf.setFillColor(241, 245, 249)
    pdf.rect(margin, y, leftW, hdrRowH, 'FD')
    pdf.setTextColor(15, 23, 42)
    pdf.setFont('helvetica', 'bold')
    pdf.setFontSize(7.5)
    let cx = margin
    mHeaders.forEach((h, i) => {
      pdf.rect(cx, y, mCols[i], hdrRowH)
      pdf.text(h, cx + mCols[i] / 2, y + 2.9, { align: 'center' })
      cx += mCols[i]
    })

    // Left rows R1..R5
    pdf.setFont('helvetica', 'normal')
    sys.modelRows.forEach((rowVals, ri) => {
      const ry = y + (ri + 1) * hdrRowH
      let rx = margin
      const hasQty = Number(rowVals[4]) > 0
      if (hasQty) {
        pdf.setFillColor(254, 249, 195)
        pdf.rect(margin, ry, leftW, hdrRowH, 'F')
      }
      rowVals.forEach((val, ci) => {
        pdf.setDrawColor(203, 213, 225)
        pdf.rect(rx, ry, mCols[ci], hdrRowH)
        pdf.setFont('helvetica', ci === 0 || ci === 4 ? 'bold' : 'normal')
        pdf.setTextColor(15, 23, 42)
        pdf.text(val || '—', rx + mCols[ci] / 2, ry + 2.9, { align: 'center' })
        rx += mCols[ci]
      })
    })

    // Right Order / Colors Box (6 rows alongside header + R1..R5)
    const rightMeta: Array<[string, string]> = [
      ['Order No', sys.orderNo || '—'],
      ['Date', sys.dateStr || '—'],
      [sys.compLabel || 'Compartment', sys.compValue || '—'],
      ['Body Color', sys.bodyColor || '—'],
      ['Trolley Color', sys.trolleyColor || '—'],
      ['Drive Color', sys.driveColor || '—'],
    ]
    const rLabelW = 30
    const rValW = rightW - rLabelW
    rightMeta.forEach(([k, v], ri) => {
      const ry = y + ri * hdrRowH
      pdf.setDrawColor(203, 213, 225)
      pdf.setFillColor(248, 250, 252)
      pdf.rect(rightX, ry, rLabelW, hdrRowH, 'FD')
      pdf.setFillColor(ri >= 3 && v !== '—' ? 239 : 255, ri >= 3 && v !== '—' ? 246 : 255, 255)
      pdf.rect(rightX + rLabelW, ry, rValW, hdrRowH, 'FD')
      pdf.setFont('helvetica', 'bold')
      pdf.setFontSize(7.5)
      pdf.setTextColor(71, 85, 105)
      pdf.text(k, rightX + 2, ry + 2.9)
      pdf.setFont('helvetica', 'bold')
      pdf.setTextColor(15, 23, 42)
      pdf.text(v.slice(0, 34), rightX + rLabelW + 2, ry + 2.9)
    })

    y += 6 * hdrRowH + 1.5

    // System Summary Strip
    pdf.setFillColor(226, 232, 240)
    pdf.setDrawColor(148, 163, 184)
    pdf.rect(margin, y, usableW, 5, 'FD')
    pdf.setFont('helvetica', 'bold')
    pdf.setFontSize(8.2)
    pdf.setTextColor(15, 23, 42)
    pdf.text(`SYSTEM: ${sys.modelSummaryStr}`, margin + 3, y + 3.5)
    pdf.text(`${sys.setsQty} ${sys.setsQty > 1 ? 'SETS' : 'SET'}`, pageW - margin - 3, y + 3.5, { align: 'right' })
    y += 6

    // Main Shearing Table Column Layout
    // [Part(A), Type(B), Size1(C), Size2(D), Thk(F), Unit(G), Qty(H)] => sums to 194mm
    const tCols = [34, 24, 26, 26, 22, 16, 46]
    const tHeaders = ['Part', 'Model / Side', 'Dim 1', 'Dim 2', 'Thk / Spec', 'Unit', 'Qty (Pcs)']

    const drawTableHeader = (currY: number, titleOverride?: string): number => {
      if (titleOverride) {
        pdf.setFillColor(30, 41, 59)
        pdf.rect(margin, currY, usableW, 4.6, 'F')
        pdf.setFont('helvetica', 'bold')
        pdf.setFontSize(8)
        pdf.setTextColor(255, 255, 255)
        pdf.text(titleOverride, margin + 3, currY + 3.2)
        currY += 4.6
      }
      pdf.setFillColor(241, 245, 249)
      pdf.setDrawColor(148, 163, 184)
      let tx = margin
      pdf.setFont('helvetica', 'bold')
      pdf.setFontSize(7.4)
      pdf.setTextColor(15, 23, 42)
      tHeaders.forEach((h, i) => {
        pdf.rect(tx, currY, tCols[i], 4.2, 'FD')
        pdf.text(h, tx + tCols[i] / 2, currY + 2.9, { align: 'center' })
        tx += tCols[i]
      })
      return currY + 4.2
    }

    const rowH = 3.75
    const drawCuttingRows = (
      rows: Array<{ cells: string[]; sectionStart?: boolean; highlight?: boolean }>,
      startY: number,
      sectionBanner?: string,
    ): number => {
      let currY = drawTableHeader(startY, sectionBanner)
      rows.forEach((rObj) => {
        if (currY + rowH > pageH - margin) {
          pdf.addPage()
          currY = drawTableHeader(margin, `${sys.title.toUpperCase()} (Cont.)`)
        }
        if (rObj.highlight) {
          pdf.setFillColor(248, 250, 252)
          pdf.rect(margin, currY, usableW, rowH, 'F')
        }
        let tx = margin
        rObj.cells.forEach((val, ci) => {
          pdf.setDrawColor(226, 232, 240)
          pdf.rect(tx, currY, tCols[ci], rowH)
          if (rObj.sectionStart) {
            pdf.setDrawColor(100, 116, 139)
            pdf.line(tx, currY, tx + tCols[ci], currY)
          }
          pdf.setFont('helvetica', ci === 0 || ci === 6 ? 'bold' : 'normal')
          pdf.setFontSize(7.3)
          pdf.setTextColor(ci === 6 && Number(val) === 0 ? 148 : 15, ci === 6 && Number(val) === 0 ? 163 : 23, ci === 6 && Number(val) === 0 ? 184 : 42)
          const align = ci === 0 || ci === 1 ? 'left' : 'center'
          const xPos = align === 'left' ? tx + 2 : tx + tCols[ci] / 2
          pdf.text((val || '').slice(0, 24), xPos, currY + 2.65, { align })
          tx += tCols[ci]
        })
        currY += rowH
      })
      return currY
    }

    y = drawCuttingRows(sys.bodyRows, y)

    if (sys.trolleyRows.length > 0) {
      y += 2.5
      if (y + 20 > pageH - margin) {
        pdf.addPage()
        y = margin
      }
      y = drawCuttingRows(sys.trolleyRows, y, `TROLLY — ${sys.modelSummaryStr} (${sys.setsQty} ${sys.setsQty > 1 ? 'SETS' : 'SET'})`)
    }
  })

  pdf.save(filename)
}

/**
 * Exports evaluated Shearing Size sheet(s) as a crisp multi-page A4 PDF (safe for Admin, Staff & Floor Operators).
 */
export function exportShearingSizePDF(
  systemsPayload: EvaluatedShearingSystemInput[],
  filename: string,
  meta?: ShearingPdfMeta,
) {
  const parsed = systemsPayload.map((entry) => extractShearingGridFromSheetData(entry, meta))
  renderSystemsToPdfDoc(parsed, filename)
}

/**
 * Fallback: evaluates a loaded full Workbook (Admin/Owner) and downloads Shearing Size PDF.
 */
export function exportShearingSizePDFFromWorkbook(
  wb: Workbook,
  systemsData: Array<{ name?: string; quantity?: number; overrides?: Record<string, any>; formulaOverrides?: Record<string, string> }>,
  filename: string,
  meta?: ShearingPdfMeta,
) {
  const wbKeys = Array.from(wb.sheets.keys())
  const shKey = wbKeys.find((k) => /^shearing\b/i.test(k) && /\bsize$/i.test(k))
  if (!shKey) {
    throw new Error('Shearing worksheet is not loaded yet.')
  }
  const shSheet = wb.sheets.get(shKey)!
  const list = systemsData.length > 0 ? systemsData : [{ name: 'SYSTEM A', quantity: 1, overrides: wb.getOverrides(), formulaOverrides: wb.getFormulaOverrides() }]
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
        const rawShelf = Number(wb.value('Total cal', 2, 9) ?? 0)
        const hasShelf = Number.isFinite(rawShelf) && rawShelf > 0
        const hasBox = Number(wb.value(shKey, 31, 7) ?? 0) > 0
        const hasDoor = Number(wb.value(shKey, 53, 7) ?? 0) > 0
        const cells: Array<Array<string | number | null>> = []
        for (let r = 0; r < shSheet.rows; r++) {
          const rowArr: Array<string | number | null> = []
          for (let c = 0; c < shSheet.cols; c++) {
            const v = wb.value(shKey, r, c)
            if (typeof v === 'number' || typeof v === 'string') rowArr.push(v)
            else if (typeof v === 'boolean') rowArr.push(String(v))
            else {
              const rawCell = wb.raw(shKey, r, c)
              rowArr.push(typeof rawCell === 'number' ? rawCell : (typeof rawCell === 'string' && !rawCell.startsWith('=') ? rawCell : null))
            }
          }
          cells.push(rowArr)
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
        })
      })
    })
  } finally {
    wb.setOverrides(origOv)
    wb.setFormulaOverrides(origFo)
  }

  exportShearingSizePDF(evaluatedInputs, filename, meta)
}
