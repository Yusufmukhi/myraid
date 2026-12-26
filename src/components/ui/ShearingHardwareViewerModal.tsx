import React, { useEffect, useState } from 'react'
import { SheetData } from '../../lib/engine'
import { EvaluatedShearingSystemInput, ShearingPdfMeta } from '../../lib/shearingPdfExport'

export interface ShearingHardwareViewerData {
  orderTag: string
  meta: ShearingPdfMeta
  systems: EvaluatedShearingSystemInput[]
  onDownloadPdf?: () => void
  onDownloadHw?: (() => void) | null
}

interface Props {
  data: ShearingHardwareViewerData | null
  onClose: () => void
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

function getRawSheetCell(sheet: SheetData | undefined, r: number, c: number): unknown {
  if (!sheet) return null
  const cells: any = sheet.cells || []
  if (Array.isArray(cells)) return cells[r]?.[c] ?? null
  const ref = `${String.fromCharCode(65 + c)}${r + 1}`
  return cells[ref]?.v ?? null
}

function resolveSystemTitle(entryName: string | undefined, sysIdx: number, totalSystems: number) {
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

export const ShearingHardwareViewerModal: React.FC<Props> = ({ data, onClose }) => {
  const [sysIdx, setSysIdx] = useState(0)
  const [sheetTab, setSheetTab] = useState<'shearing' | 'hardware'>('shearing')
  const [shearingPart, setShearingPart] = useState<'all' | 'body' | 'trolley'>('all')

  useEffect(() => {
    setSysIdx(0)
    setSheetTab('shearing')
    setShearingPart('all')
  }, [data?.orderTag])

  if (!data || !Array.isArray(data.systems) || data.systems.length === 0) return null

  const safeIdx = Math.min(sysIdx, data.systems.length - 1)
  const entry = data.systems[safeIdx]
  const totalSystems = data.systems.length
  const isMultiSys = totalSystems > 1
  const sysDisplay = resolveSystemTitle(entry.name, safeIdx, totalSystems)

  const getShRaw = (r: number, c: number) => getRawSheetCell(entry.sheet, r, c)
  const setsQty = Math.max(1, Number(entry.setsQty || getShRaw(5, 4)) || 1)
  const setsUnitLabel = setsQty > 1 ? 'SETS' : 'SET'
  const modelSummaryStr = entry.modelSummaryStr || fmtCell(getShRaw(5, 1)) || '1 SYSTEM'
  const orderNo = String(data.meta?.orderNo || fmtCell(getShRaw(0, 7)) || '').trim()
  const dateStr = fmtCell(getShRaw(1, 7)) || getTodayDdMmYyyy()
  const bodyColor = String(data.meta?.bodyColor ?? fmtCell(getShRaw(3, 7))).trim()
  const trolleyColor = String(data.meta?.trolleyColor ?? fmtCell(getShRaw(4, 7))).trim()
  const driveColor = String(data.meta?.driveColor ?? fmtCell(getShRaw(5, 7))).trim()

  const boxVal = Number(getShRaw(31, 7) ?? 0)
  const hasBox = entry.hasBoxStiffener ?? (Boolean(getShRaw(31, 0)) && Number.isFinite(boxVal) && boxVal > 0)
  const shelfF = Number(getShRaw(44, 5) ?? 0)
  const shelfH = Number(getShRaw(44, 7) ?? 0)
  const hasShelf =
    entry.hasShelfStiffener ??
    (Boolean(getShRaw(44, 0)) && ((Number.isFinite(shelfF) && shelfF > 0) || (Number.isFinite(shelfH) && shelfH > 0)))
  const doorVal = Number(getShRaw(53, 7) ?? 0)
  const hasDoor =
    entry.hasDoorStiffener ??
    (Boolean(getShRaw(53, 0) || getShRaw(53, 1)) && Number.isFinite(doorVal) && doorVal > 0)

  const getShDisplay = (r: number, c: number): string => {
    if ((r === 0 || r === 55) && c === 7) return orderNo
    if ((r === 1 || r === 56) && c === 7) return dateStr
    if (r === 3 && c === 7) return bodyColor
    if (r === 4 && c === 7) return trolleyColor
    if (r === 5 && c === 7) return driveColor
    if (r === 58 && c === 6 && trolleyColor) return fmtCell(getShRaw(r, c)) || 'TROLLY'
    if (r === 58 && c === 7 && trolleyColor) return fmtCell(getShRaw(r, c)) || trolleyColor
    if ((r === 5 || r === 61) && c === 0) return sysDisplay.shortCell
    if (r === 60 && c === 0) {
      const baseTrolleyTitle = fmtCell(getShRaw(60, 0)) || 'TROLLY'
      return isMultiSys ? `${baseTrolleyTitle} — ${sysDisplay.shortCell}` : baseTrolleyTitle
    }
    if ((r === 5 || r === 61) && c === 1) return modelSummaryStr
    if ((r === 5 || r === 61) && (c === 2 || c === 3)) return ''
    if ((r === 5 || r === 61) && c === 4) return String(setsQty)
    if ((r === 5 || r === 61) && c === 5) return setsUnitLabel
    if ((r === 47 || r === 48) && c === 7) return String(setsQty)
    if ((r === 47 || r === 48) && c === 6) return fmtCell(getShRaw(r, c)) || 'SET'
    return fmtCell(getShRaw(r, c))
  }

  const shRowMerges: Record<number, Array<{ startC: number; endC: number }>> = {
    5: [{ startC: 1, endC: 3 }],
    60: [{ startC: 0, endC: 7 }],
    61: [{ startC: 1, endC: 3 }],
  }

  const renderShearingSection = (title: string, startRow: number, endRow: number) => {
    const maxSheetRows = Math.min(80, Number(entry.sheet?.rows) || 80)
    const boundedEnd = Math.min(endRow, maxSheetRows)
    const rowsToShow: Array<{ r: number; isDivider: boolean; vals: string[] }> = []

    for (let r = startRow; r < boundedEnd; r++) {
      if (r === 31 && !hasBox) continue
      if (r === 44 && !hasShelf) continue
      if (r === 53 && !hasDoor) continue
      const rawA = getShRaw(r, 0)
      const isDivider = typeof rawA === 'string' && /^-{5,}$/.test(rawA.trim())
      const vals = Array.from({ length: 8 }, (_, c) => getShDisplay(r, c))
      if (!isDivider && vals.every((v) => v === '')) continue
      rowsToShow.push({ r, isDivider, vals })
    }

    return (
      <div
        style={{
          background: '#ffffff',
          border: '1px solid #cbd5e1',
          borderRadius: 8,
          overflow: 'hidden',
        }}
      >
        <div
          style={{
            background: '#0f172a',
            color: '#ffffff',
            padding: '7px 12px',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'space-between',
            fontSize: 12,
            fontWeight: 700,
          }}
        >
          <span>
            {isMultiSys ? `${sysDisplay.badge || sysDisplay.shortCell} — ` : ''}
            {title}
          </span>
          {orderNo && <span className="font-mono" style={{ fontSize: 11, color: '#cbd5e1' }}>Order: {orderNo}</span>}
        </div>
        <div style={{ overflowX: 'auto' }}>
          <table style={{ width: '100%', minWidth: 540, borderCollapse: 'collapse', fontSize: 11.5 }}>
            <tbody>
              {rowsToShow.map(({ r, isDivider, vals }) => {
                if (isDivider) {
                  return (
                    <tr key={r}>
                      <td colSpan={8} style={{ padding: 0, height: 3, background: '#94a3b8' }} />
                    </tr>
                  )
                }
                const mergesForRow = shRowMerges[r] || []
                const covered = new Set<number>()
                const spanMap = new Map<number, number>()
                for (const m of mergesForRow) {
                  spanMap.set(m.startC, m.endC - m.startC + 1)
                  for (let mc = m.startC + 1; mc <= m.endC; mc++) covered.add(mc)
                }

                return (
                  <tr
                    key={r}
                    style={{
                      borderBottom: '1px solid #e2e8f0',
                      background: r === 0 || r === 55 || r === 60 ? '#f8fafc' : '#ffffff',
                    }}
                  >
                    {vals.map((val, c) => {
                      if (covered.has(c)) return null
                      const colSpan = spanMap.get(c) ?? 1
                      const isQtyCell = (r === 5 || r === 61) && c === 4
                      const isHeaderHighlight =
                        ((r === 0 || r === 55) && c === 7) ||
                        ((r === 5 || r === 61) && (c === 0 || c === 1 || c === 4 || c === 5)) ||
                        (r === 60 && c === 0)
                      const isNum = val !== '' && /^-?\d+(\.\d+)?$/.test(val)
                      return (
                        <td
                          key={c}
                          colSpan={colSpan}
                          className={isNum || ((r === 0 || r === 55) && c === 7) ? 'font-mono' : undefined}
                          style={{
                            padding: '4px 7px',
                            borderRight: '1px solid #e2e8f0',
                            textAlign: isNum || c === 4 ? 'center' : (r === 60 && c === 0) ? 'center' : 'left',
                            fontWeight: isQtyCell || isHeaderHighlight ? 700 : isNum ? 600 : 400,
                            background: isQtyCell ? '#fef08a' : undefined,
                            color: '#0f172a',
                            whiteSpace: 'nowrap',
                          }}
                        >
                          {val}
                        </td>
                      )
                    })}
                  </tr>
                )
              })}
            </tbody>
          </table>
        </div>
      </div>
    )
  }

  const renderHardwareSection = () => {
    const hwSheet = entry.hardwareSheet
    if (!hwSheet) {
      return (
        <div style={{ padding: 16, borderRadius: 8, background: '#f8fafc', border: '1px solid #e2e8f0', fontSize: 12.5, color: '#475569' }}>
          Hardware List data is not available for this order view.
        </div>
      )
    }

    const hwRowsCount = Math.min(40, Number(hwSheet.rows) || 32)
    const hwRows: Array<{ r: number; vals: string[] }> = []

    const getHwDisplay = (r: number, c: number): string => {
      if (r === 0 && c === 7 && orderNo) return orderNo
      if (r === 1 && c === 7) return dateStr
      if (r === 5) {
        if (c === 0) return sysDisplay.shortCell
        if (c === 1) return modelSummaryStr
        if (c === 2 || c === 3) return ''
        if (c === 4) return String(setsQty)
        if (c === 5) return setsUnitLabel
      }
      if ((r === 8 || r === 9) && c === 3) return String(setsQty)
      return fmtCell(getRawSheetCell(hwSheet, r, c))
    }

    for (let r = 0; r < hwRowsCount; r++) {
      const vals = Array.from({ length: 8 }, (_, c) => getHwDisplay(r, c))
      if (vals.every((v) => v === '')) continue
      hwRows.push({ r, vals })
    }

    return (
      <div
        style={{
          background: '#ffffff',
          border: '1px solid #cbd5e1',
          borderRadius: 8,
          overflow: 'hidden',
        }}
      >
        <div
          style={{
            background: '#0f172a',
            color: '#ffffff',
            padding: '7px 12px',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'space-between',
            fontSize: 12,
            fontWeight: 700,
          }}
        >
          <span>
            {isMultiSys ? `${sysDisplay.badge || sysDisplay.shortCell} — ` : ''}
            Hardware List
          </span>
          {orderNo && <span className="font-mono" style={{ fontSize: 11, color: '#cbd5e1' }}>Order: {orderNo}</span>}
        </div>
        <div style={{ overflowX: 'auto' }}>
          <table style={{ width: '100%', minWidth: 500, borderCollapse: 'collapse', fontSize: 12 }}>
            <tbody>
              {hwRows.map(({ r, vals }) => {
                const isItemRow = r >= 6 && r <= 27
                const covered = new Set<number>()
                const spanMap = new Map<number, number>()
                if (r === 5) {
                  spanMap.set(1, 3)
                  covered.add(2)
                  covered.add(3)
                } else if (isItemRow) {
                  spanMap.set(1, 2)
                  covered.add(2)
                }

                return (
                  <tr
                    key={r}
                    style={{
                      borderBottom: '1px solid #e2e8f0',
                      background: r === 5 ? '#f8fafc' : '#ffffff',
                    }}
                  >
                    {vals.map((val, c) => {
                      if (covered.has(c)) return null
                      const colSpan = spanMap.get(c) ?? 1
                      const isQtyBadge = (r === 5 && c === 4) || (isItemRow && (c === 3 || c === 5))
                      const isNum = val !== '' && /^-?\d+(\.\d+)?$/.test(val)
                      return (
                        <td
                          key={c}
                          colSpan={colSpan}
                          className={isNum || (r === 0 && c === 7) ? 'font-mono' : undefined}
                          style={{
                            padding: '5px 8px',
                            borderRight: '1px solid #e2e8f0',
                            textAlign: isNum || c === 4 ? 'center' : 'left',
                            fontWeight: (r === 5 && c <= 5) || isQtyBadge || (isItemRow && c === 1) ? 700 : 400,
                            background: r === 5 && c === 4 ? '#fef08a' : undefined,
                            color: '#0f172a',
                            whiteSpace: 'nowrap',
                          }}
                        >
                          {val}
                        </td>
                      )
                    })}
                  </tr>
                )
              })}
            </tbody>
          </table>
        </div>
      </div>
    )
  }

  return (
    <div className="overlay" onMouseDown={onClose}>
      <div
        className="dialog"
        role="dialog"
        aria-label="Shearing Size and Hardware List Viewer"
        onMouseDown={(e) => e.stopPropagation()}
        style={{ maxWidth: 920, width: '96vw', maxHeight: '92dvh', display: 'flex', flexDirection: 'column' }}
      >
        <div className="dialog-header">
          <div style={{ display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}>
            <h3 style={{ margin: 0, fontSize: 15 }}>
              Shearing Size &amp; Hardware List
            </h3>
            {orderNo && (
              <span
                className="font-mono"
                style={{
                  fontSize: 11.5,
                  fontWeight: 700,
                  padding: '2px 8px',
                  borderRadius: 6,
                  background: '#0f172a',
                  color: '#ffffff',
                }}
              >
                {orderNo}
              </span>
            )}
            {(bodyColor || trolleyColor || driveColor) && (
              <span className="tiny muted">
                {[
                  bodyColor ? `Body: ${bodyColor}` : '',
                  trolleyColor ? `Trolley: ${trolleyColor}` : '',
                  driveColor ? `Drive: ${driveColor}` : '',
                ]
                  .filter(Boolean)
                  .join(' · ')}
              </span>
            )}
          </div>
          <button type="button" className="btn ghost sm" onClick={onClose} aria-label="Close viewer">
            ✕
          </button>
        </div>

        <div className="dialog-body" style={{ padding: '12px 16px', display: 'flex', flexDirection: 'column', gap: 10, overflowY: 'auto' }}>
          <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', flexWrap: 'wrap', gap: 8 }}>
            <div style={{ display: 'inline-flex', background: '#f1f5f9', borderRadius: 7, padding: 3, gap: 2 }}>
              <button
                type="button"
                onClick={() => setSheetTab('shearing')}
                style={{
                  border: 'none',
                  borderRadius: 5,
                  padding: '5px 12px',
                  fontSize: 12,
                  fontWeight: sheetTab === 'shearing' ? 700 : 500,
                  background: sheetTab === 'shearing' ? '#ffffff' : 'transparent',
                  color: sheetTab === 'shearing' ? '#0f172a' : '#475569',
                  boxShadow: sheetTab === 'shearing' ? '0 1px 2px rgba(15,23,42,0.06)' : 'none',
                  cursor: 'pointer',
                }}
              >
                📐 Shearing Size
              </button>
              <button
                type="button"
                onClick={() => setSheetTab('hardware')}
                style={{
                  border: 'none',
                  borderRadius: 5,
                  padding: '5px 12px',
                  fontSize: 12,
                  fontWeight: sheetTab === 'hardware' ? 700 : 500,
                  background: sheetTab === 'hardware' ? '#ffffff' : 'transparent',
                  color: sheetTab === 'hardware' ? '#0f172a' : '#475569',
                  boxShadow: sheetTab === 'hardware' ? '0 1px 2px rgba(15,23,42,0.06)' : 'none',
                  cursor: 'pointer',
                }}
              >
                🔩 Hardware List
              </button>
            </div>

            {sheetTab === 'shearing' && (
              <div style={{ display: 'inline-flex', background: '#f8fafc', border: '1px solid #e2e8f0', borderRadius: 6, padding: 2, gap: 2 }}>
                {(
                  [
                    { id: 'all', label: 'Body + Trolley' },
                    { id: 'body', label: 'Body Only' },
                    { id: 'trolley', label: 'Trolley Only' },
                  ] as const
                ).map((pOpt) => (
                  <button
                    key={pOpt.id}
                    type="button"
                    onClick={() => setShearingPart(pOpt.id)}
                    style={{
                      border: 'none',
                      borderRadius: 4,
                      padding: '3px 8px',
                      fontSize: 11,
                      fontWeight: shearingPart === pOpt.id ? 700 : 500,
                      background: shearingPart === pOpt.id ? '#0f172a' : 'transparent',
                      color: shearingPart === pOpt.id ? '#ffffff' : '#475569',
                      cursor: 'pointer',
                    }}
                  >
                    {pOpt.label}
                  </button>
                ))}
              </div>
            )}
          </div>

          {totalSystems > 1 && (
            <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
              {data.systems.map((sys, idx) => {
                const sd = resolveSystemTitle(sys.name, idx, totalSystems)
                const active = idx === safeIdx
                return (
                  <button
                    key={idx}
                    type="button"
                    onClick={() => setSysIdx(idx)}
                    style={{
                      border: active ? '1px solid #0f172a' : '1px solid #e2e8f0',
                      borderRadius: 6,
                      padding: '4px 10px',
                      fontSize: 11.5,
                      fontWeight: active ? 700 : 500,
                      background: active ? '#0f172a' : '#ffffff',
                      color: active ? '#ffffff' : '#334155',
                      cursor: 'pointer',
                    }}
                  >
                    {sd.badge || sd.shortCell} ({sys.setsQty} {sys.setsQty > 1 ? 'SETS' : 'SET'})
                  </button>
                )
              })}
            </div>
          )}

          {sheetTab === 'shearing' ? (
            <div style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
              {(shearingPart === 'all' || shearingPart === 'body') && renderShearingSection('Body & Sheet', 0, 55)}
              {(shearingPart === 'all' || shearingPart === 'trolley') && renderShearingSection('Trolley', 55, 80)}
            </div>
          ) : (
            renderHardwareSection()
          )}
        </div>

        <div className="dialog-footer" style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', flexWrap: 'wrap', gap: 8 }}>
          <button type="button" className="btn ghost sm" onClick={onClose}>
            Close
          </button>
          <div style={{ display: 'inline-flex', gap: 6, flexWrap: 'wrap' }}>
            {data.onDownloadPdf && (
              <button type="button" className="btn ghost sm" onClick={data.onDownloadPdf}>
                ⬇ Download PDF
              </button>
            )}
            {data.onDownloadHw && (
              <button type="button" className="btn ghost sm" onClick={data.onDownloadHw}>
                ⬇ Download Excel
              </button>
            )}
          </div>
        </div>
      </div>
    </div>
  )
}
