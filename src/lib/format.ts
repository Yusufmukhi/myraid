import { ErrVal, Val } from './engine'

const IN = 'en-IN'

export const inr = (n: number) =>
  '₹' + (Number.isFinite(n) ? n : 0).toLocaleString(IN, { maximumFractionDigits: 0 })

export const inr2 = (n: number) =>
  '₹' + (Number.isFinite(n) ? n : 0).toLocaleString(IN, { minimumFractionDigits: 2, maximumFractionDigits: 2 })

export const kg = (n: number) =>
  (Number.isFinite(n) ? n : 0).toLocaleString(IN, { minimumFractionDigits: 1, maximumFractionDigits: 1 }) + ' kg'

export const count = (n: number) => (Number.isFinite(n) ? n : 0).toLocaleString(IN, { maximumFractionDigits: 2 })

/** Excel-like "General" display for grid cells. */
export function fmtCell(v: Val): string {
  if (v === null || v === '') return ''
  if (v instanceof ErrVal) return v.code
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'
  if (typeof v === 'string') return v
  if (!Number.isFinite(v)) return String(v)
  if (Number.isInteger(v)) return v.toLocaleString(IN, { useGrouping: Math.abs(v) >= 100000 })
  const abs = Math.abs(v)
  const d = abs >= 100 ? 2 : abs >= 1 ? 3 : 4
  return v.toLocaleString(IN, { maximumFractionDigits: d, useGrouping: abs >= 100000 })
}

export function timeAgo(iso: string): string {
  const t = new Date(iso).getTime()
  if (Number.isNaN(t)) return ''
  const s = Math.max(0, (Date.now() - t) / 1000)
  if (s < 60) return 'just now'
  if (s < 3600) return `${Math.floor(s / 60)} min ago`
  if (s < 86400) return `${Math.floor(s / 3600)} h ago`
  if (s < 86400 * 7) return `${Math.floor(s / 86400)} d ago`
  return new Date(iso).toLocaleDateString(IN, { day: 'numeric', month: 'short', year: 'numeric' })
}

/**
 * Resolves a project's authoritative With-GST and Before-GST amounts.
 * Repairs cases where `project.total` was historically saved without 18% GST
 * (equal to `beforeGst` / `computed_total` / single-system subtotal) or as 0 on multi-system / manual quotes.
 */
export function resolveQuotationAmounts(p: {
  total?: number | null
  inputs?: Record<string, any> | null
  summary?: Record<string, any> | null
}): { withGst: number; beforeGst: number; gstAmount: number } {
  const sum = p?.summary || {}
  const inputs = p?.inputs || {}
  const isNoGst = Boolean(
    sum.special_discount ||
    sum.no_gst ||
    sum.without_bill ||
    Number(inputs['__special_discount'] || 0) === 1,
  )

  // 1. Admin Bay=0 manual quotation rows (only when Bay / Total cal!A3 is 0 or unset AND single-system)
  const isBayZeroOrUnset = inputs['Total cal!A3'] === undefined || Number(inputs['Total cal!A3']) === 0
  const sysListRaw: any[] = Array.isArray(sum.systems) ? sum.systems : []
  if (sysListRaw.length <= 1 && isBayZeroOrUnset && sum.manual_goods_mode && Array.isArray(sum.manual_goods_rows) && sum.manual_goods_rows.length > 0) {
    const rawSub = sum.manual_goods_rows.reduce(
      (acc: number, r: any) => acc + Math.max(0, Number(r?.quantity) || 0) * Math.max(0, Number(r?.rate) || 0),
      0,
    )
    const discPct = Number(sum.discount_pct ?? sum.discountPct ?? inputs['__discount_pct'] ?? 0) || 0
    const bGst = rawSub * (1 - Math.min(Math.max(discPct, 0), 99.99) / 100)
    const beforeGst = Math.round(bGst)
    const withGst = isNoGst ? beforeGst : Math.round(bGst * 1.18)
    return { withGst, beforeGst, gstAmount: Math.max(0, withGst - beforeGst) }
  }

  const pTotal = Number(p?.total) || 0
  const sumBeforeGst = Number(sum.beforeGst) || 0
  const sumSales = Number(sum.sales) || 0
  const sets: any[] = Array.isArray(sum.quotation_sets) ? sum.quotation_sets : []
  const sysList: any[] = sysListRaw
  const discPctFallback = Number(sum.discount_pct ?? sum.discountPct ?? inputs['__discount_pct'] ?? 0) || 0
  const discFactorFallback = 1 - Math.min(Math.max(discPctFallback, 0), 99.99) / 100
  const setsBeforeGstFromSets = sets.reduce((acc, q) => acc + (Number(q?.amount) || 0), 0)
  const setsBeforeGstFromSystems = sysList.reduce((acc, s) => {
    const qty = Math.max(1, Number(s?.quantity) || 1)
    if (s?.manual_goods_mode && Array.isArray(s?.manual_goods_rows) && s.manual_goods_rows.length > 0) {
      const mRaw = s.manual_goods_rows.reduce(
        (mAcc: number, r: any) => mAcc + Math.max(0, Number(r?.quantity) || 0) * Math.max(0, Number(r?.rate) || 0),
        0,
      )
      return acc + mRaw * discFactorFallback * qty
    }
    const sb = Number(s?.summary?.beforeGst) || 0
    return acc + sb * qty
  }, 0)
  const setsBeforeGst = setsBeforeGstFromSets > 0 ? setsBeforeGstFromSets : setsBeforeGstFromSystems

  if (isNoGst) {
    const directAmt = setsBeforeGst > 0
      ? Math.round(setsBeforeGst)
      : (sumBeforeGst > 0 ? Math.round(sumBeforeGst) : Math.round(pTotal || sumSales))
    return { withGst: directAmt, beforeGst: directAmt, gstAmount: 0 }
  }

  const isMultiUnitOrSys =
    sets.length > 1 ||
    sysList.length > 1 ||
    (Number(sets[0]?.quantity ?? sysList[0]?.quantity) || 1) > 1

  let withGst = Math.round(pTotal)

  if (setsBeforeGst > 0) {
    const setsWithGst = Math.round(setsBeforeGst * 1.18)
    // If project.total was stored before GST, omitted, or <= beforeGst, recover exact +18% GST
    if (
      pTotal <= 0 ||
      pTotal <= setsBeforeGst * 1.05 ||
      Math.abs(pTotal - setsBeforeGst) <= Math.max(10, setsBeforeGst * 0.015)
    ) {
      withGst = setsWithGst
    } else if (isMultiUnitOrSys && sumSales > 0 && Math.abs(pTotal - sumSales) <= 20 && Math.abs(setsWithGst - sumSales) > 25) {
      // Multi-system / multi-set quote whose project.total was mistakenly stored as 1 system's sales (even if added system < 12%)
      withGst = setsWithGst
    }
  } else if (
    sumBeforeGst > 0 &&
    (pTotal <= 0 ||
      pTotal <= sumBeforeGst * 1.05 ||
      Math.abs(pTotal - sumBeforeGst) <= Math.max(10, sumBeforeGst * 0.015))
  ) {
    withGst = sumSales > sumBeforeGst * 1.1 ? Math.round(sumSales) : Math.round(sumBeforeGst * 1.18)
  } else if (pTotal <= 0 && sumSales > 0) {
    withGst = Math.round(sumSales)
  }

  // Fallback if p.total was still 0 and beforeGst exists
  if (withGst <= 0 && sumBeforeGst > 0) {
    withGst = Math.round(sumBeforeGst * 1.18)
  }

  let beforeGst = Math.round(withGst / 1.18)
  if (setsBeforeGst > 0 && Math.abs(Math.round(setsBeforeGst * 1.18) - withGst) <= Math.max(25, withGst * 0.01)) {
    beforeGst = Math.round(setsBeforeGst)
  } else if (sumBeforeGst > 0 && Math.abs(Math.round(sumBeforeGst * 1.18) - withGst) <= Math.max(25, withGst * 0.01)) {
    beforeGst = Math.round(sumBeforeGst)
  }

  return {
    withGst,
    beforeGst,
    gstAmount: Math.max(0, withGst - beforeGst),
  }
}

/**
 * Normalizes legacy "Apollo" organisation names to "Myriad Storage Systems" in the UI.
 */
export function formatOrgDisplayName(name?: string | null): string {
  const clean = (name || '').trim()
  if (!clean || /^apollo(\s+storage\s+systems?)?$/i.test(clean)) {
    return 'Myriad Storage Systems'
  }
  return clean
}
