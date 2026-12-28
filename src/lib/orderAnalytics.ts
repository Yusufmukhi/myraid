import XLSX from 'xlsx-js-style'
import { Project } from './api'
import {
  computeManualRowsTotals,
  detectSystemBayCount,
  getSystemManualGoodsRows,
  isSystemManualMode,
  sanitizeSystemTitleForDisplay,
} from './calculatorCore'
import { resolveProjectReferralSource, SavedClient } from './clientDirectory'
import { Workbook, Overrides } from './engine'
import { resolveQuotationAmounts } from './format'
import { getOrderStageLabel, isWonOrderStatus } from './orderWorkflow'
import {
  cleanOverrides,
  extractC2CTemplateDefaults,
  extractC2CTemplateFormulaOverrides,
  extractTemplateDefaults,
  extractTemplateFormulaOverrides,
  filterCutToCutOverrides,
  filterCutToCutTemplateDefaults,
  summarize,
  Summary,
} from './model'

export type OrderStatusBucket = 'won' | 'loss' | 'negotiating' | 'quoted'

export type OrderAnalyticsStage =
  | 'pending_order'
  | 'manufacturing'
  | 'ready'
  | 'on_hold'
  | 'dispatched'
  | 'completed'
  | 'won'
  | 'negotiating'
  | 'quoted'
  | 'cancelled'
  | 'loss'

export const ORDER_ANALYTICS_STAGE_OPTIONS: Array<{
  key: OrderAnalyticsStage
  label: string
  shortLabel: string
  icon: string
  bg: string
  color: string
  border: string
  bucket: OrderStatusBucket
}> = [
  { key: 'pending_order', label: 'Pending Orders', shortLabel: 'Pending', icon: '⏳', bg: '#fef3c7', color: '#92400e', border: '#fcd34d', bucket: 'won' },
  { key: 'manufacturing', label: 'Manufacturing', shortLabel: 'Mfg', icon: '🏭', bg: '#dbeafe', color: '#1e40af', border: '#93c5fd', bucket: 'won' },
  { key: 'ready', label: 'Ready', shortLabel: 'Ready', icon: '✅', bg: '#dcfce7', color: '#166534', border: '#86efac', bucket: 'won' },
  { key: 'on_hold', label: 'On Hold', shortLabel: 'On Hold', icon: '⏸️', bg: '#ffedd5', color: '#9a3412', border: '#fdba74', bucket: 'won' },
  { key: 'dispatched', label: 'Dispatched', shortLabel: 'Dispatched', icon: '🚚', bg: '#e0e7ff', color: '#3730a3', border: '#a5b4fc', bucket: 'won' },
  { key: 'completed', label: 'Completed', shortLabel: 'Completed', icon: '🏁', bg: '#d1fae5', color: '#065f46', border: '#6ee7b7', bucket: 'won' },
  { key: 'won', label: 'Won / Approved', shortLabel: 'Won', icon: '★', bg: '#ecfdf5', color: '#15803d', border: '#86efac', bucket: 'won' },
  { key: 'negotiating', label: 'Negotiating', shortLabel: 'Negotiating', icon: '💬', bg: '#ede9fe', color: '#5b21b6', border: '#c4b5fd', bucket: 'negotiating' },
  { key: 'quoted', label: 'Quoted', shortLabel: 'Quoted', icon: '📄', bg: '#f1f5f9', color: '#334155', border: '#cbd5e1', bucket: 'quoted' },
  { key: 'cancelled', label: 'Cancelled', shortLabel: 'Cancelled', icon: '🚫', bg: '#ffe4e6', color: '#9f1239', border: '#fda4af', bucket: 'loss' },
  { key: 'loss', label: 'Lost', shortLabel: 'Lost', icon: '✕', bg: '#fee2e2', color: '#991b1b', border: '#fca5a5', bucket: 'loss' },
]

export interface ModelQtySummary {
  code: string
  qty: number
  amount: number
  powder: number
}

export interface OrderSystemMetric {
  name: string
  bay: number
  sets: number
  unit: string
  exWorks: number
  installation: number
  extraTotal: number
  bodies: number
  spNetKg: number
  spWasteKg: number
  spTotalKg: number
  spCost: number
  trolleyNetKg: number
  trolleyWasteKg: number
  trolleyTotalKg: number
  trolleyCost: number
  totalWeightKg: number
  weightWithMachineKg: number
  powderTotal: number
  steelLabour: number
  fittingLabour: number
  clipsCost: number
  labourSubtotal: number
  labourTotal: number
  c2cSteelWeightKg: number
  c2cCostBaseExLogistics: number
  c2cLabour: number
  c2cProfit: number
  c2cTotal: number
  models: ModelQtySummary[]
}

export interface OrderMetricRow {
  project: Project
  id: string
  name: string
  qtnNo: string
  orderNo: string
  clientId: string
  clientName: string
  referralSource: string
  createdBy: string
  createdAt: string
  updatedAt: string
  orderStage: OrderAnalyticsStage
  statusBucket: OrderStatusBucket
  statusLabel: string
  isManualGoods: boolean
  quotationMode: string
  systemCount: number
  totalSets: number
  totalBays: number
  totalBodies: number
  // Commercial totals
  withGst: number
  beforeGst: number
  gstAmount: number
  exWorks: number
  installation: number
  transport: number
  accommodation: number
  extraCharges: number
  discountPct: number
  discountAmount: number
  profitPct: number
  actualCostBase: number
  actualProfit: number
  actualMarginPct: number
  // Cut-to-Cut (C2C) totals
  c2cCostBase: number
  c2cProfit: number
  c2cProfitPct: number
  c2cMarkupPct: number
  c2cLabour: number
  c2cTotal: number
  c2cRatio: number
  c2cSteelWeightKg: number
  // In-depth Steel & Factory material totals
  spNetKg: number
  spWasteKg: number
  spTotalKg: number
  spCost: number
  trolleyNetKg: number
  trolleyWasteKg: number
  trolleyTotalKg: number
  trolleyCost: number
  totalWeightKg: number
  weightWithMachineKg: number
  powderTotal: number
  steelLabour: number
  fittingLabour: number
  clipsCost: number
  labourSubtotal: number
  labourTotal: number
  modelTotals: Record<string, number>
  systems: OrderSystemMetric[]
}

export interface AggregatedOrderAnalytics {
  orderCount: number
  wonCount: number
  lossCount: number
  negotiatingCount: number
  quotedCount: number
  stageCounts: Record<OrderAnalyticsStage, number>
  winRatePct: number
  // Won vs Loss comparison
  wonValueWithGst: number
  wonValueBeforeGst: number
  wonC2CProfit: number
  wonC2CMarginPct: number
  wonActualProfit: number
  wonActualMarginPct: number
  wonSteelKg: number
  lossValueWithGst: number
  lossValueBeforeGst: number
  lossC2CProfit: number
  lossC2CMarginPct: number
  lossActualProfit: number
  lossActualMarginPct: number
  lossSteelKg: number
  // Selected slice totals
  totalWithGst: number
  totalBeforeGst: number
  totalGst: number
  totalExWorks: number
  totalInstallation: number
  totalTransport: number
  totalAccommodation: number
  totalExtraCharges: number
  totalDiscountAmount: number
  totalActualCostBase: number
  totalActualProfit: number
  avgActualMarginPct: number
  avgActualProfitOnSalesPct: number
  totalC2CCostBase: number
  totalC2CProfit: number
  avgC2CMarginPct: number
  avgC2CMarkupPct: number
  totalC2CLabour: number
  totalC2CTotal: number
  weightedC2CRatio: number
  totalC2CSteelKg: number
  // In-depth steel & factory material aggregates
  totalSpNetKg: number
  totalSpWasteKg: number
  totalSpKg: number
  totalSpCost: number
  totalTrolleyNetKg: number
  totalTrolleyWasteKg: number
  totalTrolleyKg: number
  totalTrolleyCost: number
  totalSteelKg: number
  totalSteelTons: number
  totalWeightWithMachineKg: number
  totalPowderCost: number
  totalSteelLabour: number
  totalFittingLabour: number
  totalClipsCost: number
  totalLabourSubtotal: number
  totalLabourAll: number
  totalSets: number
  totalBays: number
  totalBodies: number
  modelQuantities: Record<string, number>
}

export function resolveOrderAnalyticsStage(proj: Project): OrderAnalyticsStage {
  const st = String(proj?.status || '').trim().toLowerCase()
  if (proj?.is_archived || st === 'loss' || st === 'lost' || st === 'archived') return 'loss'
  if (st === 'cancelled') return 'cancelled'
  if (st === 'pending_order') return 'pending_order'
  if (st === 'manufacturing') return 'manufacturing'
  if (st === 'ready') return 'ready'
  if (st === 'on_hold') return 'on_hold'
  if (st === 'dispatched') return 'dispatched'
  if (st === 'completed') return 'completed'
  if (st === 'won' || st === 'approved') return 'won'
  if (st === 'negotiating') return 'negotiating'
  return 'quoted'
}

export function classifyOrderStatus(proj: Project): OrderStatusBucket {
  const st = String(proj?.status || '').trim().toLowerCase()
  if (proj?.is_archived || st === 'loss' || st === 'lost' || st === 'archived' || st === 'cancelled') return 'loss'
  if (isWonOrderStatus(st)) return 'won'
  if (st === 'negotiating') return 'negotiating'
  return 'quoted'
}

export function resolveOrderClientName(
  proj: Project,
  clientNameById?: Map<string, string>,
  savedClients?: SavedClient[],
): string {
  const sum: any = proj?.summary || {}
  const ci = sum.client_info || {}
  if (ci.buyer_name && String(ci.buyer_name).trim() && ci.buyer_name !== 'Patil Group') {
    return String(ci.buyer_name).trim()
  }
  const cId = sum.client_id || ci.client_id
  if (cId && clientNameById?.has(cId)) {
    return clientNameById.get(cId) || 'Walk-in / Direct'
  }
  if (cId && Array.isArray(savedClients)) {
    const hit = savedClients.find((c) => c.id === cId)
    if (hit?.name) return hit.name.trim()
  }
  if (sum.client_name && String(sum.client_name).trim() && sum.client_name !== 'Patil Group') {
    return String(sum.client_name).trim()
  }
  return 'Walk-in / Direct'
}

function hasRichEngineeringMetrics(s: any): boolean {
  return Boolean(
    s &&
    typeof s.totalWeight === 'number' &&
    s.steel &&
    typeof s.steel.spTotal === 'number' &&
    s.trolley &&
    typeof s.trolley.total === 'number',
  )
}

function computeSummarySafely(
  wb: Workbook,
  tplDefs: Record<string, number | null>,
  tplFormulas: Record<string, string>,
  ov: Overrides,
  fo: Record<string, string>,
  profitPct: number,
  discountPct: number,
  incInst: boolean,
  extraAmt: number,
): Summary {
  const origDefs = wb.getTemplateDefaults()
  const origOv = wb.getOverrides()
  const origFo = wb.getFormulaOverrides()
  try {
    wb.setTemplateDefaults(tplDefs)
    wb.setFormulaOverrides({ ...tplFormulas, ...fo })
    wb.setOverrides(ov)
    return summarize(wb, profitPct, discountPct, incInst, extraAmt)
  } finally {
    wb.setTemplateDefaults(origDefs)
    wb.setFormulaOverrides(origFo)
    wb.setOverrides(origOv)
  }
}

export function analyzeOrderMetrics(
  proj: Project,
  actualWb?: Workbook | null,
  c2cWbInstance?: Workbook | null,
  clientNameById?: Map<string, string>,
  savedClients?: SavedClient[],
): OrderMetricRow {
  const sum: any = proj?.summary || {}
  const ci = sum.client_info || {}
  const rootInputs: Overrides = proj?.inputs || {}
  const rootFO: Record<string, string> = proj?.formula_overrides || {}
  const { withGst, beforeGst, gstAmount } = resolveQuotationAmounts(proj)

  const orderStage = resolveOrderAnalyticsStage(proj)
  const statusBucket = classifyOrderStatus(proj)
  const statusLabel = getOrderStageLabel(proj?.status).toUpperCase()
  const orderNo = String(sum.order_details?.order_no || '').trim()
  const clientId = String(sum.client_id || ci.client_id || '').trim()
  const resolvedClientName = resolveOrderClientName(proj, clientNameById, savedClients)
  const referralSource = resolveProjectReferralSource(proj, savedClients)

  const isBayZeroOrUnset = rootInputs['Total cal!A3'] === undefined || Number(rootInputs['Total cal!A3']) === 0
  const isSingleSys = !Array.isArray(sum.systems) || sum.systems.length <= 1
  const isManualGoods = Boolean(isSingleSys && isBayZeroOrUnset && sum.manual_goods_mode && Array.isArray(sum.manual_goods_rows))

  const profitPct = Number(
    sum.profit_pct ?? sum.profitPct ?? rootInputs['__profit_pct'] ?? rootInputs['Total cal!C26'] ?? 25,
  ) || 0
  const discountPct = Number(
    sum.discount_pct ?? sum.discountPct ?? rootInputs['__discount_pct'] ?? 0,
  ) || 0
  const incInstGlobal = sum.include_installation !== undefined
    ? Boolean(sum.include_installation)
    : (sum.includeInstallation !== undefined
      ? Boolean(sum.includeInstallation)
      : (rootInputs['__include_installation'] !== undefined ? Number(rootInputs['__include_installation']) !== 0 : true))

  const rawTransport = Number(rootInputs['Total cal!N24'] ?? sum.transport ?? 0) || 0
  const rawAccommodation = Number(rootInputs['Total cal!N25'] ?? sum.accommodation ?? 0) || 0

  const tplDef = proj?.template_snapshot?.definition
  const tplDefs = tplDef ? extractTemplateDefaults(tplDef) : {}
  const tplFormulas = tplDef ? extractTemplateFormulaOverrides(tplDef) : {}
  const c2cTplDefs = tplDef ? extractC2CTemplateDefaults(tplDef) : {}
  const c2cTplFormulas = tplDef ? extractC2CTemplateFormulaOverrides(tplDef) : {}

  // Manual Bay=0 quotation (non-sheet goods)
  if (isManualGoods) {
    const manualRows: any[] = Array.isArray(sum.manual_goods_rows) ? sum.manual_goods_rows : []
    const manualEx = manualRows.reduce(
      (acc, r) => acc + Math.max(0, Number(r.quantity) || 0) * Math.max(0, Number(r.rate) || 0),
      0,
    )
    const discAmt = Math.max(0, manualEx - beforeGst)
    return {
      project: proj,
      id: proj.id,
      name: proj.name,
      qtnNo: ci.qtn_no || '',
      orderNo,
      clientId,
      clientName: resolvedClientName,
      referralSource,
      createdBy: proj.created_by || 'Unknown',
      createdAt: proj.created_at || '',
      updatedAt: proj.updated_at || proj.created_at || '',
      orderStage,
      statusBucket,
      statusLabel,
      isManualGoods: true,
      quotationMode: sum.quotation_mode || 'set_wise',
      systemCount: manualRows.length,
      totalSets: 1,
      totalBays: 0,
      totalBodies: 0,
      withGst,
      beforeGst,
      gstAmount,
      exWorks: Math.round(manualEx),
      installation: 0,
      transport: 0,
      accommodation: 0,
      extraCharges: 0,
      discountPct,
      discountAmount: Math.round(discAmt),
      profitPct,
      actualCostBase: Math.round(beforeGst),
      actualProfit: 0,
      actualMarginPct: 0,
      c2cCostBase: 0,
      c2cProfit: 0,
      c2cProfitPct: 0,
      c2cMarkupPct: 0,
      c2cLabour: 0,
      c2cTotal: 0,
      c2cRatio: 0,
      c2cSteelWeightKg: 0,
      spNetKg: 0,
      spWasteKg: 0,
      spTotalKg: 0,
      spCost: 0,
      trolleyNetKg: 0,
      trolleyWasteKg: 0,
      trolleyTotalKg: 0,
      trolleyCost: 0,
      totalWeightKg: 0,
      weightWithMachineKg: 0,
      powderTotal: 0,
      steelLabour: 0,
      fittingLabour: 0,
      clipsCost: 0,
      labourSubtotal: 0,
      labourTotal: 0,
      modelTotals: {},
      systems: [],
    }
  }

  const rawSystems: any[] = Array.isArray(sum.systems) && sum.systems.length > 0
    ? sum.systems
    : [
        {
          id: '1',
          name: 'SYSTEM A',
          quantity: 1,
          unit: 'SET',
          overrides: rootInputs,
          formulaOverrides: rootFO,
          includeInstallation: incInstGlobal,
          extraAmount: Number(sum.extra_amount ?? rootInputs['__extra_amount'] ?? 0) || 0,
          summary: sum,
        },
      ]

  const isMultiSys = rawSystems.length > 1
  const c2cAllSys: any[] = Array.isArray(sum.c2c_all_systems) ? sum.c2c_all_systems : []
  const quotationSets: any[] = Array.isArray(sum.quotation_sets) ? sum.quotation_sets : []

  let totalSets = 0
  let totalBays = 0
  let totalBodies = 0
  let totalExWorks = 0
  let totalInstallation = 0
  let totalExtraCharges = 0

  let spNetKg = 0
  let spWasteKg = 0
  let spTotalKg = 0
  let spCost = 0
  let trolleyNetKg = 0
  let trolleyWasteKg = 0
  let trolleyTotalKg = 0
  let trolleyCost = 0
  let totalWeightKg = 0
  let weightWithMachineKg = 0
  let powderTotal = 0
  let steelLabour = 0
  let fittingLabour = 0
  let clipsCost = 0
  let labourSubtotal = 0
  let labourTotal = 0

  let c2cCostBaseSum = 0
  let c2cLabourSum = 0
  let c2cSteelWeightSum = 0
  const modelTotals: Record<string, number> = { DFMU: 0, SFMU: 0, SFFU: 0, DFFU: 0, 'DFMU-D': 0 }

  const systemMetrics: OrderSystemMetric[] = rawSystems.map((sys, idx) => {
    const qSet = quotationSets.find((qs) => qs?.id !== undefined && sys?.id !== undefined && String(qs.id) === String(sys.id)) ?? quotationSets[idx]
    const sets = Math.max(1, Math.round(Number(sys?.quantity ?? qSet?.quantity ?? 1) || 1))
    const unit = String(sys?.unit || qSet?.unit || 'SET')
    const sysName = sanitizeSystemTitleForDisplay(sys?.name || qSet?.system_title, `SYSTEM ${String.fromCharCode(65 + idx)}`)

    const baseSysOv: Overrides = (sys?.overrides && Object.keys(sys.overrides).length > 0)
      ? { ...sys.overrides }
      : (idx === 0 ? { ...rootInputs } : {})
    const sysFO: Record<string, string> = sys?.formulaOverrides || (idx === 0 ? rootFO : {})
    const sysIncInst = sys?.includeInstallation !== undefined ? Boolean(sys.includeInstallation) : incInstGlobal
    const sysExtraPerUnit = Number(
      sys?.extraAmount ?? sys?.extra_amount ?? baseSysOv['__extra_amount'] ?? (idx === 0 ? (sum.extra_amount ?? rootInputs['__extra_amount'] ?? 0) : 0),
    ) || 0

    if (isSystemManualMode(sys, baseSysOv, sum, idx)) {
      const mRows = getSystemManualGoodsRows(sys, sum, idx)
      const { totalRawBeforeDisc, totalAfterDisc } = computeManualRowsTotals(mRows, discountPct, sets)
      totalSets += sets
      totalExWorks += totalRawBeforeDisc
      c2cCostBaseSum += totalAfterDisc
      return {
        name: sysName,
        bay: 0,
        sets,
        unit,
        exWorks: Math.round(totalRawBeforeDisc),
        installation: 0,
        extraTotal: 0,
        bodies: 0,
        spNetKg: 0,
        spWasteKg: 0,
        spTotalKg: 0,
        spCost: 0,
        trolleyNetKg: 0,
        trolleyWasteKg: 0,
        trolleyTotalKg: 0,
        trolleyCost: 0,
        totalWeightKg: 0,
        weightWithMachineKg: 0,
        powderTotal: 0,
        steelLabour: 0,
        fittingLabour: 0,
        clipsCost: 0,
        labourSubtotal: 0,
        labourTotal: 0,
        c2cSteelWeightKg: 0,
        c2cCostBaseExLogistics: Math.round(totalAfterDisc),
        c2cLabour: 0,
        c2cProfit: 0,
        c2cTotal: 0,
        models: [],
      }
    }

    const detectedBay =
      detectSystemBayCount(sys, baseSysOv) ??
      detectSystemBayCount(qSet, baseSysOv) ??
      Number(sys?.bay ?? sys?.bay_count ?? qSet?.bay ?? qSet?.bay_count ?? 0)
    const bay = Math.max(0, Math.round(Number(detectedBay) || 0))

    // Resolve Actual engineering Summary for 1 set (without N24/N25 transport/accom when multi-sys)
    let engSum: any = sys?.summary && hasRichEngineeringMetrics(sys.summary)
      ? sys.summary
      : (!isMultiSys && hasRichEngineeringMetrics(sum) ? sum : null)

    if (!engSum && actualWb) {
      const ovNoLog = cleanOverrides(actualWb, { ...baseSysOv })
      if (isMultiSys) {
        ovNoLog['Total cal!N24'] = 0
        ovNoLog['Total cal!N25'] = 0
      }
      engSum = computeSummarySafely(
        actualWb,
        tplDefs,
        tplFormulas,
        ovNoLog,
        sysFO,
        profitPct,
        discountPct,
        sysIncInst,
        sysExtraPerUnit,
      )
    }

    if (!engSum) {
      engSum = sys?.summary || sum || {}
    }

    const rawModels: any[] = Array.isArray(engSum.models)
      ? engSum.models
      : (Array.isArray(qSet?.items)
          ? qSet.items.map((it: any) => ({
              code: it.model_code || '',
              qty: Number(it.unit_qty) || 0,
              amount: Number(it.amount) || 0,
              powder: 0,
            }))
          : [])

    const modelsList: ModelQtySummary[] = rawModels
      .filter((m) => Number(m.qty) > 0)
      .map((m) => {
        const code = String(m.code || '').toUpperCase()
        const totalQty = (Number(m.qty) || 0) * sets
        if (code in modelTotals) modelTotals[code] += totalQty
        else if (code) modelTotals[code] = (modelTotals[code] || 0) + totalQty
        return {
          code,
          qty: totalQty,
          amount: (Number(m.amount) || 0) * sets,
          powder: (Number(m.powder) || 0) * sets,
        }
      })

    const unitCountOneSet = rawModels.reduce((a, m) => a + (Number(m.qty) || 0), 0)
    const sysExWorks = (Number(engSum.subtotal) || 0) * sets
    const sysBodies = (Number(engSum.bodies ?? sys?.breakdown?.totalBodies ?? qSet?.bodies) || 0) * (sys?.breakdown?.totalBodies ? 1 : sets)
    const sysInst = sysIncInst
      ? Number(
          sys?.breakdown?.totalInstallation !== undefined
            ? sys.breakdown.totalInstallation
            : (Number(engSum.installation ?? engSum.rawInstallation ?? 0) * sets),
        )
      : 0
    const sysExtraTot = sysExtraPerUnit * unitCountOneSet * sets

    const sSpNet = (Number(engSum.steel?.sp) || 0) * sets
    const sSpWaste = (Number(engSum.steel?.spWaste) || 0) * sets
    const sSpTot = (Number(engSum.steel?.spTotal) || 0) * sets
    const sSpCost = (Number(engSum.steel?.spCost) || 0) * sets

    const sTrNet = (Number(engSum.trolley?.kg) || 0) * sets
    const sTrWaste = (Number(engSum.trolley?.waste) || 0) * sets
    const sTrTot = (Number(engSum.trolley?.total) || 0) * sets
    const sTrCost = (Number(engSum.trolley?.cost) || 0) * sets

    const sWeightKg = (Number(engSum.totalWeight) || (sSpTot + sTrTot)) * sets
    const sWeightMachKg = (Number(engSum.weightWithMachine) || 0) * sets
    const sPowder = (Number(engSum.powderTotal) || 0) * sets
    const sSteelLab = (Number(engSum.steelLabour ?? engSum.steel?.spLabour) || 0) * sets
    const sFitLab = (Number(engSum.fittingLabour) || 0) * sets
    const sClips = (Number(engSum.clips) || 0) * sets
    const sLabSub = (Number(engSum.labourSubtotal) || 0) * sets
    const sLabTot = (Number(engSum.labourTotal) || 0) * sets

    // Resolve C2C engineering metrics per system
    const cachedC2C = c2cAllSys[idx] || (!isMultiSys ? sum.c2c_summary || sum.c2cSummary : null)
    let c2cSum: any = hasRichEngineeringMetrics(cachedC2C) ? cachedC2C : null
    if (!c2cSum && c2cWbInstance) {
      const mergedC2COv = {
        ...filterCutToCutOverrides(baseSysOv, c2cTplDefs),
        ...(idx === 0 ? (sum.c2c_overrides || {}) : {}),
        ...(sys?.c2c_overrides || {}),
      }
      mergedC2COv['Total cal!N24'] = 0
      mergedC2COv['Total cal!N25'] = 0
      const mergedC2CFO = {
        ...c2cTplFormulas,
        ...(idx === 0 ? (sum.c2c_formula_overrides || {}) : {}),
        ...(sys?.c2c_formula_overrides || {}),
      }
      c2cSum = computeSummarySafely(
        c2cWbInstance,
        filterCutToCutTemplateDefaults(tplDefs, c2cTplDefs),
        { ...tplFormulas, ...c2cTplFormulas },
        mergedC2COv,
        { ...sysFO, ...mergedC2CFO },
        profitPct,
        discountPct,
        sysIncInst,
        sysExtraPerUnit,
      )
    }

    let c2cBaseExLog = 0
    let c2cLab = 0
    let c2cWeight = 0
    if (c2cSum && typeof c2cSum.subtotal === 'number') {
      const labourPerBodyRate = Number(
        baseSysOv['Total cal!B49'] ?? rootInputs['Total cal!B49'] ?? (actualWb ? actualWb.num('Total cal', 'B49') : 250) ?? 250,
      ) || 250
      const c2cInst = sysIncInst ? (sysBodies * (labourPerBodyRate > 0 ? labourPerBodyRate : 250)) : 0
      c2cBaseExLog = (Number(c2cSum.subtotal) || 0) * sets + c2cInst + sysExtraTot
      c2cLab = (Number(c2cSum.labourSubtotal) || 0) * sets
      c2cWeight = (Number(c2cSum.totalWeight) || 0) * sets
    } else if (!isMultiSys && (sum.c2cCostBase !== undefined || sum.c2c_cost_base !== undefined || sum.c2cProfit !== undefined)) {
      const savedTotalC2CBase = Number(sum.c2cCostBase ?? sum.c2c_cost_base ?? (beforeGst - Number(sum.c2cProfit ?? sum.c2c_profit ?? 0))) || 0
      c2cBaseExLog = Math.max(0, savedTotalC2CBase - rawTransport - rawAccommodation)
      c2cLab = Number(sum.c2cLabour ?? sum.c2c_labour ?? sLabSub) || 0
      c2cWeight = Number(sum.c2cSteelWeight ?? sum.c2c_steel_weight ?? sWeightKg) || 0
    } else {
      c2cBaseExLog = sysExWorks + sysInst + sysExtraTot
      c2cLab = sLabSub
      c2cWeight = sWeightKg
    }

    totalSets += sets
    totalBays += bay * sets
    totalBodies += sysBodies
    totalExWorks += sysExWorks
    totalInstallation += sysInst
    totalExtraCharges += sysExtraTot

    spNetKg += sSpNet
    spWasteKg += sSpWaste
    spTotalKg += sSpTot
    spCost += sSpCost
    trolleyNetKg += sTrNet
    trolleyWasteKg += sTrWaste
    trolleyTotalKg += sTrTot
    trolleyCost += sTrCost
    totalWeightKg += sWeightKg
    weightWithMachineKg += sWeightMachKg
    powderTotal += sPowder
    steelLabour += sSteelLab
    fittingLabour += sFitLab
    clipsCost += sClips
    labourSubtotal += sLabSub
    labourTotal += sLabTot

    c2cCostBaseSum += c2cBaseExLog
    c2cLabourSum += c2cLab
    c2cSteelWeightSum += c2cWeight

    return {
      name: sysName,
      bay,
      sets,
      unit,
      exWorks: Math.round(sysExWorks),
      installation: Math.round(sysInst),
      extraTotal: Math.round(sysExtraTot),
      bodies: Math.round(sysBodies),
      spNetKg: Number(sSpNet.toFixed(2)),
      spWasteKg: Number(sSpWaste.toFixed(2)),
      spTotalKg: Number(sSpTot.toFixed(2)),
      spCost: Math.round(sSpCost),
      trolleyNetKg: Number(sTrNet.toFixed(2)),
      trolleyWasteKg: Number(sTrWaste.toFixed(2)),
      trolleyTotalKg: Number(sTrTot.toFixed(2)),
      trolleyCost: Math.round(sTrCost),
      totalWeightKg: Number(sWeightKg.toFixed(2)),
      weightWithMachineKg: Number(sWeightMachKg.toFixed(2)),
      powderTotal: Math.round(sPowder),
      steelLabour: Math.round(sSteelLab),
      fittingLabour: Math.round(sFitLab),
      clipsCost: Math.round(sClips),
      labourSubtotal: Math.round(sLabSub),
      labourTotal: Math.round(sLabTot),
      c2cSteelWeightKg: Number(c2cWeight.toFixed(2)),
      c2cCostBaseExLogistics: Math.round(c2cBaseExLog),
      c2cLabour: Math.round(c2cLab),
      c2cProfit: 0,
      c2cTotal: 0,
      models: modelsList,
    }
  })

  // Allocate quotation-level C2C profit across systems proportionally by Ex-Works / cost share for system drilldown
  const totalSysCostForShare = systemMetrics.reduce((a, s) => a + s.c2cCostBaseExLogistics, 0) || 1
  const fullC2CCostBase = Math.round(c2cCostBaseSum + rawTransport + rawAccommodation)
  const fullC2CProfit = beforeGst > 0
    ? Math.round(beforeGst - fullC2CCostBase)
    : Number(sum.c2cProfit ?? sum.c2c_profit ?? 0) || 0
  const fullC2CLabour = Math.round(c2cLabourSum || Number(sum.c2cLabour ?? sum.c2c_labour ?? labourSubtotal) || 0)
  const fullC2CTotal = Math.round(fullC2CProfit + fullC2CLabour)
  const fullC2CSteel = c2cSteelWeightSum > 0 ? Number(c2cSteelWeightSum.toFixed(2)) : Number(totalWeightKg.toFixed(2))
  const fullC2CRatio = fullC2CSteel > 0 ? Number((fullC2CTotal / fullC2CSteel).toFixed(2)) : 0

  systemMetrics.forEach((s) => {
    const share = s.c2cCostBaseExLogistics / totalSysCostForShare
    const allocatedRev = beforeGst * share
    s.c2cProfit = Math.round(allocatedRev - (s.c2cCostBaseExLogistics + (rawTransport + rawAccommodation) * share))
    s.c2cTotal = Math.round(s.c2cProfit + s.c2cLabour)
  })

  const actualCostBase = Math.round(totalExWorks + totalInstallation + rawTransport + rawAccommodation + totalExtraCharges)
  const actualProfit = beforeGst > 0 ? Math.round(beforeGst - actualCostBase) : 0
  const actualMarginPct = actualCostBase > 0 ? Number(((actualProfit / actualCostBase) * 100).toFixed(2)) : 0
  const c2cProfitPct = beforeGst > 0 ? Number(((fullC2CProfit / beforeGst) * 100).toFixed(2)) : 0
  const c2cMarkupPct = fullC2CCostBase > 0 ? Number(((fullC2CProfit / fullC2CCostBase) * 100).toFixed(2)) : 0
  const preDiscountEst = discountPct > 0 && discountPct < 100 ? beforeGst / (1 - discountPct / 100) : beforeGst
  const discountAmount = Math.max(0, Math.round(preDiscountEst - beforeGst))

  return {
    project: proj,
    id: proj.id,
    name: proj.name,
    qtnNo: ci.qtn_no || '',
    orderNo,
    clientId,
    clientName: resolvedClientName,
    referralSource,
    createdBy: proj.created_by || 'Unknown',
    createdAt: proj.created_at || '',
    updatedAt: proj.updated_at || proj.created_at || '',
    orderStage,
    statusBucket,
    statusLabel,
    isManualGoods: false,
    quotationMode: sum.quotation_mode || 'set_wise',
    systemCount: systemMetrics.length,
    totalSets,
    totalBays,
    totalBodies: Math.round(totalBodies),
    withGst,
    beforeGst,
    gstAmount,
    exWorks: Math.round(totalExWorks),
    installation: Math.round(totalInstallation),
    transport: Math.round(rawTransport),
    accommodation: Math.round(rawAccommodation),
    extraCharges: Math.round(totalExtraCharges),
    discountPct,
    discountAmount,
    profitPct,
    actualCostBase,
    actualProfit,
    actualMarginPct,
    c2cCostBase: fullC2CCostBase,
    c2cProfit: fullC2CProfit,
    c2cProfitPct,
    c2cMarkupPct,
    c2cLabour: fullC2CLabour,
    c2cTotal: fullC2CTotal,
    c2cRatio: fullC2CRatio,
    c2cSteelWeightKg: fullC2CSteel,
    spNetKg: Number(spNetKg.toFixed(2)),
    spWasteKg: Number(spWasteKg.toFixed(2)),
    spTotalKg: Number(spTotalKg.toFixed(2)),
    spCost: Math.round(spCost),
    trolleyNetKg: Number(trolleyNetKg.toFixed(2)),
    trolleyWasteKg: Number(trolleyWasteKg.toFixed(2)),
    trolleyTotalKg: Number(trolleyTotalKg.toFixed(2)),
    trolleyCost: Math.round(trolleyCost),
    totalWeightKg: Number(totalWeightKg.toFixed(2)),
    weightWithMachineKg: Number(weightWithMachineKg.toFixed(2)),
    powderTotal: Math.round(powderTotal),
    steelLabour: Math.round(steelLabour),
    fittingLabour: Math.round(fittingLabour),
    clipsCost: Math.round(clipsCost),
    labourSubtotal: Math.round(labourSubtotal),
    labourTotal: Math.round(labourTotal),
    modelTotals,
    systems: systemMetrics,
  }
}

export function aggregateOrderAnalytics(rows: OrderMetricRow[], allScopeRows?: OrderMetricRow[]): AggregatedOrderAnalytics {
  const compareSource = allScopeRows || rows
  let wonCount = 0
  let lossCount = 0
  let negotiatingCount = 0
  let quotedCount = 0
  let wonValueWithGst = 0
  let wonValueBeforeGst = 0
  let wonC2CProfit = 0
  let wonActualProfit = 0
  let wonSteelKg = 0
  let lossValueWithGst = 0
  let lossValueBeforeGst = 0
  let lossC2CProfit = 0
  let lossActualProfit = 0
  let lossSteelKg = 0

  const stageCounts: Record<OrderAnalyticsStage, number> = {
    pending_order: 0,
    manufacturing: 0,
    ready: 0,
    on_hold: 0,
    dispatched: 0,
    completed: 0,
    won: 0,
    negotiating: 0,
    quoted: 0,
    cancelled: 0,
    loss: 0,
  }
  for (const r of compareSource) {
    stageCounts[r.orderStage] = (stageCounts[r.orderStage] || 0) + 1
    if (r.statusBucket === 'won') {
      wonCount += 1
      wonValueWithGst += r.withGst
      wonValueBeforeGst += r.beforeGst
      wonC2CProfit += r.c2cProfit
      wonActualProfit += r.actualProfit
      wonSteelKg += r.totalWeightKg
    } else if (r.statusBucket === 'loss') {
      lossCount += 1
      lossValueWithGst += r.withGst
      lossValueBeforeGst += r.beforeGst
      lossC2CProfit += r.c2cProfit
      lossActualProfit += r.actualProfit
      lossSteelKg += r.totalWeightKg
    } else if (r.statusBucket === 'negotiating') {
      negotiatingCount += 1
    } else {
      quotedCount += 1
    }
  }

  const closedCount = wonCount + lossCount
  const winRatePct = closedCount > 0 ? Number(((wonCount / closedCount) * 100).toFixed(1)) : 0

  let totalWithGst = 0
  let totalBeforeGst = 0
  let totalGst = 0
  let totalExWorks = 0
  let totalInstallation = 0
  let totalTransport = 0
  let totalAccommodation = 0
  let totalExtraCharges = 0
  let totalDiscountAmount = 0
  let totalActualCostBase = 0
  let totalActualProfit = 0
  let totalC2CCostBase = 0
  let totalC2CProfit = 0
  let totalC2CLabour = 0
  let totalC2CTotal = 0
  let totalC2CSteelKg = 0

  let totalSpNetKg = 0
  let totalSpWasteKg = 0
  let totalSpKg = 0
  let totalSpCost = 0
  let totalTrolleyNetKg = 0
  let totalTrolleyWasteKg = 0
  let totalTrolleyKg = 0
  let totalTrolleyCost = 0
  let totalSteelKg = 0
  let totalWeightWithMachineKg = 0
  let totalPowderCost = 0
  let totalSteelLabour = 0
  let totalFittingLabour = 0
  let totalClipsCost = 0
  let totalLabourSubtotal = 0
  let totalLabourAll = 0
  let totalSets = 0
  let totalBays = 0
  let totalBodies = 0
  const modelQuantities: Record<string, number> = { DFMU: 0, SFMU: 0, SFFU: 0, DFFU: 0, 'DFMU-D': 0 }

  for (const r of rows) {
    totalWithGst += r.withGst
    totalBeforeGst += r.beforeGst
    totalGst += r.gstAmount
    totalExWorks += r.exWorks
    totalInstallation += r.installation
    totalTransport += r.transport
    totalAccommodation += r.accommodation
    totalExtraCharges += r.extraCharges
    totalDiscountAmount += r.discountAmount
    totalActualCostBase += r.actualCostBase
    totalActualProfit += r.actualProfit
    totalC2CCostBase += r.c2cCostBase
    totalC2CProfit += r.c2cProfit
    totalC2CLabour += r.c2cLabour
    totalC2CTotal += r.c2cTotal
    totalC2CSteelKg += r.c2cSteelWeightKg

    totalSpNetKg += r.spNetKg
    totalSpWasteKg += r.spWasteKg
    totalSpKg += r.spTotalKg
    totalSpCost += r.spCost
    totalTrolleyNetKg += r.trolleyNetKg
    totalTrolleyWasteKg += r.trolleyWasteKg
    totalTrolleyKg += r.trolleyTotalKg
    totalTrolleyCost += r.trolleyCost
    totalSteelKg += r.totalWeightKg
    totalWeightWithMachineKg += r.weightWithMachineKg
    totalPowderCost += r.powderTotal
    totalSteelLabour += r.steelLabour
    totalFittingLabour += r.fittingLabour
    totalClipsCost += r.clipsCost
    totalLabourSubtotal += r.labourSubtotal
    totalLabourAll += r.labourTotal
    totalSets += r.totalSets
    totalBays += r.totalBays
    totalBodies += r.totalBodies

    for (const [mCode, q] of Object.entries(r.modelTotals || {})) {
      modelQuantities[mCode] = (modelQuantities[mCode] || 0) + (Number(q) || 0)
    }
  }

  const avgActualMarginPct = totalActualCostBase > 0
    ? Number(((totalActualProfit / totalActualCostBase) * 100).toFixed(2))
    : 0
  const avgActualProfitOnSalesPct = totalBeforeGst > 0
    ? Number(((totalActualProfit / totalBeforeGst) * 100).toFixed(2))
    : 0
  const avgC2CMarginPct = totalBeforeGst > 0
    ? Number(((totalC2CProfit / totalBeforeGst) * 100).toFixed(2))
    : 0
  const avgC2CMarkupPct = totalC2CCostBase > 0
    ? Number(((totalC2CProfit / totalC2CCostBase) * 100).toFixed(2))
    : 0
  const wonC2CMarginPct = wonValueBeforeGst > 0
    ? Number(((wonC2CProfit / wonValueBeforeGst) * 100).toFixed(2))
    : 0
  const wonActualMarginPct = wonValueBeforeGst > 0
    ? Number(((wonActualProfit / wonValueBeforeGst) * 100).toFixed(2))
    : 0
  const lossC2CMarginPct = lossValueBeforeGst > 0
    ? Number(((lossC2CProfit / lossValueBeforeGst) * 100).toFixed(2))
    : 0
  const lossActualMarginPct = lossValueBeforeGst > 0
    ? Number(((lossActualProfit / lossValueBeforeGst) * 100).toFixed(2))
    : 0
  const weightedC2CRatio = totalC2CSteelKg > 0
    ? Number((totalC2CTotal / totalC2CSteelKg).toFixed(2))
    : 0

  return {
    orderCount: rows.length,
    wonCount,
    lossCount,
    negotiatingCount,
    quotedCount,
    stageCounts,
    winRatePct,
    wonValueWithGst: Math.round(wonValueWithGst),
    wonValueBeforeGst: Math.round(wonValueBeforeGst),
    wonC2CProfit: Math.round(wonC2CProfit),
    wonC2CMarginPct,
    wonActualProfit: Math.round(wonActualProfit),
    wonActualMarginPct,
    wonSteelKg: Number(wonSteelKg.toFixed(2)),
    lossValueWithGst: Math.round(lossValueWithGst),
    lossValueBeforeGst: Math.round(lossValueBeforeGst),
    lossC2CProfit: Math.round(lossC2CProfit),
    lossC2CMarginPct,
    lossActualProfit: Math.round(lossActualProfit),
    lossActualMarginPct,
    lossSteelKg: Number(lossSteelKg.toFixed(2)),
    totalWithGst: Math.round(totalWithGst),
    totalBeforeGst: Math.round(totalBeforeGst),
    totalGst: Math.round(totalGst),
    totalExWorks: Math.round(totalExWorks),
    totalInstallation: Math.round(totalInstallation),
    totalTransport: Math.round(totalTransport),
    totalAccommodation: Math.round(totalAccommodation),
    totalExtraCharges: Math.round(totalExtraCharges),
    totalDiscountAmount: Math.round(totalDiscountAmount),
    totalActualCostBase: Math.round(totalActualCostBase),
    totalActualProfit: Math.round(totalActualProfit),
    avgActualMarginPct,
    avgActualProfitOnSalesPct,
    totalC2CCostBase: Math.round(totalC2CCostBase),
    totalC2CProfit: Math.round(totalC2CProfit),
    avgC2CMarginPct,
    avgC2CMarkupPct,
    totalC2CLabour: Math.round(totalC2CLabour),
    totalC2CTotal: Math.round(totalC2CTotal),
    weightedC2CRatio,
    totalC2CSteelKg: Number(totalC2CSteelKg.toFixed(2)),
    totalSpNetKg: Number(totalSpNetKg.toFixed(2)),
    totalSpWasteKg: Number(totalSpWasteKg.toFixed(2)),
    totalSpKg: Number(totalSpKg.toFixed(2)),
    totalSpCost: Math.round(totalSpCost),
    totalTrolleyNetKg: Number(totalTrolleyNetKg.toFixed(2)),
    totalTrolleyWasteKg: Number(totalTrolleyWasteKg.toFixed(2)),
    totalTrolleyKg: Number(totalTrolleyKg.toFixed(2)),
    totalTrolleyCost: Math.round(totalTrolleyCost),
    totalSteelKg: Number(totalSteelKg.toFixed(2)),
    totalSteelTons: Number((totalSteelKg / 1000).toFixed(3)),
    totalWeightWithMachineKg: Number(totalWeightWithMachineKg.toFixed(2)),
    totalPowderCost: Math.round(totalPowderCost),
    totalSteelLabour: Math.round(totalSteelLabour),
    totalFittingLabour: Math.round(totalFittingLabour),
    totalClipsCost: Math.round(totalClipsCost),
    totalLabourSubtotal: Math.round(totalLabourSubtotal),
    totalLabourAll: Math.round(totalLabourAll),
    totalSets,
    totalBays,
    totalBodies,
    modelQuantities,
  }
}

export function buildProfitSteelAnalyticsWorkbook({
  rows,
  analytics,
  filterLabel,
  orgName = 'Myriad Storage Systems',
}: {
  rows: OrderMetricRow[]
  analytics: AggregatedOrderAnalytics
  filterLabel: string
  orgName?: string
}) {
  const wbOut = XLSX.utils.book_new()
  const THIN = {
    top: { style: 'thin', color: { rgb: 'CBD5E1' } },
    bottom: { style: 'thin', color: { rgb: 'CBD5E1' } },
    left: { style: 'thin', color: { rgb: 'CBD5E1' } },
    right: { style: 'thin', color: { rgb: 'CBD5E1' } },
  }
  const HDR_STYLE = {
    font: { bold: true, color: { rgb: 'FFFFFF' }, sz: 10 },
    fill: { fgColor: { rgb: '1E3A8A' } },
    alignment: { horizontal: 'center', vertical: 'center', wrapText: true },
    border: THIN,
  }
  const SEC_STYLE = {
    font: { bold: true, color: { rgb: '0F172A' }, sz: 11 },
    fill: { fgColor: { rgb: 'E2E8F0' } },
    alignment: { horizontal: 'left', vertical: 'center' },
    border: THIN,
  }
  const TOT_STYLE = {
    font: { bold: true, color: { rgb: '0F172A' }, sz: 10 },
    fill: { fgColor: { rgb: 'DBEAFE' } },
    border: THIN,
  }
  const INR_FMT = '"₹"#,##0;[Red]-"₹"#,##0;"-"'
  const PCT_FMT = '0.00%'
  const KG_FMT = '#,##0.00" kg"'
  const MT_FMT = '0.000" MT"'
  const RATIO_FMT = '"₹"#,##0.00"/kg"'
  const INT_FMT = '#,##0'

  const colName = (idx: number) => XLSX.utils.encode_col(idx)
  const setCell = (ws: any, ref: string, opts: { f?: string; fmt?: string; s?: any }) => {
    if (!ws[ref]) return
    if (opts.f) ws[ref].f = opts.f
    ws[ref].s = {
      ...(ws[ref].s || {}),
      ...(opts.s || {}),
      ...(opts.fmt ? { numFmt: opts.fmt } : {}),
    }
  }

  // =========================================================================
  // SHEET 2 DATA FIRST (so Executive Summary links cleanly via cell ranges)
  // =========================================================================
  const ordersHeader = [
    'Sl',                  // 0 A
    'Status',              // 1 B
    'Quotation Name',      // 2 C
    'QTN No',              // 3 D
    'Client / Buyer',      // 4 E
    'Staff',               // 5 F
    'Date',                // 6 G
    'Systems',             // 7 H
    'Bays',                // 8 I
    'Sets',                // 9 J
    'Bodies',              // 10 K
    'Before GST (₹)',      // 11 L
    '18% GST (₹)',         // 12 M
    'Order Value Incl. GST (₹)', // 13 N
    'Ex-Works (₹)',        // 14 O
    'Transport (₹)',       // 15 P
    'Accommodation (₹)',   // 16 Q
    'Installation (₹)',    // 17 R
    'Extra Charges (₹)',   // 18 S
    'Actual Cost Base (₹)',// 19 T (=O+P+Q+R+S)
    'Actual Profit (₹)',   // 20 U (=L-T)
    'Actual Profit %',     // 21 V (=IF(T>0,U/T,0))
    'C2C Cost Base (₹)',   // 22 W
    'C2C Profit (₹)',      // 23 X (=IF(W>0,L-W,0))
    'C2C Profit % (Net)',  // 24 Y (=IF(L>0,X/L,0))
    'C2C Markup %',        // 25 Z (=IF(W>0,X/W,0))
    'C2C Labour (₹)',      // 26 AA
    'C2C Total (₹)',       // 27 AB (=X+AA)
    'C2C Ratio (₹/kg)',    // 28 AC (=IF(AI>0,AB/AI,0))
    'SP Steel Net (kg)',   // 29 AD
    'SP Steel Waste (kg)', // 30 AE
    'SP Steel Total (kg)', // 31 AF (=AD+AE)
    'Trolley Net (kg)',    // 32 AG
    'Trolley Waste (kg)',  // 33 AH
    'Trolley Total (kg)',  // 34 AI (=AG+AH)
    'Total Steel (kg)',    // 35 AJ (=AF+AI)
    'Total Steel (MT)',    // 36 AK (=AJ/1000)
    'Weight w/ Machine (kg)', // 37 AL
    'SP Steel Cost (₹)',   // 38 AM
    'Trolley Cost (₹)',    // 39 AN
    'Powder Coating (₹)',  // 40 AO
    'Steel Labour (₹)',    // 41 AP
    'Fitting Labour (₹)',  // 42 AQ
    'Total Labour (₹)',    // 43 AR
    'DFMU',                // 44 AS
    'SFMU',                // 45 AT
    'SFFU',                // 46 AU
    'DFFU',                // 47 AV
    'DFMU-D',              // 48 AW
    'Order No',            // 49 AX
    'Reference',           // 50 AY
  ]

  const lastOrderRow = rows.length + 1
  const totalOrderRow = lastOrderRow + 1

  const orderDataRows = rows.map((r, i) => [
    i + 1,
    r.statusLabel,
    r.name,
    r.qtnNo || '',
    r.clientName,
    r.createdBy,
    r.createdAt ? r.createdAt.slice(0, 10) : '',
    r.systemCount,
    r.totalBays,
    r.totalSets,
    r.totalBodies,
    r.beforeGst,
    r.gstAmount,
    r.withGst,
    r.exWorks,
    r.transport,
    r.accommodation,
    r.installation,
    r.extraCharges,
    r.actualCostBase,
    r.actualProfit,
    r.actualCostBase > 0 ? Number((r.actualProfit / r.actualCostBase).toFixed(4)) : 0,
    r.c2cCostBase,
    r.c2cProfit,
    r.beforeGst > 0 ? Number((r.c2cProfit / r.beforeGst).toFixed(4)) : 0,
    r.c2cCostBase > 0 ? Number((r.c2cProfit / r.c2cCostBase).toFixed(4)) : 0,
    r.c2cLabour,
    r.c2cTotal,
    r.c2cRatio,
    r.spNetKg,
    r.spWasteKg,
    r.spTotalKg,
    r.trolleyNetKg,
    r.trolleyWasteKg,
    r.trolleyTotalKg,
    r.totalWeightKg,
    Number((r.totalWeightKg / 1000).toFixed(3)),
    r.weightWithMachineKg,
    r.spCost,
    r.trolleyCost,
    r.powderTotal,
    r.steelLabour,
    r.fittingLabour,
    r.labourSubtotal,
    r.modelTotals.DFMU || 0,
    r.modelTotals.SFMU || 0,
    r.modelTotals.SFFU || 0,
    r.modelTotals.DFFU || 0,
    r.modelTotals['DFMU-D'] || 0,
    r.orderNo || '',
    r.referralSource || '',
  ])

  const orderTotalsArr: any[] = [
    '',
    'TOTAL',
    `${analytics.orderCount} Orders`,
    '',
    '',
    '',
    '',
    analytics.orderCount > 0 ? rows.reduce((a, r) => a + r.systemCount, 0) : 0,
    analytics.totalBays,
    analytics.totalSets,
    analytics.totalBodies,
    analytics.totalBeforeGst,
    analytics.totalGst,
    analytics.totalWithGst,
    analytics.totalExWorks,
    analytics.totalTransport,
    analytics.totalAccommodation,
    analytics.totalInstallation,
    analytics.totalExtraCharges,
    analytics.totalActualCostBase,
    analytics.totalActualProfit,
    analytics.totalActualCostBase > 0 ? Number((analytics.totalActualProfit / analytics.totalActualCostBase).toFixed(4)) : 0,
    analytics.totalC2CCostBase,
    analytics.totalC2CProfit,
    analytics.totalBeforeGst > 0 ? Number((analytics.totalC2CProfit / analytics.totalBeforeGst).toFixed(4)) : 0,
    analytics.totalC2CCostBase > 0 ? Number((analytics.totalC2CProfit / analytics.totalC2CCostBase).toFixed(4)) : 0,
    analytics.totalC2CLabour,
    analytics.totalC2CTotal,
    analytics.weightedC2CRatio,
    analytics.totalSpNetKg,
    analytics.totalSpWasteKg,
    analytics.totalSpKg,
    analytics.totalTrolleyNetKg,
    analytics.totalTrolleyWasteKg,
    analytics.totalTrolleyKg,
    analytics.totalSteelKg,
    analytics.totalSteelTons,
    analytics.totalWeightWithMachineKg,
    analytics.totalSpCost,
    analytics.totalTrolleyCost,
    analytics.totalPowderCost,
    analytics.totalSteelLabour,
    analytics.totalFittingLabour,
    analytics.totalLabourSubtotal,
    analytics.modelQuantities.DFMU || 0,
    analytics.modelQuantities.SFMU || 0,
    analytics.modelQuantities.SFFU || 0,
    analytics.modelQuantities.DFFU || 0,
    analytics.modelQuantities['DFMU-D'] || 0,
    '',
    '',
  ]

  const ordersWs = XLSX.utils.aoa_to_sheet([ordersHeader, ...orderDataRows, orderTotalsArr])

  const colFormatsOrders: Record<number, string> = {
    7: INT_FMT, 8: INT_FMT, 9: INT_FMT, 10: INT_FMT,
    11: INR_FMT, 12: INR_FMT, 13: INR_FMT, 14: INR_FMT, 15: INR_FMT, 16: INR_FMT, 17: INR_FMT, 18: INR_FMT, 19: INR_FMT, 20: INR_FMT,
    21: PCT_FMT, 22: INR_FMT, 23: INR_FMT, 24: PCT_FMT, 25: PCT_FMT, 26: INR_FMT, 27: INR_FMT, 28: RATIO_FMT,
    29: KG_FMT, 30: KG_FMT, 31: KG_FMT, 32: KG_FMT, 33: KG_FMT, 34: KG_FMT, 35: KG_FMT, 36: MT_FMT, 37: KG_FMT,
    38: INR_FMT, 39: INR_FMT, 40: INR_FMT, 41: INR_FMT, 42: INR_FMT, 43: INR_FMT,
    44: INT_FMT, 45: INT_FMT, 46: INT_FMT, 47: INT_FMT, 48: INT_FMT,
  }

  for (let c = 0; c < ordersHeader.length; c++) {
    setCell(ordersWs, `${colName(c)}1`, { s: HDR_STYLE })
  }

  rows.forEach((r, idx) => {
    const excelR = idx + 2
    const rowBg = idx % 2 === 0 ? 'FFFFFF' : 'F8FAFC'
    for (let c = 0; c < ordersHeader.length; c++) {
      const ref = `${colName(c)}${excelR}`
      const isStatus = c === 1
      const statusFill = r.statusBucket === 'won' ? 'DCFCE7' : r.statusBucket === 'loss' ? 'FEE2E2' : 'E0E7FF'
      const statusTxt = r.statusBucket === 'won' ? '166534' : r.statusBucket === 'loss' ? '991B1B' : '3730A3'
      setCell(ordersWs, ref, {
        fmt: colFormatsOrders[c],
        s: {
          border: THIN,
          fill: { fgColor: { rgb: isStatus ? statusFill : rowBg } },
          font: {
            sz: 10,
            bold: isStatus || c === 2 || c === 23 || c === 35,
            color: { rgb: isStatus ? statusTxt : (c === 23 && r.c2cProfit < 0 ? 'B91C1C' : '0F172A') },
          },
          alignment: {
            horizontal: c === 0 || c === 1 || c === 6 ? 'center' : (c >= 7 ? 'right' : 'left'),
            vertical: 'center',
          },
        },
      })
    }
    if (!r.isManualGoods) {
      setCell(ordersWs, `M${excelR}`, { f: `ROUND(L${excelR}*0.18,0)`, fmt: INR_FMT })
      setCell(ordersWs, `N${excelR}`, { f: `L${excelR}+M${excelR}`, fmt: INR_FMT })
      setCell(ordersWs, `T${excelR}`, { f: `O${excelR}+P${excelR}+Q${excelR}+R${excelR}+S${excelR}`, fmt: INR_FMT })
      setCell(ordersWs, `U${excelR}`, { f: `L${excelR}-T${excelR}`, fmt: INR_FMT })
      setCell(ordersWs, `V${excelR}`, { f: `IF(T${excelR}>0,U${excelR}/T${excelR},0)`, fmt: PCT_FMT })
      setCell(ordersWs, `X${excelR}`, { f: `IF(W${excelR}>0,L${excelR}-W${excelR},0)`, fmt: INR_FMT })
      setCell(ordersWs, `Y${excelR}`, { f: `IF(L${excelR}>0,X${excelR}/L${excelR},0)`, fmt: PCT_FMT })
      setCell(ordersWs, `Z${excelR}`, { f: `IF(W${excelR}>0,X${excelR}/W${excelR},0)`, fmt: PCT_FMT })
      setCell(ordersWs, `AB${excelR}`, { f: `X${excelR}+AA${excelR}`, fmt: INR_FMT })
      setCell(ordersWs, `AC${excelR}`, { f: `IF(AJ${excelR}>0,AB${excelR}/AJ${excelR},0)`, fmt: RATIO_FMT })
      setCell(ordersWs, `AF${excelR}`, { f: `AD${excelR}+AE${excelR}`, fmt: KG_FMT })
      setCell(ordersWs, `AI${excelR}`, { f: `AG${excelR}+AH${excelR}`, fmt: KG_FMT })
      if (Math.abs((r.spTotalKg + r.trolleyTotalKg) - r.totalWeightKg) < 0.15) {
        setCell(ordersWs, `AJ${excelR}`, { f: `AF${excelR}+AI${excelR}`, fmt: KG_FMT })
      }
      setCell(ordersWs, `AK${excelR}`, { f: `AJ${excelR}/1000`, fmt: MT_FMT })
    }
  })

  if (rows.length > 0) {
    for (let c = 0; c < ordersHeader.length; c++) {
      const colL = colName(c)
      const ref = `${colL}${totalOrderRow}`
      setCell(ordersWs, ref, { fmt: colFormatsOrders[c], s: TOT_STYLE })
      if (c >= 7 && c <= 48 && ![21, 24, 25, 28, 36].includes(c)) {
        setCell(ordersWs, ref, { f: `SUM(${colL}2:${colL}${lastOrderRow})`, fmt: colFormatsOrders[c] })
      }
    }
    setCell(ordersWs, `V${totalOrderRow}`, { f: `IF(T${totalOrderRow}>0,U${totalOrderRow}/T${totalOrderRow},0)`, fmt: PCT_FMT })
    setCell(ordersWs, `Y${totalOrderRow}`, { f: `IF(L${totalOrderRow}>0,X${totalOrderRow}/L${totalOrderRow},0)`, fmt: PCT_FMT })
    setCell(ordersWs, `Z${totalOrderRow}`, { f: `IF(W${totalOrderRow}>0,X${totalOrderRow}/W${totalOrderRow},0)`, fmt: PCT_FMT })
    setCell(ordersWs, `AC${totalOrderRow}`, { f: `IF(AJ${totalOrderRow}>0,AB${totalOrderRow}/AJ${totalOrderRow},0)`, fmt: RATIO_FMT })
    setCell(ordersWs, `AK${totalOrderRow}`, { f: `AJ${totalOrderRow}/1000`, fmt: MT_FMT })
  }

  ordersWs['!cols'] = ordersHeader.map((_, idx) => ({
    wch: idx === 2 || idx === 4 ? 26 : idx === 3 ? 22 : idx === 0 ? 5 : 15,
  }))
  ordersWs['!views'] = [{ state: 'frozen', ySplit: 1, showGridLines: true }]
  ordersWs['!pageSetup'] = { paperSize: 9, orientation: 'landscape', fitToWidth: 1, fitToHeight: 0 }

  // =========================================================================
  // SHEET 1: EXECUTIVE SUMMARY (Live formula links into Orders Breakdown)
  // =========================================================================
  const oRange = (colL: string) => `'Orders Breakdown'!${colL}2:${colL}${lastOrderRow}`
  const oTot = (colL: string) => `'Orders Breakdown'!${colL}${totalOrderRow}`
  const hasOrders = rows.length > 0

  const execRows: any[][] = [
    [`${orgName} — Order Profit, Steel & Cost Analytics`, '', '', '', ''],
    [`Filter Scope: ${filterLabel}`, `Generated: ${new Date().toLocaleDateString('en-IN')}`, `Orders: ${analytics.orderCount}`, '', ''],
    [],
    ['COMMERCIAL & PROFIT SUMMARY (SELECTED ORDERS)', 'Amount / Metric', 'Formula / Notes', 'WON Orders', 'LOST Orders'],
    ['Orders Count', analytics.orderCount, 'Total filtered quotations', analytics.wonCount, analytics.lossCount],
    ['Net Revenue (Excl. GST)', analytics.totalBeforeGst, 'Before 18% GST', analytics.wonValueBeforeGst, analytics.lossValueBeforeGst],
    ['GST @ 18%', analytics.totalGst, '18% tax across orders', Math.round(analytics.wonValueBeforeGst * 0.18), Math.round(analytics.lossValueBeforeGst * 0.18)],
    ['Order Value (Incl. GST)', analytics.totalWithGst, 'Net Revenue + 18% GST', analytics.wonValueWithGst, analytics.lossValueWithGst],
    ['Ex-Works Subtotal', analytics.totalExWorks, 'Base unit ex-works', '', ''],
    ['Total Transportation (Trans)', analytics.totalTransport, 'Combined freight across orders', '', ''],
    ['Total Accommodation (Acco)', analytics.totalAccommodation, 'Combined boarding/lodging', '', ''],
    ['Total Installation', analytics.totalInstallation, 'Site installation charges', '', ''],
    ['Extra Charges', analytics.totalExtraCharges, 'Other extra charges', '', ''],
    ['Actual Direct Cost Base', analytics.totalActualCostBase, 'Ex-Works + Trans + Acco + Inst + Extra', '', ''],
    ['Actual Quotation Profit (₹)', analytics.totalActualProfit, 'Net Revenue - Actual Cost Base', analytics.wonActualProfit, analytics.lossActualProfit],
    ['Actual Profit Margin %', analytics.avgActualMarginPct / 100, 'Actual Profit / Actual Cost Base', '', ''],
    ['C2C Cost Base (₹)', analytics.totalC2CCostBase, 'Cut-to-Cut engineering cost base', '', ''],
    ['Cut-to-Cut (C2C) Profit (₹)', analytics.totalC2CProfit, 'Net Revenue - C2C Cost Base', analytics.wonC2CProfit, analytics.lossC2CProfit],
    ['C2C Profit Margin % (on Revenue)', analytics.avgC2CMarginPct / 100, 'C2C Profit / Net Revenue (Excl. GST)', analytics.wonC2CMarginPct / 100, analytics.lossC2CMarginPct / 100],
    ['C2C Markup % (on C2C Cost)', analytics.avgC2CMarkupPct / 100, 'C2C Profit / C2C Cost Base', '', ''],
    ['C2C Labour (₹)', analytics.totalC2CLabour, 'C2C factory labour', '', ''],
    ['C2C Total (Profit + Labour)', analytics.totalC2CTotal, 'C2C Profit + C2C Labour', '', ''],
    ['Weighted C2C Ratio (₹/kg)', analytics.weightedC2CRatio, 'C2C Total / Total Steel Weight', '', ''],
    ['Win Rate % (Won / (Won + Lost))', analytics.winRatePct / 100, 'Closed order conversion rate', '', ''],
    [],
    ['STEEL, MATERIAL & LABOUR BREAKDOWN', 'Total Quantity / Cost', 'Formula / Notes', '', ''],
    ['SP Steel Net (kg)', analytics.totalSpNetKg, 'Sheet & Section net steel', '', ''],
    ['SP Steel Wastage 7% (kg)', analytics.totalSpWasteKg, 'Allowance wastage', '', ''],
    ['SP Steel Total (kg)', analytics.totalSpKg, 'Net + Wastage', '', ''],
    ['SP Steel Cost (₹)', analytics.totalSpCost, 'Sheet & section raw cost', '', ''],
    ['Trolley Steel Net (kg)', analytics.totalTrolleyNetKg, 'Trolley section net steel', '', ''],
    ['Trolley Steel Wastage (kg)', analytics.totalTrolleyWasteKg, 'Trolley wastage', '', ''],
    ['Trolley Steel Total (kg)', analytics.totalTrolleyKg, 'Trolley net + wastage', '', ''],
    ['Trolley Steel Cost (₹)', analytics.totalTrolleyCost, 'Trolley raw cost', '', ''],
    ['TOTAL STEEL REQUIRED (kg)', analytics.totalSteelKg, 'SP Total + Trolley Total', analytics.wonSteelKg, analytics.lossSteelKg],
    ['TOTAL STEEL REQUIRED (Metric Tons)', analytics.totalSteelTons, 'Total Steel kg / 1000', Number((analytics.wonSteelKg / 1000).toFixed(3)), Number((analytics.lossSteelKg / 1000).toFixed(3))],
    ['Weight With Machine (kg)', analytics.totalWeightWithMachineKg, 'Steel + mechanical drives', '', ''],
    ['Powder Coating Cost (₹)', analytics.totalPowderCost, 'Finish & powder coating', '', ''],
    ['Steel Labour (₹)', analytics.totalSteelLabour, 'Fabrication labour', '', ''],
    ['Fitting Labour (₹)', analytics.totalFittingLabour, 'Fitting & assembly labour', '', ''],
    ['Factory Labour Subtotal (₹)', analytics.totalLabourSubtotal, 'Total factory labour', '', ''],
    ['Total Bays / Sets / Bodies', `${analytics.totalBays} Bays · ${analytics.totalSets} Sets · ${analytics.totalBodies} Bodies`, 'Order capacity summary', '', ''],
    ['Model Quantities (DFMU / SFMU / SFFU / DFFU / DFMU-D)', `${analytics.modelQuantities.DFMU || 0} / ${analytics.modelQuantities.SFMU || 0} / ${analytics.modelQuantities.SFFU || 0} / ${analytics.modelQuantities.DFFU || 0} / ${analytics.modelQuantities['DFMU-D'] || 0}`, 'Total compactor units', '', ''],
  ]

  const execWs = XLSX.utils.aoa_to_sheet(execRows)
  execWs['!merges'] = [
    { s: { r: 0, c: 0 }, e: { r: 0, c: 4 } },
  ]
  for (let c = 0; c < 5; c++) {
    setCell(execWs, `${colName(c)}1`, {
      s: { font: { bold: true, sz: 13, color: { rgb: 'FFFFFF' } }, fill: { fgColor: { rgb: '0F172A' } }, alignment: { horizontal: 'left', vertical: 'center' } },
    })
    setCell(execWs, `${colName(c)}4`, { s: HDR_STYLE })
    setCell(execWs, `${colName(c)}26`, { s: HDR_STYLE })
  }

  for (let r = 5; r <= 43; r++) {
    if (r === 25 || r === 26) continue
    for (let c = 0; c < 5; c++) {
      setCell(execWs, `${colName(c)}${r}`, {
        s: {
          border: THIN,
          font: { sz: 10, bold: c === 0 || c === 1 || r === 18 || r === 35 || r === 36 },
          alignment: { horizontal: c === 1 || c >= 3 ? 'right' : 'left', vertical: 'center' },
          fill: { fgColor: { rgb: r % 2 === 0 ? 'F8FAFC' : 'FFFFFF' } },
        },
      })
    }
  }

  if (hasOrders) {
    setCell(execWs, 'B5', { f: `COUNTA(${oRange('A')})`, fmt: INT_FMT })
    setCell(execWs, 'D5', { f: `COUNTIF(${oRange('B')},"WON")`, fmt: INT_FMT })
    setCell(execWs, 'E5', { f: `COUNTIF(${oRange('B')},"LOST")`, fmt: INT_FMT })

    setCell(execWs, 'B6', { f: oTot('L'), fmt: INR_FMT })
    setCell(execWs, 'D6', { f: `SUMIF(${oRange('B')},"WON",${oRange('L')})`, fmt: INR_FMT })
    setCell(execWs, 'E6', { f: `SUMIF(${oRange('B')},"LOST",${oRange('L')})`, fmt: INR_FMT })

    setCell(execWs, 'B7', { f: oTot('M'), fmt: INR_FMT })
    setCell(execWs, 'D7', { f: `SUMIF(${oRange('B')},"WON",${oRange('M')})`, fmt: INR_FMT })
    setCell(execWs, 'E7', { f: `SUMIF(${oRange('B')},"LOST",${oRange('M')})`, fmt: INR_FMT })

    setCell(execWs, 'B8', { f: oTot('N'), fmt: INR_FMT })
    setCell(execWs, 'D8', { f: `SUMIF(${oRange('B')},"WON",${oRange('N')})`, fmt: INR_FMT })
    setCell(execWs, 'E8', { f: `SUMIF(${oRange('B')},"LOST",${oRange('N')})`, fmt: INR_FMT })

    setCell(execWs, 'B9', { f: oTot('O'), fmt: INR_FMT })
    setCell(execWs, 'B10', { f: oTot('P'), fmt: INR_FMT })
    setCell(execWs, 'B11', { f: oTot('Q'), fmt: INR_FMT })
    setCell(execWs, 'B12', { f: oTot('R'), fmt: INR_FMT })
    setCell(execWs, 'B13', { f: oTot('S'), fmt: INR_FMT })
    setCell(execWs, 'B14', { f: oTot('T'), fmt: INR_FMT })
    setCell(execWs, 'B15', { f: oTot('U'), fmt: INR_FMT })
    setCell(execWs, 'D15', { f: `SUMIF(${oRange('B')},"WON",${oRange('U')})`, fmt: INR_FMT })
    setCell(execWs, 'E15', { f: `SUMIF(${oRange('B')},"LOST",${oRange('U')})`, fmt: INR_FMT })
    setCell(execWs, 'B16', { f: 'IF(B14>0,B15/B14,0)', fmt: PCT_FMT })

    setCell(execWs, 'B17', { f: oTot('W'), fmt: INR_FMT })
    setCell(execWs, 'B18', { f: oTot('X'), fmt: INR_FMT })
    setCell(execWs, 'D18', { f: `SUMIF(${oRange('B')},"WON",${oRange('X')})`, fmt: INR_FMT })
    setCell(execWs, 'E18', { f: `SUMIF(${oRange('B')},"LOST",${oRange('X')})`, fmt: INR_FMT })
    setCell(execWs, 'B19', { f: 'IF(B6>0,B18/B6,0)', fmt: PCT_FMT })
    setCell(execWs, 'D19', { f: 'IF(D6>0,D18/D6,0)', fmt: PCT_FMT })
    setCell(execWs, 'E19', { f: 'IF(E6>0,E18/E6,0)', fmt: PCT_FMT })
    setCell(execWs, 'B20', { f: 'IF(B17>0,B18/B17,0)', fmt: PCT_FMT })
    setCell(execWs, 'B21', { f: oTot('AA'), fmt: INR_FMT })
    setCell(execWs, 'B22', { f: oTot('AB'), fmt: INR_FMT })
    setCell(execWs, 'B23', { f: 'IF(B35>0,B22/B35,0)', fmt: RATIO_FMT })
    setCell(execWs, 'B24', { f: 'IF((D5+E5)>0,D5/(D5+E5),0)', fmt: PCT_FMT })

    setCell(execWs, 'B27', { f: oTot('AD'), fmt: KG_FMT })
    setCell(execWs, 'B28', { f: oTot('AE'), fmt: KG_FMT })
    setCell(execWs, 'B29', { f: oTot('AF'), fmt: KG_FMT })
    setCell(execWs, 'B30', { f: oTot('AM'), fmt: INR_FMT })
    setCell(execWs, 'B31', { f: oTot('AG'), fmt: KG_FMT })
    setCell(execWs, 'B32', { f: oTot('AH'), fmt: KG_FMT })
    setCell(execWs, 'B33', { f: oTot('AI'), fmt: KG_FMT })
    setCell(execWs, 'B34', { f: oTot('AN'), fmt: INR_FMT })
    setCell(execWs, 'B35', { f: oTot('AJ'), fmt: KG_FMT })
    setCell(execWs, 'D35', { f: `SUMIF(${oRange('B')},"WON",${oRange('AJ')})`, fmt: KG_FMT })
    setCell(execWs, 'E35', { f: `SUMIF(${oRange('B')},"LOST",${oRange('AJ')})`, fmt: KG_FMT })
    setCell(execWs, 'B36', { f: 'B35/1000', fmt: MT_FMT })
    setCell(execWs, 'D36', { f: 'D35/1000', fmt: MT_FMT })
    setCell(execWs, 'E36', { f: 'E35/1000', fmt: MT_FMT })
    setCell(execWs, 'B37', { f: oTot('AL'), fmt: KG_FMT })
    setCell(execWs, 'B38', { f: oTot('AO'), fmt: INR_FMT })
    setCell(execWs, 'B39', { f: oTot('AP'), fmt: INR_FMT })
    setCell(execWs, 'B40', { f: oTot('AQ'), fmt: INR_FMT })
    setCell(execWs, 'B41', { f: oTot('AR'), fmt: INR_FMT })
  }

  execWs['!cols'] = [{ wch: 36 }, { wch: 24 }, { wch: 34 }, { wch: 20 }, { wch: 20 }]
  execWs['!rows'] = [{ hpt: 26 }, { hpt: 19 }]
  execWs['!views'] = [{ showGridLines: true }]
  execWs['!pageSetup'] = { paperSize: 9, orientation: 'landscape', fitToWidth: 1, fitToHeight: 1 }

  // =========================================================================
  // SHEET 3: SYSTEM DETAILS (Granular per-system steel & C2C breakdown)
  // =========================================================================
  const sysHeader = [
    'Order Name',
    'Status',
    'Client / Buyer',
    'System Name',
    'Bays',
    'Sets',
    'Models',
    'Bodies',
    'SP Steel Total (kg)',
    'Trolley Steel Total (kg)',
    'Total Steel (kg)',
    'Total Steel (MT)',
    'Ex-Works (₹)',
    'Installation (₹)',
    'Powder Coating (₹)',
    'Factory Labour (₹)',
    'C2C Cost Base ex-Logistics (₹)',
    'C2C Profit (₹)',
    'C2C Total (₹)',
  ]
  const sysDataRows: any[][] = []
  rows.forEach((r) => {
    r.systems.forEach((s) => {
      sysDataRows.push([
        r.name,
        r.statusLabel,
        r.clientName,
        s.name,
        s.bay,
        s.sets,
        s.models.map((m) => `${m.code}×${m.qty}`).join(', ') || '—',
        s.bodies,
        s.spTotalKg,
        s.trolleyTotalKg,
        s.totalWeightKg,
        Number((s.totalWeightKg / 1000).toFixed(3)),
        s.exWorks,
        s.installation,
        s.powderTotal,
        s.labourSubtotal,
        s.c2cCostBaseExLogistics,
        s.c2cProfit,
        s.c2cTotal,
      ])
    })
  })
  const sysLastRow = sysDataRows.length + 1
  const sysTotRow = sysLastRow + 1
  const sysTotalsArr = [
    'TOTAL',
    '',
    '',
    `${sysDataRows.length} Systems`,
    sysDataRows.reduce((a, r) => a + (Number(r[4]) || 0), 0),
    sysDataRows.reduce((a, r) => a + (Number(r[5]) || 0), 0),
    '',
    sysDataRows.reduce((a, r) => a + (Number(r[7]) || 0), 0),
    Number(sysDataRows.reduce((a, r) => a + (Number(r[8]) || 0), 0).toFixed(2)),
    Number(sysDataRows.reduce((a, r) => a + (Number(r[9]) || 0), 0).toFixed(2)),
    Number(sysDataRows.reduce((a, r) => a + (Number(r[10]) || 0), 0).toFixed(2)),
    Number(sysDataRows.reduce((a, r) => a + (Number(r[11]) || 0), 0).toFixed(3)),
    sysDataRows.reduce((a, r) => a + (Number(r[12]) || 0), 0),
    sysDataRows.reduce((a, r) => a + (Number(r[13]) || 0), 0),
    sysDataRows.reduce((a, r) => a + (Number(r[14]) || 0), 0),
    sysDataRows.reduce((a, r) => a + (Number(r[15]) || 0), 0),
    sysDataRows.reduce((a, r) => a + (Number(r[16]) || 0), 0),
    sysDataRows.reduce((a, r) => a + (Number(r[17]) || 0), 0),
    sysDataRows.reduce((a, r) => a + (Number(r[18]) || 0), 0),
  ]

  const sysWs = XLSX.utils.aoa_to_sheet([sysHeader, ...sysDataRows, ...(sysDataRows.length > 0 ? [sysTotalsArr] : [])])
  const sysColFmts: Record<number, string> = {
    4: INT_FMT, 5: INT_FMT, 7: INT_FMT,
    8: KG_FMT, 9: KG_FMT, 10: KG_FMT, 11: MT_FMT,
    12: INR_FMT, 13: INR_FMT, 14: INR_FMT, 15: INR_FMT, 16: INR_FMT, 17: INR_FMT, 18: INR_FMT,
  }
  for (let c = 0; c < sysHeader.length; c++) {
    setCell(sysWs, `${colName(c)}1`, { s: HDR_STYLE })
  }
  sysDataRows.forEach((_, idx) => {
    const excelR = idx + 2
    for (let c = 0; c < sysHeader.length; c++) {
      setCell(sysWs, `${colName(c)}${excelR}`, {
        fmt: sysColFmts[c],
        s: { border: THIN, font: { sz: 10 }, fill: { fgColor: { rgb: idx % 2 === 0 ? 'FFFFFF' : 'F8FAFC' } } },
      })
    }
    setCell(sysWs, `K${excelR}`, { f: `I${excelR}+J${excelR}`, fmt: KG_FMT })
    setCell(sysWs, `L${excelR}`, { f: `K${excelR}/1000`, fmt: MT_FMT })
    setCell(sysWs, `S${excelR}`, { f: `R${excelR}+P${excelR}`, fmt: INR_FMT })
  })
  if (sysDataRows.length > 0) {
    for (let c = 0; c < sysHeader.length; c++) {
      const colL = colName(c)
      const ref = `${colL}${sysTotRow}`
      setCell(sysWs, ref, { fmt: sysColFmts[c], s: TOT_STYLE })
      if ([4, 5, 7, 8, 9, 10, 12, 13, 14, 15, 16, 17, 18].includes(c)) {
        setCell(sysWs, ref, { f: `SUM(${colL}2:${colL}${sysLastRow})`, fmt: sysColFmts[c] })
      } else if (c === 11) {
        setCell(sysWs, ref, { f: `K${sysTotRow}/1000`, fmt: MT_FMT })
      }
    }
  }
  sysWs['!cols'] = sysHeader.map((_, idx) => ({ wch: idx === 0 || idx === 2 || idx === 6 ? 24 : 15 }))
  sysWs['!views'] = [{ state: 'frozen', ySplit: 1, showGridLines: true }]
  sysWs['!pageSetup'] = { paperSize: 9, orientation: 'landscape', fitToWidth: 1, fitToHeight: 0 }

  // Suppress unused helper lint
  void SEC_STYLE

  XLSX.utils.book_append_sheet(wbOut, execWs, 'Executive Summary')
  XLSX.utils.book_append_sheet(wbOut, ordersWs, 'Orders Breakdown')
  XLSX.utils.book_append_sheet(wbOut, sysWs, 'System Details')
  return wbOut
}
