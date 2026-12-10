import { Project } from './api'
import { detectSystemBayCount } from './calculatorCore'
import { Workbook, Overrides } from './engine'
import { resolveQuotationAmounts } from './format'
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
  clientName: string
  createdBy: string
  createdAt: string
  updatedAt: string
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
  // Cut-to-Cut (C2C) totals
  c2cCostBase: number
  c2cProfit: number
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
  winRatePct: number
  // Won vs Loss comparison
  wonValueWithGst: number
  wonValueBeforeGst: number
  wonC2CProfit: number
  wonActualProfit: number
  wonSteelKg: number
  lossValueWithGst: number
  lossValueBeforeGst: number
  lossC2CProfit: number
  lossActualProfit: number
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
  totalC2CCostBase: number
  totalC2CProfit: number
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

export function classifyOrderStatus(proj: Project): OrderStatusBucket {
  const st = String(proj?.status || '').trim().toLowerCase()
  if (proj?.is_archived || st === 'loss' || st === 'lost' || st === 'archived') return 'loss'
  if (st === 'won' || st === 'approved') return 'won'
  if (st === 'negotiating') return 'negotiating'
  return 'quoted'
}

export function resolveOrderClientName(proj: Project, clientNameById?: Map<string, string>): string {
  const sum: any = proj?.summary || {}
  const ci = sum.client_info || {}
  if (ci.buyer_name && String(ci.buyer_name).trim() && ci.buyer_name !== 'Patil Group') {
    return String(ci.buyer_name).trim()
  }
  const cId = sum.client_id || ci.client_id
  if (cId && clientNameById?.has(cId)) {
    return clientNameById.get(cId) || 'Walk-in / Direct'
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
): OrderMetricRow {
  const sum: any = proj?.summary || {}
  const ci = sum.client_info || {}
  const rootInputs: Overrides = proj?.inputs || {}
  const rootFO: Record<string, string> = proj?.formula_overrides || {}
  const { withGst, beforeGst, gstAmount } = resolveQuotationAmounts(proj)

  const statusBucket = classifyOrderStatus(proj)
  const statusLabel =
    statusBucket === 'won'
      ? 'WON'
      : statusBucket === 'loss'
        ? 'LOST'
        : statusBucket === 'negotiating'
          ? 'NEGOTIATING'
          : 'QUOTED'

  const isManualGoods = Boolean(sum.manual_goods_mode && Array.isArray(sum.manual_goods_rows))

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
      clientName: resolveOrderClientName(proj, clientNameById),
      createdBy: proj.created_by || 'Unknown',
      createdAt: proj.created_at || '',
      updatedAt: proj.updated_at || proj.created_at || '',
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
      c2cCostBase: 0,
      c2cProfit: 0,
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
    const sysName = String(sys?.name || qSet?.system_title || `SYSTEM ${String.fromCharCode(65 + idx)}`)

    const baseSysOv: Overrides = (sys?.overrides && Object.keys(sys.overrides).length > 0)
      ? { ...sys.overrides }
      : (idx === 0 ? { ...rootInputs } : {})
    const sysFO: Record<string, string> = sys?.formulaOverrides || (idx === 0 ? rootFO : {})
    const sysIncInst = sys?.includeInstallation !== undefined ? Boolean(sys.includeInstallation) : incInstGlobal
    const sysExtraPerUnit = Number(
      sys?.extraAmount ?? sys?.extra_amount ?? baseSysOv['__extra_amount'] ?? (idx === 0 ? (sum.extra_amount ?? rootInputs['__extra_amount'] ?? 0) : 0),
    ) || 0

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
  const preDiscountEst = discountPct > 0 && discountPct < 100 ? beforeGst / (1 - discountPct / 100) : beforeGst
  const discountAmount = Math.max(0, Math.round(preDiscountEst - beforeGst))

  return {
    project: proj,
    id: proj.id,
    name: proj.name,
    qtnNo: ci.qtn_no || '',
    clientName: resolveOrderClientName(proj, clientNameById),
    createdBy: proj.created_by || 'Unknown',
    createdAt: proj.created_at || '',
    updatedAt: proj.updated_at || proj.created_at || '',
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
    c2cCostBase: fullC2CCostBase,
    c2cProfit: fullC2CProfit,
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

  for (const r of compareSource) {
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
  const weightedC2CRatio = totalC2CSteelKg > 0
    ? Number((totalC2CTotal / totalC2CSteelKg).toFixed(2))
    : 0

  return {
    orderCount: rows.length,
    wonCount,
    lossCount,
    negotiatingCount,
    quotedCount,
    winRatePct,
    wonValueWithGst: Math.round(wonValueWithGst),
    wonValueBeforeGst: Math.round(wonValueBeforeGst),
    wonC2CProfit: Math.round(wonC2CProfit),
    wonActualProfit: Math.round(wonActualProfit),
    wonSteelKg: Number(wonSteelKg.toFixed(2)),
    lossValueWithGst: Math.round(lossValueWithGst),
    lossValueBeforeGst: Math.round(lossValueBeforeGst),
    lossC2CProfit: Math.round(lossC2CProfit),
    lossActualProfit: Math.round(lossActualProfit),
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
    totalC2CCostBase: Math.round(totalC2CCostBase),
    totalC2CProfit: Math.round(totalC2CProfit),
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
