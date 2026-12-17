import { useEffect, useMemo, useRef, useState } from 'react'
import { addr, CellStyle, ErrVal, Overrides, parseAddr, Workbook } from '../../lib/engine'
import { fmtCell } from '../../lib/format'
import { EXTRA_EDITABLE } from '../../lib/inputs'
import { filterCutToCutOverrides, filterCutToCutTemplateDefaults } from '../../lib/model'
// excelExport is loaded dynamically on click to keep xlsx-js-style out of initial bundles
import { api, Org, Session } from '../../lib/api'
import { ValueChange } from '../../lib/revision'
import { Icon, NumField, useSavePulse, useUI } from '../ui'
import { getViewState, saveScrollPosition, restoreScrollPosition, setViewState } from '../../lib/viewState'
import { QuotationActivityModal } from '../ui/QuotationActivityModal'
import { UnsavedChangesBlockModal } from '../ui/UnsavedChangesBlockModal'

interface Props {
  wb: Workbook
  c2cWb?: Workbook
  systems?: any[]
  activeSystemIndex?: number
  onSelectSystem?: (idx: number) => void
  overrides?: Overrides
  formulaOverrides?: Record<string, string>
  templateFormulaOverrides?: Record<string, string>
  c2cOverrides?: Overrides
  c2cFormulaOverrides?: Record<string, string>
  setInput: (key: string, value: number | null | undefined, targetWorkbook?: 'actual' | 'c2c') => void
  setFormulaOverride: (key: string, formula: string | undefined, targetWorkbook?: 'actual' | 'c2c') => void
  onSystemInput?: (systemIdx: number, key: string, value: number | null | undefined, targetWorkbook?: 'actual' | 'c2c') => void
  onSystemFormulaOverride?: (systemIdx: number, key: string, formula: string | undefined, targetWorkbook?: 'actual' | 'c2c') => void
  isAdminOrOwner?: boolean
  session?: Session
  org?: Org
  projectId?: string
  projectName?: string
  clientName?: string
  initialWorkbookType?: 'actual' | 'c2c'
  hideWorkbookToggle?: boolean
  hideExcelDownload?: boolean
  onSave?: () => Promise<boolean | void> | void
  hasUnsavedChanges?: boolean
  unsavedDiffs?: ValueChange[]
  isSavingProject?: boolean
}

interface Span {
  rs: number
  cs: number
}

function textOn(hex: string): string {
  const [r, g, b] = [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255)
  const lum = 0.2126 * r + 0.7152 * g + 0.0722 * b
  return lum > 0.45 ? '#0f172a' : '#ffffff'
}

const DEFAULT_METADATA: Record<string, { desc: string; category: string }> = {
  'Total cal': { desc: 'Summary & Quotation Model', category: 'Summary' },
}

export function CalculationDetails({
  wb,
  c2cWb,
  systems,
  activeSystemIndex,
  onSelectSystem,
  overrides = {},
  formulaOverrides = {},
  templateFormulaOverrides,
  c2cOverrides = {},
  c2cFormulaOverrides = {},
  setInput,
  setFormulaOverride,
  onSystemInput,
  onSystemFormulaOverride,
  isAdminOrOwner = true,
  session,
  org,
  projectId,
  projectName,
  clientName,
  initialWorkbookType,
  hideWorkbookToggle,
  hideExcelDownload,
  onSave,
  hasUnsavedChanges,
  unsavedDiffs = [],
  isSavingProject,
}: Props) {
  const { toast } = useUI()
  const [justSaved, triggerSavePulse] = useSavePulse()
  const gridScrollRef = useRef<HTMLDivElement>(null)

  if (!isAdminOrOwner) {
    return (
      <div className="card p-6 text-center" style={{ margin: '32px auto', maxWidth: 600 }}>
        <div style={{ fontSize: '48px', marginBottom: '12px' }}>🔒</div>
        <h3 style={{ fontSize: '18px', fontWeight: 600 }}>Proprietary Worksheet Access Restricted</h3>
        <p className="muted mt-2" style={{ lineHeight: 1.5 }}>
          Engineering worksheets and detailed formulas are restricted to the Organisation Owner to protect confidential calculation IP. Commercial quote summaries and customer documents are available in the quotation viewer.
        </p>
      </div>
    )
  }

  const [currentSystemIdx, setCurrentSystemIdx] = useState<number>(() => {
    if (typeof activeSystemIndex === 'number' && activeSystemIndex >= 0) return activeSystemIndex
    return 0
  })

  useEffect(() => {
    if (typeof activeSystemIndex === 'number' && activeSystemIndex >= 0) {
      setCurrentSystemIdx(activeSystemIndex)
    }
  }, [activeSystemIndex])

  const selectedSys = systems && systems[currentSystemIdx] ? systems[currentSystemIdx] : null

  const activeSysIdxProp = typeof activeSystemIndex === 'number' && activeSystemIndex >= 0 ? activeSystemIndex : 0

  const effectiveSysOverrides = useMemo(() => {
    if (currentSystemIdx === activeSysIdxProp) {
      return { ...(selectedSys?.overrides || {}), ...overrides }
    }
    if (selectedSys && selectedSys.overrides && Object.keys(selectedSys.overrides).length > 0) {
      return selectedSys.overrides
    }
    return {}
  }, [selectedSys, currentSystemIdx, activeSysIdxProp, overrides])

  const effectiveSysFormulaOverrides = useMemo(() => {
    if (currentSystemIdx === activeSysIdxProp) {
      return { ...(selectedSys?.formulaOverrides || {}), ...formulaOverrides }
    }
    if (selectedSys && selectedSys.formulaOverrides && Object.keys(selectedSys.formulaOverrides).length > 0) {
      return selectedSys.formulaOverrides
    }
    return {}
  }, [selectedSys, currentSystemIdx, activeSysIdxProp, formulaOverrides])

  const effectiveSysC2COverrides = useMemo(() => {
    if (currentSystemIdx === activeSysIdxProp) {
      return { ...(selectedSys?.c2c_overrides || {}), ...c2cOverrides }
    }
    if (selectedSys && selectedSys.c2c_overrides) {
      return selectedSys.c2c_overrides
    }
    return {}
  }, [selectedSys, currentSystemIdx, activeSysIdxProp, c2cOverrides])

  const effectiveSysC2CFormulaOverrides = useMemo(() => {
    if (currentSystemIdx === activeSysIdxProp) {
      return { ...(selectedSys?.c2c_formula_overrides || {}), ...c2cFormulaOverrides }
    }
    if (selectedSys && selectedSys.c2c_formula_overrides) {
      return selectedSys.c2c_formula_overrides
    }
    return {}
  }, [selectedSys, currentSystemIdx, activeSysIdxProp, c2cFormulaOverrides])

  const handleApplyInput = (key: string, value: number | null | undefined, targetWorkbook: 'actual' | 'c2c' = 'actual') => {
    const targetWb = targetWorkbook === 'c2c'
      ? (serverWb ? serverWb.c2c : c2cWb)
      : (serverWb ? serverWb.actual : wb)

    if (targetWb) {
      const currentOvr = { ...targetWb.getOverrides() }
      if (value === undefined || value === null) {
        delete currentOvr[key]
      } else {
        currentOvr[key] = value
      }
      targetWb.setOverrides(currentOvr)
      setRenderVer((v) => v + 1)
    }

    if (onSystemInput) {
      onSystemInput(currentSystemIdx, key, value, targetWorkbook)
    } else {
      setInput(key, value, targetWorkbook)
    }
  }

  const handleApplyFormulaOverride = (key: string, formula: string | undefined, targetWorkbook: 'actual' | 'c2c' = 'actual') => {
    const targetWb = targetWorkbook === 'c2c'
      ? (serverWb ? serverWb.c2c : c2cWb)
      : (serverWb ? serverWb.actual : wb)

    if (targetWb) {
      const currentFO = { ...targetWb.getFormulaOverrides() }
      if (formula === undefined || formula === null) {
        delete currentFO[key]
      } else {
        currentFO[key] = formula
      }
      targetWb.setFormulaOverrides(currentFO)
      setRenderVer((v) => v + 1)
    }

    if (onSystemFormulaOverride) {
      onSystemFormulaOverride(currentSystemIdx, key, formula, targetWorkbook)
    } else {
      setFormulaOverride(key, formula, targetWorkbook)
    }
  }

  const handleSwitchSystemTab = (idx: number) => {
    setCurrentSystemIdx(idx)
    onSelectSystem?.(idx)
    setSel(null)
    setEditFormulaMode(false)
    setInlineKey(null)
    const sysName = systems?.[idx]?.name || `SYSTEM ${String.fromCharCode(65 + idx)}`
    toast(`Viewing Excel sheet for ${sysName}`)
  }

  const viewStatePrefix = `details:${projectId || 'tpl'}`
  const [workbookType, setWorkbookType] = useState<'actual' | 'c2c'>(() =>
    initialWorkbookType || getViewState<'actual' | 'c2c'>(`${viewStatePrefix}:wbType`, 'actual'),
  )

  useEffect(() => {
    setViewState(`${viewStatePrefix}:wbType`, workbookType)
  }, [viewStatePrefix, workbookType])

  useEffect(() => {
    if (initialWorkbookType) {
      setWorkbookType(initialWorkbookType)
    }
  }, [initialWorkbookType])
  const [serverWb, setServerWb] = useState<{ actual: Workbook; c2c: Workbook } | null>(null)
  const [serverMeta, setServerMeta] = useState<Record<string, { desc: string; category: string }>>({})
  const [loadingSheets, setLoadingSheets] = useState(false)
  const [fetchError, setFetchError] = useState<string | null>(null)
  const [renderVer, setRenderVer] = useState(0)
  const [showActivityModal, setShowActivityModal] = useState(false)
  const [showUnsavedDownloadModal, setShowUnsavedDownloadModal] = useState(false)

  // Fetch full 15 worksheets securely from server on demand for Owner/Admin
  useEffect(() => {
    if (!isAdminOrOwner) return
    let active = true
    setLoadingSheets(true)
    setFetchError(null)

    const effectiveToken = session?.token || 'authenticated-owner'
    const effectiveOrgId = org?.id || 'default-org'

    api.getFullWorksheets(effectiveToken, effectiveOrgId)
      .then((res) => {
        if (!active) return
        const act = new Workbook(res.actual_workbook, res.named_constants)
        const c2c = new Workbook(res.c2c_workbook, res.named_constants)
        const tplDefs = wb.getTemplateDefaults()
        const c2cTplDefs = c2cWb ? c2cWb.getTemplateDefaults() : {}
        const baseTplFormulas = templateFormulaOverrides !== undefined
          ? templateFormulaOverrides
          : (currentSystemIdx === 0 || !systems || systems.length <= 1 ? wb.getFormulaOverrides() : {})
        const mergedActualFormulas = { ...baseTplFormulas, ...effectiveSysFormulaOverrides }
        act.setTemplateDefaults(tplDefs)
        act.setOverrides(effectiveSysOverrides)
        act.setFormulaOverrides(mergedActualFormulas)
        c2c.setTemplateDefaults(filterCutToCutTemplateDefaults(tplDefs, c2cTplDefs))
        c2c.setOverrides({ ...filterCutToCutOverrides(effectiveSysOverrides, c2cTplDefs), ...effectiveSysC2COverrides })
        c2c.setFormulaOverrides({ ...mergedActualFormulas, ...effectiveSysC2CFormulaOverrides })
        setServerWb({ actual: act, c2c })
        if (res.metadata) setServerMeta(res.metadata)
      })
      .catch((err) => {
        if (!active) return
        console.warn('Could not load full server worksheets:', err)
        setFetchError(err.message || 'Failed to fetch worksheets')
      })
      .finally(() => {
        if (active) setLoadingSheets(false)
      })
    return () => {
      active = false
    }
  }, [isAdminOrOwner, session?.token, org?.id])

  // Synchronize overrides & template defaults across all 15 sheets into active server workbooks
  useEffect(() => {
    const tplDefs = wb.getTemplateDefaults()
    const c2cTplDefs = c2cWb ? c2cWb.getTemplateDefaults() : {}
    const baseTplFormulas = templateFormulaOverrides !== undefined
      ? templateFormulaOverrides
      : (currentSystemIdx === 0 || !systems || systems.length <= 1 ? wb.getFormulaOverrides() : {})
    const mergedActualFormulas = { ...baseTplFormulas, ...effectiveSysFormulaOverrides }
    if (serverWb) {
      serverWb.actual.setTemplateDefaults(tplDefs)
      serverWb.actual.setOverrides(effectiveSysOverrides)
      serverWb.actual.setFormulaOverrides(mergedActualFormulas)
      serverWb.c2c.setTemplateDefaults(filterCutToCutTemplateDefaults(tplDefs, c2cTplDefs))
      serverWb.c2c.setOverrides({ ...filterCutToCutOverrides(effectiveSysOverrides, c2cTplDefs), ...effectiveSysC2COverrides })
      serverWb.c2c.setFormulaOverrides({ ...mergedActualFormulas, ...effectiveSysC2CFormulaOverrides })
      setRenderVer((v) => v + 1)
    } else {
      wb.setOverrides(effectiveSysOverrides)
      wb.setFormulaOverrides(mergedActualFormulas)
      if (c2cWb) {
        c2cWb.setTemplateDefaults(filterCutToCutTemplateDefaults(tplDefs, c2cTplDefs))
        c2cWb.setOverrides({ ...filterCutToCutOverrides(effectiveSysOverrides, c2cTplDefs), ...effectiveSysC2COverrides })
        c2cWb.setFormulaOverrides({ ...mergedActualFormulas, ...effectiveSysC2CFormulaOverrides })
      }
      setRenderVer((v) => v + 1)
    }
  }, [serverWb, effectiveSysOverrides, effectiveSysFormulaOverrides, effectiveSysC2COverrides, effectiveSysC2CFormulaOverrides, templateFormulaOverrides, currentSystemIdx, systems, wb, c2cWb])

  const c2cTplDefsRef = c2cWb ? c2cWb.getTemplateDefaults() : {}
  const activeOverrides = workbookType === 'c2c'
    ? { ...filterCutToCutOverrides(effectiveSysOverrides, c2cTplDefsRef), ...effectiveSysC2COverrides }
    : effectiveSysOverrides

  const activeFormulaOverrides = workbookType === 'c2c'
    ? { ...effectiveSysFormulaOverrides, ...effectiveSysC2CFormulaOverrides }
    : effectiveSysFormulaOverrides

  const activeWb: Workbook = serverWb
    ? (workbookType === 'c2c' ? serverWb.c2c : serverWb.actual)
    : (workbookType === 'c2c' && c2cWb ? c2cWb : wb)

  const c2cAnalysis = useMemo(() => {
    const actWbToUse = serverWb ? serverWb.actual : wb
    const c2cWbToUse = serverWb ? serverWb.c2c : (c2cWb || wb)
    if (!actWbToUse || !c2cWbToUse) return { profit: 0, total: 0, ratio: 0 }

    const actualBeforeGst = actWbToUse.num('Total cal', 'N27') || 0
    const c2cExWorks = c2cWbToUse.num('Total cal', 'N22') || 0
    const c2cTransport = c2cWbToUse.num('Total cal', 'N24') || 0
    const c2cAcc = c2cWbToUse.num('Total cal', 'N25') || 0
    const c2cInst = c2cWbToUse.num('Total cal', 'N23') || 0
    const c2cCostBase = c2cExWorks + c2cTransport + c2cAcc + c2cInst
    const profit = actualBeforeGst - c2cCostBase

    const c2cLabour = c2cWbToUse.num('Total cal', 'N50') || 0
    const total = profit + c2cLabour

    const c2cWeight = c2cWbToUse.num('Total cal', 'J44') || c2cWbToUse.num('Total cal', 'J45') || 1
    const ratio = c2cWeight > 0 ? (total / c2cWeight) : 0

    return { profit, total, ratio, costBase: c2cCostBase, labour: c2cLabour, steelWeight: c2cWeight, actualBeforeGst }
  }, [serverWb, wb, c2cWb, renderVer, effectiveSysOverrides, effectiveSysFormulaOverrides, effectiveSysC2COverrides, effectiveSysC2CFormulaOverrides])

  const handleDownloadExcel = async () => {
    if (hasUnsavedChanges) {
      toast('Quotation has unsaved changes. Save first before downloading Excel.', 'err')
      setShowUnsavedDownloadModal(true)
      return
    }
    try {
      const activeSys = systems?.[currentSystemIdx] || systems?.[0]
      const sysName = (activeSys?.name || 'System').replace(/\s+/g, '_')
      const isC2C = workbookType === 'c2c'
      const fileName = isC2C
        ? `${sysName}_Cut_to_Cut_Analysis.xlsx`
        : `${sysName}_Quotation_Actual.xlsx`

      const tplDefs = wb.getTemplateDefaults()
      const c2cTplDefs = c2cWb ? c2cWb.getTemplateDefaults() : {}
      const baseTplFormulas = templateFormulaOverrides !== undefined
        ? templateFormulaOverrides
        : (currentSystemIdx === 0 || !systems || systems.length <= 1 ? wb.getFormulaOverrides() : {})
      const mergedActualFormulas = { ...baseTplFormulas, ...effectiveSysFormulaOverrides }
      if (isC2C) {
        activeWb.setTemplateDefaults(filterCutToCutTemplateDefaults(tplDefs, c2cTplDefs))
        activeWb.setOverrides({ ...filterCutToCutOverrides(effectiveSysOverrides, c2cTplDefs), ...effectiveSysC2COverrides })
        activeWb.setFormulaOverrides({ ...mergedActualFormulas, ...effectiveSysC2CFormulaOverrides })
      } else {
        activeWb.setTemplateDefaults(tplDefs)
        activeWb.setOverrides(effectiveSysOverrides)
        activeWb.setFormulaOverrides(mergedActualFormulas)
      }

      const sysQty = Math.max(1, Number(activeSys?.quantity) || 1)
      const subtotalBeforeGst = activeWb.num('Total cal', 'N27') || 0
      const profitPctVal = effectiveSysOverrides['Total cal!C26'] !== undefined
        ? Number(effectiveSysOverrides['Total cal!C26'])
        : (effectiveSysOverrides['__profit_pct'] !== undefined
          ? Number(effectiveSysOverrides['__profit_pct'])
          : (overrides['Total cal!C26'] !== undefined
            ? Number(overrides['Total cal!C26'])
            : (overrides['__profit_pct'] !== undefined ? Number(overrides['__profit_pct']) : (activeWb.num('Total cal', 'C26') || 25))))
      const discountPctVal = effectiveSysOverrides['__discount_pct'] !== undefined
        ? Number(effectiveSysOverrides['__discount_pct'])
        : (overrides['__discount_pct'] !== undefined ? Number(overrides['__discount_pct']) : 0)
      const includeInstVal = effectiveSysOverrides['__include_installation'] !== undefined
        ? Number(effectiveSysOverrides['__include_installation']) !== 0
        : (activeSys?.includeInstallation !== false)
      const extraAmtVal = effectiveSysOverrides['__extra_amount'] !== undefined
        ? Number(effectiveSysOverrides['__extra_amount'])
        : (Number(activeSys?.extraAmount) || 0)

      const { exportWorkbookToXLSX } = await import('../../lib/excelExport')
      if (isC2C) {
        const c2cData = {
          profit: c2cAnalysis.profit,
          total: c2cAnalysis.total,
          ratio: c2cAnalysis.ratio,
          costBase: c2cAnalysis.costBase,
          labour: c2cAnalysis.labour,
          steelWeight: c2cAnalysis.steelWeight,
          subtotalBeforeGst,
          setsQty: sysQty,
        }
        exportWorkbookToXLSX(activeWb, fileName, c2cData, {
          setsQty: sysQty,
          subtotalBeforeGst,
          profitPct: profitPctVal,
          discountPct: discountPctVal,
          includeInstallation: includeInstVal,
          extraAmount: extraAmtVal,
        })
        api.logDownloadActivity(session?.token, org?.id, {
          kind: 'excel',
          what: `Cut-to-Cut (C2C) Excel · ${activeSys?.name || `SYSTEM ${String.fromCharCode(65 + currentSystemIdx)}`}`,
          fileName,
          projectId,
          projectName: projectName || activeSys?.name || 'Calculation Details',
          excelType: 'c2c',
          systemName: activeSys?.name || `SYSTEM ${String.fromCharCode(65 + currentSystemIdx)}`,
          source: 'calculation_details',
        })
        toast('Cut-to-Cut Excel spreadsheet downloaded successfully!', 'ok')
      } else {
        const profitAmt = activeWb.num('Total cal', 'N26') || 0
        exportWorkbookToXLSX(activeWb, fileName, undefined, {
          setsQty: sysQty,
          subtotalBeforeGst,
          isActual: true,
          profitAmount: profitAmt,
          profitPct: profitPctVal,
          discountPct: discountPctVal,
          includeInstallation: includeInstVal,
          extraAmount: extraAmtVal,
        })
        api.logDownloadActivity(session?.token, org?.id, {
          kind: 'excel',
          what: `Actual Excel · ${activeSys?.name || `SYSTEM ${String.fromCharCode(65 + currentSystemIdx)}`}`,
          fileName,
          projectId,
          projectName: projectName || activeSys?.name || 'Calculation Details',
          excelType: 'actual',
          systemName: activeSys?.name || `SYSTEM ${String.fromCharCode(65 + currentSystemIdx)}`,
          source: 'calculation_details',
        })
        toast('Actual Quotation Excel spreadsheet downloaded successfully!', 'ok')
      }
    } catch (e: any) {
      toast(`Export failed: ${e?.message || 'Error creating Excel file'}`, 'err')
    }
  }

  const [name, setName] = useState<string>(() =>
    getViewState<string>(`${viewStatePrefix}:sheet`, 'Total cal'),
  )
  useEffect(() => {
    setViewState(`${viewStatePrefix}:sheet`, name)
  }, [viewStatePrefix, name])
  const [sel, setSel] = useState<{ r: number; c: number } | null>(null)
  const [editFormulaMode, setEditFormulaMode] = useState(false)
  const [formulaInput, setFormulaInput] = useState('')
  const [inlineKey, setInlineKey] = useState<string | null>(null)
  const [inlineVal, setInlineVal] = useState<string>('')

  const sheet = activeWb.sheets.get(name) || activeWb.sheets.values().next().value!
  const tabsRef = useRef<HTMLDivElement>(null)

  // Merged cells
  const { spans, covered } = useMemo(() => {
    const spans = new Map<string, Span>()
    const covered = new Set<string>()
    if (!sheet) return { spans, covered }
    for (const m of sheet.merges ?? []) {
      const [a, b] = m.split(':')
      if (!b) continue
      const A = parseAddr(a)
      const B = parseAddr(b)
      spans.set(`${A.row},${A.col}`, { rs: B.row - A.row + 1, cs: B.col - A.col + 1 })
      for (let r = A.row; r <= B.row; r++)
        for (let c = A.col; c <= B.col; c++) if (r !== A.row || c !== A.col) covered.add(`${r},${c}`)
    }
    return { spans, covered }
  }, [sheet])

  // Fast heuristic column widths without re-evaluating entire AST dependency graph on every stroke
  const widths = useMemo(() => {
    const w: number[] = []
    if (!sheet) return w
    const sampleLimit = Math.min(sheet.rows, 35)
    for (let c = 0; c < sheet.cols; c++) {
      let max = 4
      for (let r = 0; r < sampleLimit; r++) {
        if (spans.has(`${r},${c}`) || covered.has(`${r},${c}`)) continue
        const raw = sheet.cells[r]?.[c]
        if (raw === null || raw === undefined) continue
        const len = typeof raw === 'number' ? 9 : (typeof raw === 'string' ? Math.min(22, raw.length) : 5)
        if (len > max) max = len
      }
      w.push(Math.max(48, Math.min(240, max * 7.4 + 16)))
    }
    return w
  }, [sheet, spans, covered])

  useEffect(() => {
    setSel(null)
    setEditFormulaMode(false)
    setInlineKey(null)
    restoreScrollPosition(`${viewStatePrefix}:grid:${name}`, gridScrollRef.current)
  }, [name, workbookType, currentSystemIdx, viewStatePrefix])

  useEffect(() => {
    const el = gridScrollRef.current
    if (!el) return
    const onScroll = () => saveScrollPosition(`${viewStatePrefix}:grid:${name}`, el)
    el.addEventListener('scroll', onScroll, { passive: true })
    return () => el.removeEventListener('scroll', onScroll)
  }, [viewStatePrefix, name])

  const selKey = sel ? Workbook.key(name, sel.r, sel.c) : ''
  const selVal = sel ? activeWb.value(name, sel.r, sel.c) : null
  const selRaw = sel ? activeWb.raw(name, sel.r, sel.c) : null
  const isFormula = sel ? typeof selRaw === 'string' && selRaw.startsWith('=') : false
  const isInput = sel ? (activeWb.isInput(name, sel.r, sel.c) || EXTRA_EDITABLE.has(selKey) || (!isFormula && typeof selVal === 'number')) : false
  const isOverriddenInput = sel ? selKey in activeOverrides : false
  const isOverriddenFormula = sel ? selKey in activeFormulaOverrides : false

  const [fbarVal, setFbarVal] = useState<string>('')
  useEffect(() => {
    setFbarVal(selVal !== null && selVal !== undefined && typeof selVal === 'number' ? String(selVal) : '')
  }, [selKey, selVal])

  const handleStartFormulaEdit = () => {
    if (!sel) return
    setFormulaInput(typeof selRaw === 'string' ? selRaw : '')
    setEditFormulaMode(true)
  }

  const handleSaveFormula = () => {
    if (!sel) return
    const f = formulaInput.trim()
    if (!f.startsWith('=')) {
      toast('Formula must start with =', 'err')
      return
    }
    handleApplyFormulaOverride(selKey, f, workbookType)
    setEditFormulaMode(false)
    toast(workbookType === 'c2c' ? 'Cut-to-Cut formula override applied' : 'Project-specific formula override applied')
  }

  const handleResetFormula = () => {
    if (!sel) return
    handleApplyFormulaOverride(selKey, undefined, workbookType)
    setEditFormulaMode(false)
    toast('Reverted to template default formula')
  }

  const currentSheetMeta = serverMeta[name] || DEFAULT_METADATA[name] || { desc: name, category: 'Sheet' }

  return (
    <div className="calculation-details-page">
      {/* Streamlined Header */}
      <div className="card row between p-2 px-3 mb-2" style={{ alignItems: 'center' }}>
        <div className="row gap" style={{ alignItems: 'center', flexWrap: 'wrap' }}>
          <span className="chip primary">{currentSheetMeta.category}</span>
          <strong style={{ fontSize: '16px' }}>{name}</strong>
          <span className="tiny muted">{currentSheetMeta.desc}</span>
          {clientName && (
            <div className="top-client-name-badge" title={`Client: ${clientName}`}>
              <span className="top-client-icon">{Icon.users}</span>
              <span className="top-client-text">{clientName}</span>
            </div>
          )}
          {loadingSheets && (
            <span className="tiny muted" style={{ display: 'inline-flex', alignItems: 'center', gap: 4, background: '#f8fafc', padding: '2px 8px', borderRadius: 4, border: '1px solid #e2e8f0' }}>
              ⏳ Syncing all 15 sheets from secure server...
            </span>
          )}
          {fetchError && !serverWb && (
            <span className="tiny warn" style={{ fontSize: '11px' }}>
              (Server sync notice: {fetchError})
            </span>
          )}

          {/* System Switcher (when multiple systems exist) */}
          {systems && systems.length > 1 && (
            <div style={{ marginLeft: 8, display: 'inline-flex', alignItems: 'center', gap: 3, background: '#f1f5f9', padding: '2px 4px', borderRadius: 6, border: '1px solid #cbd5e1' }}>
              <span style={{ fontSize: '10.5px', fontWeight: 700, color: '#475569', padding: '0 4px', textTransform: 'uppercase', letterSpacing: '0.2px' }}>
                System:
              </span>
              {systems.map((sys: any, idx: number) => {
                const isCurrent = idx === currentSystemIdx
                const sysLabel = sys.name || `SYSTEM ${String.fromCharCode(65 + idx)}`
                return (
                  <button
                    key={idx}
                    type="button"
                    className={`btn xs ${isCurrent ? 'primary' : 'ghost'}`}
                    onClick={() => handleSwitchSystemTab(idx)}
                    style={
                      isCurrent
                        ? { background: '#2563eb', borderColor: '#2563eb', color: '#fff', fontWeight: 700, fontSize: '11px', padding: '3px 8px' }
                        : { fontSize: '11px', padding: '3px 7px', color: '#475569' }
                    }
                    title={`View Excel calculation sheets for ${sysLabel}`}
                  >
                    📦 {sysLabel}
                  </button>
                )
              })}
            </div>
          )}

          {!hideWorkbookToggle && (c2cWb || serverWb) && (
            <div style={{ marginLeft: 8, display: 'inline-flex', gap: 3, background: '#f1f5f9', padding: 3, borderRadius: 10, border: '1px solid #e2e8f0' }}>
              <button
                type="button"
                className={`btn xs ${workbookType === 'actual' ? 'primary' : 'ghost'}`}
                onClick={() => setWorkbookType('actual')}
                style={workbookType === 'actual' ? { background: '#0f172a', color: '#fff', fontSize: '11.5px', fontWeight: 700, borderRadius: 8, padding: '4px 10px' } : { fontSize: '11.5px', borderRadius: 8, padding: '4px 10px', borderColor: 'transparent' }}
                title="Actual Quotation Engineering Sheets"
              >
                Actual Quotation
              </button>
              <button
                type="button"
                className={`btn xs ${workbookType === 'c2c' ? 'primary' : 'ghost'}`}
                onClick={() => setWorkbookType('c2c')}
                style={workbookType === 'c2c' ? { background: '#6d28d9', color: '#fff', fontSize: '11.5px', fontWeight: 700, borderRadius: 8, padding: '4px 10px' } : { fontSize: '11.5px', color: '#6d28d9', borderRadius: 8, padding: '4px 10px', borderColor: 'transparent' }}
                title="Cut-to-Cut Cost Engineering Sheets"
              >
                Cut-to-Cut Sheet
              </button>
            </div>
          )}
          {!hideWorkbookToggle && workbookType === 'c2c' && (
            <span className="chip purple font-mono" style={{ fontSize: '10px' }}>
              Cut-to-Cut Cost Baseline
            </span>
          )}
        </div>
        <div className="row gap" style={{ alignItems: 'center' }}>
          <div className="legend-pills row gap">
            <span className="legend-item"><span className="legend-dot inp" /> Input</span>
            <span className="legend-item"><span className="legend-dot chg" /> Changed</span>
            <span className="legend-item"><span className="legend-dot formula-ovr" /> Override</span>
          </div>
          {!hideExcelDownload && (
            <button
              type="button"
              className="btn sm ghost"
              onClick={handleDownloadExcel}
              style={{ height: 28, fontSize: 12, display: 'inline-flex', alignItems: 'center', gap: 6, marginLeft: 8, borderColor: '#cbd5e1', background: '#fff', color: '#0f172a' }}
              title={`Download ${workbookType === 'c2c' ? 'Cut-to-Cut' : 'Actual Quotation'} Excel spreadsheet (.xlsx)`}
            >
              📥 Download Excel ({systems && systems.length > 1 ? `${systems[currentSystemIdx]?.name || `SYSTEM ${String.fromCharCode(65 + currentSystemIdx)}`} · ` : ''}{workbookType === 'c2c' ? 'C2C' : 'Actual'})
            </button>
          )}
          {projectId && session?.token && org?.id && (
            <button
              type="button"
              className="btn sm ghost"
              onClick={() => setShowActivityModal(true)}
              style={{ height: 28, fontSize: 12, display: 'inline-flex', alignItems: 'center', gap: 6, marginLeft: 8, borderColor: '#cbd5e1', background: '#fff', color: '#0f172a' }}
              title="View full activity log & edit history for this quotation"
            >
              📜 Activity Log
            </button>
          )}
          {hasUnsavedChanges && (
            <span className="chip warn" style={{ fontSize: 11, padding: '2px 8px' }}>
              ● Unsaved
            </span>
          )}
          {onSave && (
            <button
              type="button"
              className={`btn sm ${justSaved ? 'btn-save-confirmed' : hasUnsavedChanges ? 'primary btn-save-ready' : 'ghost'}`}
              onClick={async () => {
                const ok = await onSave()
                if (ok !== false) triggerSavePulse()
              }}
              disabled={isSavingProject}
              style={{ height: 28, fontSize: 12, display: 'inline-flex', alignItems: 'center', gap: 6, marginLeft: 8 }}
              title={isSavingProject ? 'Saving worksheet changes to server…' : 'Save worksheet changes to server'}
            >
              {isSavingProject ? <span className="spinner sm" /> : justSaved ? '✓' : '💾'}
              {isSavingProject ? 'Saving…' : justSaved ? 'Saved!' : hasUnsavedChanges ? 'Save Changes' : 'Saved'}
            </button>
          )}
        </div>
      </div>

      <div className="sheets card">
        {/* Formula Bar */}
        <div className="fbar">
          <div className="fbar-addr">{sel ? addr(sel.r, sel.c) : '—'}</div>
          <div className="fbar-fx">fx</div>
          <div className="fbar-body">
            {sel === null ? (
              <span className="muted">Click any cell to inspect its value, formula, and dependencies</span>
            ) : editFormulaMode ? (
              <div className="formula-edit-wrap row gap grow">
                <input
                  type="text"
                  autoFocus
                  className="formula-input grow"
                  value={formulaInput}
                  onChange={(e) => setFormulaInput(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') handleSaveFormula()
                    if (e.key === 'Escape') setEditFormulaMode(false)
                  }}
                />
                <button className="btn primary sm" onClick={handleSaveFormula}>
                  Apply Formula
                </button>
                <button className="btn ghost sm" onClick={() => setEditFormulaMode(false)}>
                  Cancel
                </button>
              </div>
            ) : isInput ? (
              <div className="row gap">
                <span className="chip ok">Input Cell</span>
                <span className="tiny muted">Override value:</span>
                <input
                  type="number"
                  className="fbar-input"
                  style={{ width: '90px', padding: '3px 6px', fontWeight: 600, border: '1.5px solid #cbd5e1', borderRadius: '4px', textAlign: 'center' }}
                  value={fbarVal}
                  onChange={(e) => setFbarVal(e.target.value)}
                  onBlur={() => {
                    const num = fbarVal.trim() === '' ? undefined : Number(fbarVal)
                    handleApplyInput(selKey, isNaN(num as number) ? undefined : num, workbookType)
                  }}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') {
                      const num = fbarVal.trim() === '' ? undefined : Number(fbarVal)
                      handleApplyInput(selKey, isNaN(num as number) ? undefined : num, workbookType)
                    }
                  }}
                />
                {isOverriddenInput && (
                  <>
                    <span className="action-sep" aria-hidden />
                    <button
                      className="btn ghost sm"
                      onClick={() => handleApplyInput(selKey, undefined, workbookType)}
                      title="Reset cell back to template default"
                      style={{ color: '#b91c1c', borderColor: '#fecaca' }}
                    >
                      {Icon.reset} Reset Default
                    </button>
                  </>
                )}
              </div>
            ) : isFormula ? (
              <div className="row gap between grow">
                <div className="row gap">
                  <code>{String(selRaw)}</code>
                  <span>=</span>
                  <strong className="fbar-result">{fmtCell(selVal)}</strong>
                  {isOverriddenFormula && (
                    <span className="chip warn" title="This formula has been customized for this project">
                      Project Formula Override
                    </span>
                  )}
                </div>
                <div className="row gap">
                  <button className="btn ghost sm" onClick={handleStartFormulaEdit} title="Override formula for this project">
                    {Icon.edit} Override Rule
                  </button>
                  {isOverriddenFormula && (
                    <>
                      <span className="action-sep" aria-hidden />
                      <button
                        className="btn ghost sm"
                        onClick={handleResetFormula}
                        title="Revert cell back to template standard formula"
                        style={{ color: '#b91c1c', borderColor: '#fecaca' }}
                      >
                        {Icon.reset} Revert Standard
                      </button>
                    </>
                  )}
                  <div className="row gap" style={{ marginLeft: 8 }}>
                    <span className="tiny muted">Or value:</span>
                    <input
                      type="number"
                      className="fbar-input"
                      placeholder="Custom val"
                      style={{ width: '90px', padding: '3px 6px', fontWeight: 600, border: '1.5px solid #cbd5e1', borderRadius: '4px', textAlign: 'center' }}
                      value={fbarVal}
                      onChange={(e) => setFbarVal(e.target.value)}
                      onBlur={() => {
                        const num = fbarVal.trim() === '' ? undefined : Number(fbarVal)
                        handleApplyInput(selKey, isNaN(num as number) ? undefined : num, workbookType)
                      }}
                      onKeyDown={(e) => {
                        if (e.key === 'Enter') {
                          const num = fbarVal.trim() === '' ? undefined : Number(fbarVal)
                          handleApplyInput(selKey, isNaN(num as number) ? undefined : num, workbookType)
                        }
                      }}
                    />
                    {isOverriddenInput && (
                      <button className="btn ghost sm" onClick={() => handleApplyInput(selKey, undefined, workbookType)} title="Reset value override">
                        {Icon.reset}
                      </button>
                    )}
                  </div>
                </div>
              </div>
            ) : (
              <span className="muted">
                Static label: <strong>{String(selRaw ?? '')}</strong>
              </span>
            )}
          </div>
        </div>

        {/* Spreadsheet Matrix Grid */}
        <div className="grid-scroll" ref={gridScrollRef}>
          <table className="xl">
            <thead>
              <tr>
                <th className="corner" />
                {Array.from({ length: sheet.cols }, (_, c) => {
                  const colLetter = numToCol(c)
                  const isHl = sel?.c === c
                  return (
                    <th key={c} style={{ width: widths[c] }} className={isHl ? 'hl' : ''}>
                      {colLetter}
                    </th>
                  )
                })}
              </tr>
            </thead>
            <tbody>
              {Array.from({ length: sheet.rows }, (_, r) => (
                <tr key={r}>
                  <th className={sel?.r === r ? 'hl' : ''}>{r + 1}</th>
                  {Array.from({ length: sheet.cols }, (_, c) => {
                    const rc = `${r},${c}`
                    if (covered.has(rc)) return null
                    const sp = spans.get(rc)
                    const key = Workbook.key(name, r, c)
                    let val = activeWb.value(name, r, c)
                    let raw = activeWb.raw(name, r, c)

                    // Inject Total Amount (Incl. GST), Subtotal Before GST, and Cut-to-Cut 3-Line Analysis at R4:S8 on Total cal
                    if (name === 'Total cal') {
                      const c2cBeforeGstUi = c2cAnalysis.actualBeforeGst || 0
                      if (r === 3 && c === 17) { raw = 'Total Amount (Incl. GST)'; val = 'Total Amount (Incl. GST)' }
                      if (r === 3 && c === 18) { raw = Math.round(c2cBeforeGstUi * 1.18); val = Math.round(c2cBeforeGstUi * 1.18) }

                      if (r === 4 && c === 17) { raw = 'Subtotal Before GST'; val = 'Subtotal Before GST' }
                      if (r === 4 && c === 18) { raw = c2cBeforeGstUi; val = c2cBeforeGstUi }

                      if (r === 5 && c === 17) { raw = 'C2C Profit'; val = 'C2C Profit' }
                      if (r === 5 && c === 18) { raw = Math.round(c2cAnalysis.profit); val = Math.round(c2cAnalysis.profit) }

                      if (r === 6 && c === 17) { raw = 'C2C Total'; val = 'C2C Total' }
                      if (r === 6 && c === 18) { raw = Math.round(c2cAnalysis.total); val = Math.round(c2cAnalysis.total) }

                      if (r === 7 && c === 17) { raw = 'C2C Ratio'; val = 'C2C Ratio' }
                      if (r === 7 && c === 18) { raw = Number(c2cAnalysis.ratio.toFixed(2)); val = Number(c2cAnalysis.ratio.toFixed(2)) }
                    }
                    const isCellInput = activeWb.isInput(name, r, c) || EXTRA_EDITABLE.has(key)
                    const isCellChangedInput = key in activeOverrides
                    const isCellFormulaOvr = key in activeFormulaOverrides
                    const isSel = sel?.r === r && sel?.c === c
                    const style: CellStyle | undefined = sheet.styles?.[rc]

                    const classes = [
                      typeof val === 'number' ? 'n' : '',
                      style?.b ? 'b' : '',
                      style?.i ? 'it' : '',
                      style?.al ? `a${style.al}` : '',
                      val instanceof ErrVal ? 'err' : '',
                      isCellInput ? 'inp' : '',
                      isCellChangedInput ? 'chg' : '',
                      isCellFormulaOvr ? 'formula-ovr' : '',
                      isSel ? 'sel' : '',
                    ]
                      .filter(Boolean)
                      .join(' ')

                    const inlineStyle: React.CSSProperties = {}
                    if (style?.bg) {
                      inlineStyle.backgroundColor = '#' + style.bg
                      inlineStyle.color = textOn(style.bg)
                    }

                    return (
                      <td
                        key={c}
                        rowSpan={sp?.rs}
                        colSpan={sp?.cs}
                        className={classes}
                        style={inlineStyle}
                        onClick={() => setSel({ r, c })}
                        onDoubleClick={() => {
                          setSel({ r, c })
                          if (isCellInput || typeof val === 'number') {
                            setInlineKey(key)
                            setInlineVal(val !== null && val !== undefined ? String(val) : '')
                          }
                        }}
                      >
                        {inlineKey === key ? (
                          <input
                            type="number"
                            autoFocus
                            value={inlineVal}
                            onChange={(e) => setInlineVal(e.target.value)}
                            onBlur={() => {
                              const num = inlineVal.trim() === '' ? undefined : Number(inlineVal)
                              handleApplyInput(key, isNaN(num as number) ? undefined : num, workbookType)
                              setInlineKey(null)
                            }}
                            onKeyDown={(e) => {
                              if (e.key === 'Enter') {
                                const num = inlineVal.trim() === '' ? undefined : Number(inlineVal)
                                handleApplyInput(key, isNaN(num as number) ? undefined : num, workbookType)
                                setInlineKey(null)
                              } else if (e.key === 'Escape') {
                                setInlineKey(null)
                              }
                            }}
                            style={{
                              width: '100%',
                              height: '100%',
                              padding: '1px 3px',
                              fontSize: '11px',
                              border: '1.5px solid #2563eb',
                              outline: 'none',
                              background: '#fff',
                              color: '#000',
                            }}
                          />
                        ) : (
                          fmtCell(val)
                        )}
                      </td>
                    )
                  })}
                </tr>
              ))}
            </tbody>
          </table>
        </div>

        {/* Bottom Sheet Navigation Tabs */}
        <div className="tabs-bottom" ref={tabsRef}>
          {activeWb.names.map((n: string) => {
            const hasOverrides = Object.keys(activeOverrides).some((k) => k.startsWith(n + '!'))
            const hasFormulaOvr = Object.keys(activeFormulaOverrides).some((k) => k.startsWith(n + '!'))
            const meta = serverMeta[n] || DEFAULT_METADATA[n]
            return (
              <button
                key={n}
                className={n === name ? 'on' : ''}
                onClick={() => setName(n)}
                title={meta?.desc || n}
              >
                {n}
                {hasFormulaOvr && <span className="dot purple-dot" title="Formula override" />}
                {hasOverrides && !hasFormulaOvr && <span className="dot" title="Input override" />}
              </button>
            )
          })}
        </div>
      </div>

      {projectId && session?.token && org?.id && (
        <QuotationActivityModal
          open={showActivityModal}
          onClose={() => setShowActivityModal(false)}
          session={session}
          org={org}
          projectId={projectId}
          projectName={projectName}
        />
      )}

      <UnsavedChangesBlockModal
        open={showUnsavedDownloadModal}
        actionLabel="Download Excel"
        diffs={unsavedDiffs}
        onClose={() => setShowUnsavedDownloadModal(false)}
        onSave={onSave}
        saveButtonText="Save Changes Now"
      />
    </div>
  )
}

function numToCol(n: number): string {
  let s = ''
  n += 1
  while (n > 0) {
    s = String.fromCharCode(65 + ((n - 1) % 26)) + s
    n = Math.floor((n - 1) / 26)
  }
  return s
}
