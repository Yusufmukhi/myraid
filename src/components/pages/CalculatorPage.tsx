import { Fragment, useCallback, useEffect, useMemo, useRef, useState } from 'react'

import { api, Org, Project, ProjectStatus, Session, Template } from '../../lib/api'

import { Overrides, Workbook } from '../../lib/engine'

import { count, inr, inr2, kg, resolveQuotationAmounts } from '../../lib/format'
import { verifyCalculatorIntegrity } from '../../lib/calcGuard'

import { cleanOverrides, extractTemplateDefaults, extractTemplateFormulaOverrides, extractC2CTemplateDefaults, extractC2CTemplateFormulaOverrides, summarize, Summary, filterCutToCutOverrides, filterCutToCutTemplateDefaults } from '../../lib/model'

import type { MultiSystemExcelEntry } from '../../lib/excelExport'
import { cleanCopiedNumber, cleanCopiedText } from '../../lib/cleanText'
import {
  getAllowedQuoteSelectStatuses,
  getOrderStageLabel,
  isSpecialDiscountProject,
  isWonOrderStatus,
  normalizeOrderDetails,
  OrderDetails,
} from '../../lib/orderWorkflow'
import { buildRevisionSummary, parseRevision, ValueChange } from '../../lib/revision'
import { detectMultiSystemChanges } from '../../lib/auditDiff'

import { fetchClientIp, getCachedClientIp } from '../../lib/clientInfo'

import { getSavedClients, mergeClientSharedWith, resolveProjectClientName } from '../../lib/clientDirectory'
import { filterShareableStaffMembers, isShareableStaffRole } from '../../lib/permissions'

import { Icon, Spinner, useSavePulse, useUI } from '../ui'
import { QuotationActivityModal } from '../ui/QuotationActivityModal'
import { PendingOrderModal } from '../ui/PendingOrderModal'
import { UnsavedChangesBlockModal } from '../ui/UnsavedChangesBlockModal'

import {

  OfficialQuotationDocument,

  QuotationClientInfo,

  QuotationLineItem,

  InstallationBodyItem,

  computeUnitWiseBreakdown,

  UnitWiseBreakdownResult,

  generateDefaultBodyItems,

  areBodyItemsValidForSets,

  formatSubjectBayPart,

  getSetBayCount,

  resolveSetTrackCount,

} from '../quotation/OfficialQuotationDocument'

import {
  calculateSystemBodies,
  calculateProjectCombinedBodies,
  calculateAllocatedLogistics,
  calculateC2CAnalysis,
  computeManualRowsTotals,
  generateCentralizedBodyItems,
  getSystemManualGoodsRows,
  isSystemManualMode,
  normalizeManualGoodsRows,
  detectSystemBayCount,
  buildCalcRequestKey,
  buildCompiledQuotationSets,
  sanitizeSetLabelForDisplay,
  sanitizeSystemTitleForDisplay,
} from '../../lib/calculatorCore'



export const MAX_STAFF_DISCOUNT_PCT = 10

export function isStaffDiscountBlocked(
  isAdminOrOwner: boolean,
  discountPct: number,
  discountRequest?: { requested_pct?: number; status?: string } | null
): boolean {
  if (isAdminOrOwner) return false
  const pct = Number(discountPct || 0)
  if (!(pct > MAX_STAFF_DISCOUNT_PCT)) return false
  return !(
    discountRequest?.status === 'approved' &&
    Math.abs(Number(discountRequest.requested_pct) - pct) < 0.01
  )
}

export function sanitizePdfExtraSettingsForRole(
  isAdminOrOwner: boolean,
  extraSettings: Record<string, any>
): Record<string, any> {
  if (isAdminOrOwner) return extraSettings
  const {
    __profit_pct: _p0,
    profit_pct: _p1,
    profitPct: _p2,
    extra_amount: _ea,
    discount_pct: _dp1,
    discountPct: _dp2,
    discount_request: _dr,
    special_discount: _sd,
    no_gst: _ng,
    without_bill: _wb,
    order_details: _od,
    ...rest
  } = extraSettings || {}
  return rest
}

interface Props {

  session: Session

  org: Org

  project: Project
  savedProjectBaseline?: Project
  workspaceUnsaved?: boolean

  wb: Workbook
  c2cWb?: Workbook
  isNewlyCreated?: boolean

    onProjectUpdated: (p: Project) => void

  onSaveAsCopy: (name: string, payload?: { inputs?: any; formula_overrides?: any; total?: number; summary?: any }) => void

  onNavigateToSheets: (systemIdx?: number) => void

  onSystemChange?: (idx: number) => void

  onDirtyChange?: (dirty: boolean) => void

  saveTriggerRef?: React.MutableRefObject<(() => Promise<boolean>) | null>

  projectChangeCount?: number

  projectUnreadChangeCount?: number

  onOpenProjectChanges?: () => void

  onOpenCadStudio?: () => void

}



const snapshot = (name: string, status: string, o: Overrides, fo: Record<string, string>) =>
  JSON.stringify([name.trim(), status, sortObj(o), sortObj(fo)])

function computeProjectSnapshot(
  projName: string,
  projStatus: string,
  projQuotationMode: string,
  systemsList: any[],
  currentActiveIdx: number,
  currentLiveOverrides: Overrides,
  currentLiveFormulaOverrides: Record<string, string>,
  liveExtraAmount: number,
  liveIncludeInstallation: boolean,
  wbInstance?: Workbook,
) {
  const normalizedSystems = (systemsList || []).map((sys, idx) => {
    const isCurrent = idx === currentActiveIdx
    const rawOv = isCurrent ? currentLiveOverrides : (sys.overrides || {})
    const cleanedOv = wbInstance ? cleanOverrides(wbInstance, rawOv) : rawOv
    const rawFo = isCurrent ? currentLiveFormulaOverrides : (sys.formulaOverrides || {})
    const inc = isCurrent ? liveIncludeInstallation : (sys.includeInstallation ?? true)
    const extra = isCurrent ? liveExtraAmount : (sys.extraAmount ?? 0)
    const qty = sys.quantity ?? 1
    const unit = sys.unit ?? 'SET'
    const name = sys.name ?? `SYSTEM ${String.fromCharCode(65 + idx)}`

    const sortedOvKeys = Object.keys(cleanedOv).sort()
    const sortedOv: Record<string, any> = {}
    for (const k of sortedOvKeys) {
      if (k === '__special_discount') {
        if (Number(cleanedOv[k] || 0) === 1) sortedOv[k] = 1
        continue
      }
      if (cleanedOv[k] !== undefined && cleanedOv[k] !== null && cleanedOv[k] !== '') {
        sortedOv[k] = cleanedOv[k]
      }
    }

    const sortedFoKeys = Object.keys(rawFo).sort()
    const sortedFo: Record<string, any> = {}
    for (const k of sortedFoKeys) {
      if (rawFo[k]) sortedFo[k] = rawFo[k]
    }

    return {
      name,
      qty,
      unit,
      inc: inc ? 1 : 0,
      extra,
      overrides: sortedOv,
      formulaOverrides: sortedFo,
    }
  })

  return JSON.stringify({
    name: (projName || '').trim(),
    status: projStatus,
    mode: projQuotationMode,
    systems: normalizedSystems,
  })
}



function sortObj(o: Record<string, any>) {

  return Object.keys(o)

    .sort()

    .map((k) => [k, o[k]])

}



/**

 * CellInput: maintains a local typing buffer so when the user backspaces,

 * the field stays empty while typing and NEVER snaps back to the template default.

 * Also allows setting and keeping 0.

 */

function CellInput({

  cellKey,

  val,

  step = 1,

  min = 0,

  unit,

  width,

  isOverridden,

  disabled = false,

  onCommit,

}: {

  cellKey: string

  val: number

  step?: number

  min?: number

  unit?: string

  width?: number

  isOverridden: boolean

  disabled?: boolean

  onCommit: (key: string, val: number | null | undefined) => void

}) {

  const [localStr, setLocalStr] = useState<string | null>(null)



  // Use local buffer while focused/typing; otherwise format the numeric val

  const displayVal =

    localStr !== null ? localStr : isNaN(val) || val === null ? '' : String(val)



  return (

    <div

      className={`excel-cell-input-wrapper ${isOverridden ? 'modified' : ''} ${disabled ? 'disabled' : ''}`}

      style={width ? { width } : undefined}

    >

      <input

        type="number"

        className="excel-cell-input"

        disabled={disabled}

        value={displayVal}

        step={step}
        min={min}
        onPaste={(e) => {
          const pasted = e.clipboardData?.getData('text')
          if (pasted) {
            e.preventDefault()
            const num = cleanCopiedNumber(pasted)
            setLocalStr(String(num))
            onCommit(cellKey, num)
          }
        }}
        onFocus={() => {
          setLocalStr(isNaN(val) || val === null ? '' : String(val))
        }}

        onChange={(e) => {

          const raw = e.target.value

          setLocalStr(raw)

          if (raw === '') {

            onCommit(cellKey, 0)

          } else {

            const parsed = parseFloat(raw)

            if (!isNaN(parsed)) {

              onCommit(cellKey, parsed)

            }

          }

        }}

        onBlur={() => {

          if (localStr === '' || localStr === null) {

            onCommit(cellKey, 0)

          }

          setLocalStr(null)

        }}

        title={isOverridden ? `Modified (key: ${cellKey})` : cellKey}

      />

      {unit && <span className="excel-cell-unit">{unit}</span>}

    </div>

  )

}



function computeSystemTotalBodies(
  sys: any,
  sysOverrides: Overrides,
  wbInstance: Workbook,
  isCurrent: boolean,
  currentBodies?: number,
): number {
  return calculateSystemBodies(sys, sysOverrides, wbInstance, isCurrent, currentBodies).singleSetBodies
}

function KpiCard({
  label,
  singleVal,
  allVal,
  format = 'kg',
  highlight,
  activeSysName,
  activeSysQty = 1,
  activeSysUnit = 'SET',
  isMultiSystem = false,
  serverCalculating = false,
  subLabel,
  title,
}: {
  label: string
  singleVal: number
  allVal?: number
  format?: 'kg' | 'inr' | 'count'
  highlight?: string
  activeSysName?: string
  activeSysQty?: number
  activeSysUnit?: string
  isMultiSystem?: boolean
  serverCalculating?: boolean
  subLabel?: string
  title?: string
}) {
  const formatVal = (v: number) => {
    if (format === 'kg') return kg(v)
    if (format === 'inr') return inr(v)
    return count(v)
  }

  const activeTotalVal = singleVal * (activeSysQty || 1)

  return (
    <div className={`excel-kpi-card ${highlight || ''}`} title={title}>
      <span className="kpi-label">{label}</span>
      <strong
        className="kpi-val"
        style={{
          fontSize: '13.5px',
          color: highlight === 'highlight-mech' ? '#1d4ed8' : '#1e40af',
          lineHeight: 1.25,
        }}
      >
        {isMultiSystem && activeSysName && (
          <span style={{ fontSize: '11px', fontWeight: 600, color: '#64748b', marginRight: '4px' }}>
            {activeSysName}{activeSysQty > 1 ? ` (${activeSysQty} ${activeSysUnit}S)` : ''}:
          </span>
        )}
        {serverCalculating ? (
          <span className="live-calc-pulse" style={{ color: '#2563eb' }}>—</span>
        ) : (
          formatVal(activeTotalVal)
        )}
      </strong>
      <span
        className="kpi-sub"
        style={isMultiSystem ? { fontWeight: 700, color: '#047857', fontSize: '11px', marginTop: '2px' } : undefined}
      >
        {isMultiSystem ? (
          <>
            <span style={{ fontSize: '10px', color: '#64748b', marginRight: '4px' }}>All Systems:</span>
            {serverCalculating ? (
              <span className="live-calc-pulse" style={{ color: '#047857' }}>—</span>
            ) : (
              formatVal(allVal ?? 0)
            )}
          </>
        ) : (
          <>
            {subLabel}
            {activeSysQty > 1 && !subLabel?.includes('Sets') ? ` (${activeSysQty} Sets)` : ''}
          </>
        )}
      </span>
    </div>
  )
}

function C2CAnalysisWidget({
  profit,
  total,
  ratio,
  systemsCount,
  serverCalculating,
}: {
  profit: number
  total: number
  ratio: number
  systemsCount: number
  serverCalculating: boolean
}) {
  return (
    <div
      className="excel-kpi-card highlight-c2c"
      style={{
        display: 'flex',
        flexDirection: 'column',
        justifyContent: 'center',
        minWidth: '175px',
        padding: '4px 10px',
        gap: '2px',
      }}
      title="Cut-to-Cut Calculation (Rate Rs 79/kg)&#10;Line 1: Profit (Actual Before GST - C2C Direct Cost Base)&#10;Line 2: Total (Profit + C2C Labour)&#10;Line 3: Ratio (Total / C2C Weight)&#10;Direct Cost Base includes: Ex-Works + Transport + Accommodation + Installation + Extra"
    >
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 2 }}>
        <span style={{ fontSize: '9.5px', fontWeight: 700, color: '#475569', letterSpacing: '0.04em' }}>
          {systemsCount > 1 ? `C2C ANALYSIS (${systemsCount} SYS)` : 'C2C ANALYSIS'}
        </span>
        {serverCalculating ? (
          <span style={{ fontSize: '9px', fontWeight: 700, color: '#64748b', display: 'inline-flex', alignItems: 'center', gap: 3 }}>
            <span className="spinner xs" style={{ width: 8, height: 8 }} /> calculating…
          </span>
        ) : (
          <span style={{ fontSize: '9px', fontWeight: 700, color: '#15803d' }}>✓ synced</span>
        )}
      </div>

      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'baseline', gap: '8px', whiteSpace: 'nowrap' }}>
        <span style={{ fontSize: '10.5px', color: '#64748b', fontWeight: 600, textTransform: 'uppercase', letterSpacing: '0.02em' }}>Profit:</span>
        <span style={{ fontSize: '13px', fontWeight: 800, color: '#15803d', fontFamily: 'monospace' }}>
          {serverCalculating ? <span style={{ fontSize: '11px', color: '#64748b', fontStyle: 'italic' }}>calculating…</span> : inr(Math.round(profit))}
        </span>
      </div>

      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'baseline', gap: '8px', whiteSpace: 'nowrap' }}>
        <span style={{ fontSize: '10.5px', color: '#64748b', fontWeight: 600, textTransform: 'uppercase', letterSpacing: '0.02em' }}>Total:</span>
        <span style={{ fontSize: '13px', fontWeight: 800, color: '#0f172a', fontFamily: 'monospace' }}>
          {serverCalculating ? <span style={{ fontSize: '11px', color: '#64748b', fontStyle: 'italic' }}>calculating…</span> : inr(Math.round(total))}
        </span>
      </div>

      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'baseline', gap: '8px', whiteSpace: 'nowrap' }}>
        <span style={{ fontSize: '10.5px', color: '#64748b', fontWeight: 600, textTransform: 'uppercase', letterSpacing: '0.02em' }}>Ratio:</span>
        <span style={{ fontSize: '13px', fontWeight: 800, color: '#0f172a', fontFamily: 'monospace' }}>
          ₹{ratio.toFixed(2)}<span style={{ fontSize: '10px', fontWeight: 600, color: '#64748b' }}>/kg</span>
        </span>
      </div>
    </div>
  )
}

function TotalQuotationAmountWidget({
  activeSysSales,
  allSystemsSales,
  activeSysName,
  activeSysQty = 1,
  activeSysUnit = 'SET',
  isMultiSystem = false,
  serverCalculating = false,
  summary,
}: {
  activeSysSales: number
  allSystemsSales: number
  activeSysName: string
  activeSysQty?: number
  activeSysUnit?: string
  isMultiSystem?: boolean
  serverCalculating?: boolean
  summary: Summary
}) {
  return (
    <div className="excel-kpi-card highlight">
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
        <span className="kpi-label">TOTAL QUOTATION AMOUNT</span>
        {serverCalculating ? (
          <span className="kpi-calculating-watermark">
            <span className="spinner xs" style={{ width: 10, height: 10 }} /> calculating…
          </span>
        ) : (
          <span style={{ fontSize: '10px', color: '#16a34a', fontWeight: 700 }}>✓ Authoritative</span>
        )}
      </div>
      <strong className="kpi-val sales-val" style={isMultiSystem ? { fontSize: '14.5px', lineHeight: 1.25 } : undefined}>
        {isMultiSystem && (
          <span style={{ fontSize: '11px', fontWeight: 600, color: '#64748b', marginRight: '4px' }}>
            {activeSysName}{activeSysQty > 1 ? ` (${activeSysQty} ${activeSysUnit}S)` : ''}:
          </span>
        )}
        {serverCalculating ? (
          <span className={isMultiSystem ? '' : 'live-calc-pulse'} style={{ color: '#2563eb', fontStyle: 'italic', fontSize: isMultiSystem ? '12px' : '18px' }}>—</span>
        ) : (
          inr(activeSysSales)
        )}
      </strong>
      <span className="kpi-sub" style={isMultiSystem ? { fontWeight: 700, color: '#047857', fontSize: '11.5px', marginTop: '2px' } : undefined}>
        {isMultiSystem ? (
          <>
            <span style={{ fontSize: '10px', color: '#64748b', marginRight: '4px' }}>All Systems:</span>
            {serverCalculating ? <span style={{ color: '#047857', fontStyle: 'italic', fontSize: '11px' }}>calculating…</span> : inr(allSystemsSales)}
          </>
        ) : (
          serverCalculating ? '—' : `${inr2(summary.beforeGst * activeSysQty)} before GST ${summary.discountPct > 0 ? `(${summary.discountPct}% disc)` : ''}${activeSysQty > 1 ? ` (${activeSysQty} Sets)` : ''}`
        )}
      </span>
    </div>
  )
}

export function CalculatorPage({

  session,

  org,

  project,
  savedProjectBaseline,
  workspaceUnsaved = false,

  wb,
  c2cWb,
  isNewlyCreated = false,

  onProjectUpdated,

  onSaveAsCopy,

  onNavigateToSheets,

  onSystemChange,

  onDirtyChange,

  saveTriggerRef,

  projectChangeCount = 0,

  projectUnreadChangeCount = 0,

  onOpenProjectChanges,

  onOpenCadStudio,

}: Props) {

  const { toast, confirm } = useUI()

  const isAdminOrOwner = org.role === 'owner' || org.role === 'admin'
  const activeWb = wb



  const sanitizeOverrides = (raw: Overrides): Overrides => {
    const clean = { ...raw }
    delete clean['Total cal!B7']
    delete clean['Total cal!B11']
    delete clean['Total cal!B15']
    delete clean['Total cal!B19']
    delete clean['Total cal!A7']
    delete clean['Total cal!A11']
    delete clean['Total cal!A15']
    delete clean['Total cal!A19']
    // If project is brand new with no matrix inputs, default Bay and all model QTYs to 0
    if (clean['Total cal!A3'] === undefined && Object.keys(clean).filter((k) => !k.startsWith('__')).length === 0) {
      clean['Total cal!A3'] = 0
      clean['Total cal!G4'] = 0
      clean['Total cal!G8'] = 0
      clean['Total cal!G12'] = 0
      clean['Total cal!G16'] = 0
      clean['Total cal!G20'] = 0
    }
    return clean
  }

  // Project state

  const [name, setName] = useState(project.name)

  const [status, setStatus] = useState<ProjectStatus>(project.status)
  const [showPendingOrderModal, setShowPendingOrderModal] = useState(false)

  const [projectDescription, setProjectDescription] = useState<string>(project.summary?.description || (project as any).description || '')
  const [projectNotes, setProjectNotes] = useState<string>(project.summary?.notes || '')
  const [reminder, setReminder] = useState<{ date: string; note: string; dismissed?: boolean; created_by?: string; created_by_id?: string } | null>(project.summary?.reminder || null)
  const [showReminderModal, setShowReminderModal] = useState(false)
  const [showActivityLogModal, setShowActivityLogModal] = useState(false)
  const [reminderDateTimeInput, setReminderDateTimeInput] = useState<string>(() => {
    if (project.summary?.reminder?.date) {
      const d = new Date(project.summary.reminder.date)
      if (!isNaN(d.getTime())) {
        const pad = (n: number) => String(n).padStart(2, '0')
        return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}T${pad(d.getHours())}:${pad(d.getMinutes())}`
      }
    }
    const d = new Date()
    d.setDate(d.getDate() + 1)
    d.setHours(10, 0, 0, 0) // Default tomorrow 10:00 AM
    const pad = (n: number) => String(n).padStart(2, '0')
    return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}T${pad(d.getHours())}:${pad(d.getMinutes())}`
  })
  const [reminderNoteInput, setReminderNoteInput] = useState<string>(project.summary?.reminder?.note || 'Follow up with client on quotation')

  const handleSaveReminder = async (dateTimeStr: string, noteStr: string) => {
    const rem = {
      date: new Date(dateTimeStr).toISOString(),
      note: noteStr.trim() || 'Follow up on quotation',
      dismissed: false,
      created_by: session.username,
      created_by_id: session.user_id,
    }
    setReminder(rem)
    setShowReminderModal(false)

    const liveSales = effectiveProjectSales
    const updatedSummary = {
      ...(project.summary || {}),
      ...summary,
      systems,
      quotation_sets: compiledSets,
      profit_pct: profitPct,
      discount_pct: discountPct,
      reminder: rem,
    }

    try {
      await api.projectUpdate(
        session.token,
        project.id,
        name || project.name,
        status || project.status,
        cleanOverrides(wb, overrides),
        formulaOverrides,
        liveSales,
        updatedSummary,
        'Set follow-up alarm reminder'
      )
      onProjectUpdated({
        ...project,
        inputs: cleanOverrides(wb, overrides),
        total: liveSales,
        summary: updatedSummary,
      })
    } catch (e) {
      console.warn('Failed to sync reminder to database:', e)
    }

    const remDate = new Date(rem.date)
    const dateFormatted = remDate.toLocaleDateString('en-IN', { month: 'short', day: 'numeric', year: 'numeric' })
    const timeFormatted = remDate.toLocaleTimeString('en-IN', { hour: '2-digit', minute: '2-digit' })
    toast(`⏰ Alarm reminder set for ${dateFormatted} at ${timeFormatted}`, 'ok')
  }

  const handleClearReminder = async () => {
    setReminder(null)
    setShowReminderModal(false)

    const liveSales = effectiveProjectSales
    const updatedSummary = {
      ...(project.summary || {}),
      ...summary,
      systems,
      quotation_sets: compiledSets,
      profit_pct: profitPct,
      discount_pct: discountPct,
      reminder: null,
    }

    try {
      await api.projectUpdate(
        session.token,
        project.id,
        name || project.name,
        status || project.status,
        cleanOverrides(wb, overrides),
        formulaOverrides,
        liveSales,
        updatedSummary,
        'Cleared follow-up reminder'
      )
      onProjectUpdated({
        ...project,
        inputs: cleanOverrides(wb, overrides),
        total: liveSales,
        summary: updatedSummary,
      })
    } catch (e) {
      console.warn('Failed to clear reminder from database:', e)
    }

    toast('Reminder removed', 'ok')
  }

  const resolveProjectIncludeInstallation = (proj: Project): boolean => {
    if (proj.inputs?.['__include_installation'] !== undefined && proj.inputs?.['__include_installation'] !== null) {
      return Number(proj.inputs['__include_installation']) !== 0
    }
    if (proj.summary?.include_installation !== undefined) {
      return Boolean(proj.summary.include_installation)
    }
    if (proj.summary?.includeInstallation !== undefined) {
      return Boolean(proj.summary.includeInstallation)
    }
    const cId = proj.summary?.client_id || proj.summary?.client_info?.client_id
    if (cId) {
      const matched = getSavedClients(org.id).find((c) => c.id === cId)
      if (matched && matched.default_include_installation !== undefined) {
        return Boolean(matched.default_include_installation)
      }
    }
    return true
  }

  const buildNormalizedProjectOverrides = (srcProj: Project): Overrides => {
    const projectBaseOv = sanitizeOverrides(srcProj.inputs ?? {})
    const sys0Ov =
      srcProj.summary?.quotation_mode !== 'unit_wise' &&
      Array.isArray(srcProj.summary?.systems) &&
      srcProj.summary.systems[0]?.overrides &&
      Object.keys(srcProj.summary.systems[0].overrides).length > 0
        ? sanitizeOverrides(srcProj.summary.systems[0].overrides)
        : null
    const baseOv: Overrides = sys0Ov ? { ...sys0Ov } : projectBaseOv
    if (sys0Ov) {
      for (const sharedKey of ['Total cal!N24', 'Total cal!N25', 'Total cal!B49', '__profit_pct', 'Total cal!C26', '__discount_pct', '__include_installation', '__special_discount']) {
        if (baseOv[sharedKey] === undefined && projectBaseOv[sharedKey] !== undefined) {
          baseOv[sharedKey] = projectBaseOv[sharedKey]
        }
      }
    }
    if (baseOv['__include_installation'] === undefined) {
      baseOv['__include_installation'] = resolveProjectIncludeInstallation(srcProj) ? 1 : 0
    }
    if (isAdminOrOwner && baseOv['__special_discount'] === undefined && isSpecialDiscountProject(srcProj)) {
      baseOv['__special_discount'] = 1
    }
    return baseOv
  }

  const buildNormalizedPrimaryFormulaOverrides = (srcProj: Project): Record<string, string> => {
    if (
      srcProj.summary?.quotation_mode !== 'unit_wise' &&
      Array.isArray(srcProj.summary?.systems) &&
      srcProj.summary.systems[0]?.formulaOverrides &&
      Object.keys(srcProj.summary.systems[0].formulaOverrides).length > 0
    ) {
      return srcProj.summary.systems[0].formulaOverrides
    }
    return srcProj.formula_overrides ?? {}
  }

  const normalizeProjectSystemsForSnapshot = (srcProj: Project, cleanBaseOv: Overrides) => {
    const resolvedIncInst = resolveProjectIncludeInstallation(srcProj)
    if (srcProj.summary?.systems && Array.isArray(srcProj.summary.systems) && srcProj.summary.systems.length > 0) {
      const seenIds = new Set<string>()
      return srcProj.summary.systems.map((s: any, idx: number) => {
        const rawId = s.id ? String(s.id) : String(idx + 1)
        const uniqueId = seenIds.has(rawId) ? `${rawId}_${idx + 1}` : rawId
        seenIds.add(uniqueId)
        return {
          ...s,
          id: uniqueId,
          name: s.name || `SYSTEM ${String.fromCharCode(65 + idx)}`,
          quantity: (!s.quantity || Number(s.quantity) < 1) ? 1 : Number(s.quantity),
          overrides: cleanOverrides(wb, sanitizeOverrides(s.overrides || {})),
          formulaOverrides: s.formulaOverrides || {},
          includeInstallation: s.includeInstallation ?? resolvedIncInst,
          extraAmount: Number(s.extraAmount ?? (idx === 0 ? (srcProj.inputs?.['__extra_amount'] ?? srcProj.summary?.extra_amount ?? 0) : 0)),
        }
      })
    }
    return [
      {
        id: '1',
        name: 'SYSTEM A',
        quantity: 1,
        unit: 'SET',
        overrides: cleanBaseOv,
        formulaOverrides: srcProj.formula_overrides ?? {},
        includeInstallation: resolvedIncInst,
        extraAmount: Number(srcProj.inputs?.['__extra_amount'] ?? srcProj.summary?.extra_amount ?? 0),
      },
    ]
  }

  const [overrides, setOverrides] = useState<Overrides>(() => buildNormalizedProjectOverrides(project))

  const [formulaOverrides, setFormulaOverrides] = useState<Record<string, string>>(() => buildNormalizedPrimaryFormulaOverrides(project))

  const [baseline, setBaseline] = useState(() => {
    const baselineSrc = savedProjectBaseline || project
    const resolvedIncInst = resolveProjectIncludeInstallation(baselineSrc)
    const rawBaseOv = buildNormalizedProjectOverrides(baselineSrc)
    const cleanBaseOv = cleanOverrides(wb, rawBaseOv)
    const initSystems = normalizeProjectSystemsForSnapshot(baselineSrc, cleanBaseOv)
    const normalizedInitMode = baselineSrc.summary?.quotation_mode === 'unit_wise' ? 'unit_wise' : 'set_wise'

    return computeProjectSnapshot(
      baselineSrc.name,
      baselineSrc.status,
      normalizedInitMode,
      initSystems,
      0,
      cleanBaseOv,
      buildNormalizedPrimaryFormulaOverrides(baselineSrc),
      Number(baselineSrc.inputs?.['__extra_amount'] ?? baselineSrc.summary?.extra_amount ?? 0),
      resolvedIncInst,
      wb,
    )
  })

  const userEditedCalcRef = useRef(false)
  useEffect(() => {
    userEditedCalcRef.current = false
  }, [project.id])

  const [showUnsavedLeaveModal, setShowUnsavedLeaveModal] = useState(false)
  const [unsavedDownloadAction, setUnsavedDownloadAction] = useState<string | null>(null)

  const [pendingLeaveAction, setPendingLeaveAction] = useState<(() => void) | null>(null)



  const [saving, setSaving] = useState(false)
  const [justSavedCalc, triggerSaveCalcPulse] = useSavePulse()
  const lastSavedProjPayloadRef = useRef<{ inputs: Overrides; formula_overrides: Record<string, string>; total: number; summary: any } | null>(null)
  const saveInFlightRef = useRef(false)

  const [showRecalcModal, setShowRecalcModal] = useState(false)

  const [recalcTemplates, setRecalcTemplates] = useState<Template[]>([])

  const [targetTemplateId, setTargetTemplateId] = useState<string>('')

  const revInfo = useMemo(() => parseRevision(name || project.name), [name, project.name])

  const [showReviseModal, setShowReviseModal] = useState(false)

  const [reviseName, setReviseName] = useState(revInfo.nextName)



  useEffect(() => {

    setReviseName(parseRevision(project.name).nextName)

  }, [project.name])



  const [showCopyModal, setShowCopyModal] = useState(false)

  const [copyName, setCopyName] = useState(`${project.name} (Copy)`)

  const [showShareModal, setShowShareModal] = useState(false)

  const [showOfficialQuotation, setShowOfficialQuotation] = useState<boolean>(() => !isAdminOrOwner && !isNewlyCreated)
  const autoOpenedPdfRef = useRef<string | null>(!isAdminOrOwner && !isNewlyCreated ? project.id : null)
  useEffect(() => {
    if (!isAdminOrOwner && !isNewlyCreated) {
      if (autoOpenedPdfRef.current !== project.id) {
        autoOpenedPdfRef.current = project.id
        setShowOfficialQuotation(true)
      }
    } else {
      autoOpenedPdfRef.current = null
      setShowOfficialQuotation(false)
    }
  }, [project.id, isAdminOrOwner, isNewlyCreated])
  const [expandedPerSetBreakdown, setExpandedPerSetBreakdown] = useState<Record<number, boolean>>({})
  const togglePerSetBreakdown = (idx: number) => {
    setExpandedPerSetBreakdown((prev) => ({ ...prev, [idx]: !prev[idx] }))
  }

  const [shareMembers, setShareMembers] = useState<any[]>([])

  const [loadingMembers, setLoadingMembers] = useState(false)

  const nameInputRef = useRef<HTMLInputElement>(null)
  const bayInputRef = useRef<HTMLInputElement>(null)

  // Dynamic Bay state (drives DFMU/DFFU rows = Bay * 2, and SFMU/SFFU rows = Bay)
  const rawDfmuRows = overrides['Total cal!A3'] !== undefined ? Number(overrides['Total cal!A3']) : activeWb.num('Total cal', 'A3')
  const currentDfmuRows = rawDfmuRows !== undefined && !isNaN(rawDfmuRows) ? rawDfmuRows : 0
  const currentBay = Math.max(0, Math.round(currentDfmuRows / 2))
  const [bayInput, setBayInput] = useState<string>(String(currentBay))

  useEffect(() => {
    setBayInput(String(currentBay))
  }, [currentBay])

  const [clientsVersion, setClientsVersion] = useState(0)
  useEffect(() => {
    const onClientsUpdated = () => setClientsVersion((v) => v + 1)
    if (typeof window !== 'undefined') {
      window.addEventListener('examcalc:clients-updated', onClientsUpdated)
      return () => window.removeEventListener('examcalc:clients-updated', onClientsUpdated)
    }
    return undefined
  }, [])

  const displayClientName = useMemo(
    () => resolveProjectClientName(project, org.id),
    [project.summary, project.inputs, org.id, clientsVersion],
  )



  const openShareModal = async () => {

    setShowShareModal(true)

    setLoadingMembers(true)

    try {

      const list = await api.orgMembers(session.token, org.id)

      setShareMembers(Array.isArray(list) ? list : [])

    } catch {

      setShareMembers([])

    } finally {

      setLoadingMembers(false)

    }

  }



  const handleToggleShare = async (targetUsername: string) => {

    const currentShared = Array.isArray(project.summary?.shared_with)

      ? [...project.summary.shared_with]

      : []

    let updated: string[]

    if (currentShared.includes(targetUsername)) {

      updated = currentShared.filter((u) => u !== targetUsername)

    } else {
      const targetMember = (shareMembers || []).find((m) => m.username === targetUsername)
      if (targetMember && !isShareableStaffRole(targetMember.role)) {
        toast('Quotations can only be shared with Staff members.', 'err')
        return
      }
      updated = [...currentShared, targetUsername]

    }

    try {

      const nextSummary = await api.projectShare(session.token, project.id, updated)
      let finalSummary = nextSummary
      if (!isAdminOrOwner && updated.includes(targetUsername)) {
        const liveSales = effectiveProjectSales
        finalSummary = {
          ...nextSummary,
          ...summary,
          systems,
          quotation_sets: compiledSets,
          profit_pct: profitPct,
          discount_pct: discountPct,
          shared_locked: true,
          locked_after_share: true,
        }
        api.projectUpdate(
          session.token,
          project.id,
          project.name,
          project.status,
          cleanOverrides(wb, overrides),
          formulaOverrides,
          liveSales,
          finalSummary,
          `Quotation locked after sharing by @${session.username}`
        ).catch(() => {})
      }

      onProjectUpdated({

        ...project,

        summary: finalSummary,

      })

      toast(

        updated.includes(targetUsername)

          ? `Quotation shared with @${targetUsername}`

          : `Access revoked for @${targetUsername}`,

      )

    } catch (e) {

      toast((e as Error).message, 'err')

    }

  }



  // Commercial profit: client-specific profit margin if client is configured, else input override, else default 25%

  const clientProfitMargin = useMemo(() => {

    const clientName = (project.summary?.client_info?.buyer_name || '').trim().toLowerCase()

    const clientId = project.summary?.client_id

    if (clientId || clientName) {

      const allClients = getSavedClients(org.id)

      const matched = (clientId && allClients.find((c) => c.id === clientId)) ||

        (clientName && allClients.find((c) => c.name.trim().toLowerCase() === clientName))

      if (matched && matched.profit_margin_pct !== undefined) {

        return matched.profit_margin_pct

      }

    }

    return undefined

  }, [project.summary, org.id])



  const sheetProfit = activeWb.num('Total cal', 'C26')
  const profitPct = overrides['Total cal!C26'] !== undefined
    ? Number(overrides['Total cal!C26'])
    : (overrides['__profit_pct'] !== undefined
      ? Number(overrides['__profit_pct'])
      : (sheetProfit > 0 ? sheetProfit : (clientProfitMargin !== undefined ? clientProfitMargin : (project.summary?.profit_pct !== undefined ? Number(project.summary.profit_pct) : 25))))

  const discountPct = overrides['__discount_pct'] !== undefined
    ? Number(overrides['__discount_pct'])
    : (project.summary?.discount_pct !== undefined
      ? Number(project.summary.discount_pct)
      : (project.inputs?.['__discount_pct'] !== undefined ? Number(project.inputs['__discount_pct']) : 0))

  const [profitInput, setProfitInput] = useState<string>(() => String(profitPct))
  const [discountInput, setDiscountInput] = useState<string>(() => String(discountPct))

  useEffect(() => {
    setProfitInput(String(profitPct))
  }, [profitPct])

  useEffect(() => {
    setDiscountInput(String(discountPct))
  }, [discountPct])

  const handleProfitInputChange = (val: string) => {
    setProfitInput(val)
    const num = parseFloat(val)
    if (!isNaN(num) && num >= 0 && num <= 200) {
      setProfitPct(num)
    }
  }

  const handleProfitInputBlur = () => {
    const num = parseFloat(profitInput)
    if (isNaN(num) || num < 0) {
      setProfitInput('25')
      setProfitPct(25)
    } else {
      setProfitInput(String(num))
      setProfitPct(num)
    }
  }

  const handleDiscountInputChange = (val: string) => {
    setDiscountInput(val)
    const num = parseFloat(val)
    if (!isNaN(num) && num >= 0 && num <= 100) {
      setDiscountPct(num)
    }
  }

  const handleDiscountInputBlur = () => {
    const num = parseFloat(discountInput)
    if (isNaN(num) || num < 0) {
      setDiscountInput('0')
      setDiscountPct(0)
    } else {
      setDiscountInput(String(num))
      setDiscountPct(num)
    }
  }

  const includeInstallation = overrides['__include_installation'] !== undefined
    ? Boolean(Number(overrides['__include_installation']))
    : resolveProjectIncludeInstallation(project)

  const specialDiscount = isAdminOrOwner && (
    overrides['__special_discount'] !== undefined
      ? Number(overrides['__special_discount']) === 1
      : isSpecialDiscountProject(project)
  )

  const setSpecialDiscount = (enabled: boolean) => {
    if (!isAdminOrOwner) return
    userEditedCalcRef.current = true
    setOverrides((prev) => ({ ...prev, __special_discount: enabled ? 1 : 0 }))
    setSystems((prev) =>
      prev.map((s) => ({
        ...s,
        overrides: { ...(s.overrides || {}), __special_discount: enabled ? 1 : 0 },
      })),
    )
  }



  // Quotation presentation format: 'set_wise' or 'unit_wise' (selectable directly on calculator page)

  const [quotationMode, setQuotationMode] = useState<'set_wise' | 'unit_wise'>(() => {

    if (project.summary?.quotation_mode === 'unit_wise') return 'unit_wise'

    return 'set_wise'

  })



  // Multi-System Matrices: each system (SYSTEM A, SYSTEM B...) has its own independent matrix, dimensions & inputs
  const [systems, setSystems] = useState<any[]>(() => {
    const resolvedIncInst = resolveProjectIncludeInstallation(project)
    if (project.summary?.systems && Array.isArray(project.summary.systems) && project.summary.systems.length > 0) {
      const seenIds = new Set<string>()
      return project.summary.systems.map((s: any, idx: number) => {
        const rawId = s.id ? String(s.id) : String(idx + 1)
        const uniqueId = seenIds.has(rawId) ? `${rawId}_${idx + 1}` : rawId
        seenIds.add(uniqueId)
        return {
          ...s,
          id: uniqueId,
          name: s.name || `SYSTEM ${String.fromCharCode(65 + idx)}`,
          quantity: (!s.quantity || Number(s.quantity) < 1) ? 1 : Number(s.quantity),
          extraAmount: Number(s.extraAmount ?? (idx === 0 ? (project.inputs?.['__extra_amount'] ?? project.summary?.extra_amount ?? 0) : 0)),
          includeInstallation: s.includeInstallation ?? resolvedIncInst,
        }
      })
    }
    return [
      {
        id: '1',
        name: 'SYSTEM A',
        quantity: 1,
        unit: 'SET',
        overrides: project.inputs || {},
        formulaOverrides: project.formula_overrides || {},
        includeInstallation: resolvedIncInst,
        extraAmount: Number(project.inputs?.['__extra_amount'] ?? project.summary?.extra_amount ?? 0),
      },
    ]
  })

  const [activeSystemIdx, setActiveSystemIdx] = useState<number>(0)

  // Other Extra Amount in Labour & Transportation (strictly scoped to active system)
  const extraAmount = overrides['__extra_amount'] !== undefined
    ? Number(overrides['__extra_amount'])
    : (systems[activeSystemIdx]?.extraAmount !== undefined
      ? Number(systems[activeSystemIdx].extraAmount)
      : (activeSystemIdx === 0
        ? (project.inputs?.['__extra_amount'] !== undefined
          ? Number(project.inputs['__extra_amount'])
          : (project.summary?.extra_amount !== undefined ? Number(project.summary.extra_amount) : 0))
        : 0))

  const setExtraAmount = (val: number) => {
    userEditedCalcRef.current = true
    const cleanVal = isNaN(val) ? 0 : Math.max(0, val)
    setOverrides((prev) => ({ ...prev, __extra_amount: cleanVal }))
    setSystems((prev) =>
      prev.map((s, idx) =>
        idx === activeSystemIdx
          ? {
              ...s,
              extraAmount: cleanVal,
              overrides: { ...(s.overrides || {}), __extra_amount: cleanVal },
            }
          : s
      )
    )
  }



  const handleSwitchSystem = (targetIdx: number) => {

    if (targetIdx === activeSystemIdx || targetIdx < 0 || targetIdx >= systems.length) return

    const currentFull = { ...overrides }

    const updated = systems.map((sys, idx) =>

      idx === activeSystemIdx

        ? {

            ...sys,

            overrides: currentFull,

            formulaOverrides,

            includeInstallation,

            extraAmount,

            summary,

            breakdown: calcBreakdown,

          }

        : sys

    )

    setSystems(updated)

    setActiveSystemIdx(targetIdx)
    setServerQuote(null)

    const target = updated[targetIdx]

    const targetOverrides = { ...(target.overrides || {}) }

    // Ensure single shared project site charges (Transport, Accommodation, Labour per body, Installation) remain synchronized across all systems
    if (currentFull['Total cal!N24'] !== undefined) targetOverrides['Total cal!N24'] = currentFull['Total cal!N24']
    if (currentFull['Total cal!N25'] !== undefined) targetOverrides['Total cal!N25'] = currentFull['Total cal!N25']
    if (currentFull['Total cal!B49'] !== undefined) targetOverrides['Total cal!B49'] = currentFull['Total cal!B49']
    if (currentFull['__include_installation'] !== undefined) targetOverrides['__include_installation'] = currentFull['__include_installation']

    // Unified Profit % and Discount % apply across all systems
    if (profitPct !== undefined) {
      targetOverrides['__profit_pct'] = profitPct
      targetOverrides['Total cal!C26'] = profitPct
    }
    if (discountPct !== undefined) {
      targetOverrides['__discount_pct'] = discountPct
    }

    // Extra Amount is PER SYSTEM: Load target system's own extra amount
    if (target.extraAmount !== undefined) {
      targetOverrides['__extra_amount'] = Number(target.extraAmount)
    } else if (target.overrides?.['__extra_amount'] !== undefined) {
      targetOverrides['__extra_amount'] = Number(target.overrides['__extra_amount'])
    } else {
      targetOverrides['__extra_amount'] = 0
    }

    setOverrides(targetOverrides)

    if (target.formulaOverrides) setFormulaOverrides(target.formulaOverrides)

    onSystemChange?.(targetIdx)

    toast(`Switched to ${target.name} Matrix`)

  }



  const handleAddSystemMatrix = () => {

    const currentFull = { ...overrides }

    const nextIdx = systems.length

    const nextChar = String.fromCharCode(65 + nextIdx)

    // Extra charges apply strictly to the system where added; reset to 0 for newly added systems
    const cleanOverridesForNewSys = { ...currentFull }
    delete cleanOverridesForNewSys['__extra_amount']

    const newSys = {
      id: `${Date.now()}_${nextIdx + 1}`,
      name: `SYSTEM ${nextChar}`,
      quantity: 1,
      unit: 'SET',
      overrides: cleanOverridesForNewSys, // Clones current matrix settings & shared charges as initial starting point
      formulaOverrides: { ...formulaOverrides },
      includeInstallation,
      extraAmount: 0,
      summary: undefined,
      breakdown: null,
    }

    const updated = systems.map((sys, idx) =>
      idx === activeSystemIdx
        ? { ...sys, overrides: currentFull, formulaOverrides, includeInstallation, extraAmount, summary, breakdown: calcBreakdown }
        : sys
    )
    const nextSystems = [...updated, newSys]
    setSystems(nextSystems)
    setActiveSystemIdx(nextIdx)
    setServerQuote(null)
    setOverrides(cleanOverridesForNewSys)
    toast(`Created independent Matrix for SYSTEM ${nextChar}!`)
  }

  const handleAddManualSystemMatrix = () => {
    userEditedCalcRef.current = true
    const currentFull = { ...overrides }
    const nextIdx = systems.length
    const nextChar = String.fromCharCode(65 + nextIdx)
    const cleanOvForNew: Overrides = { ...currentFull, 'Total cal!A3': 0 }
    delete cleanOvForNew['__extra_amount']

    const newSys = {
      id: `${Date.now()}_${nextIdx + 1}`,
      name: `SYSTEM ${nextChar}`,
      quantity: 1,
      unit: 'SET',
      bay: 0,
      manual_goods_mode: true,
      manual_goods_rows: normalizeManualGoodsRows(null),
      overrides: cleanOvForNew,
      formulaOverrides: { ...formulaOverrides },
      includeInstallation: false,
      extraAmount: 0,
      summary: undefined,
      breakdown: null,
    }

    const updated = systems.map((sys, idx) =>
      idx === activeSystemIdx
        ? { ...sys, overrides: currentFull, formulaOverrides, includeInstallation, extraAmount, summary, breakdown: calcBreakdown }
        : sys
    )
    const nextSystems = [...updated, newSys]
    setSystems(nextSystems)
    setActiveSystemIdx(nextIdx)
    setServerQuote(null)
    setOverrides(cleanOvForNew)
    setBayInput('0')
    toast(`Added Custom Line-Item System SYSTEM ${nextChar} (Bay = 0)!`)
  }

  const updateActiveSystemManualRows = (updater: (rows: any[]) => any[]) => {
    userEditedCalcRef.current = true
    setOverrides((prev) => ({ ...prev, 'Total cal!A3': 0 }))
    setBayInput('0')
    setSystems((prev) =>
      prev.map((s, idx) => {
        if (idx !== activeSystemIdx) return s
        const curRows = getSystemManualGoodsRows(s, project.summary, idx)
        const nextRows = updater(curRows)
        return {
          ...s,
          bay: 0,
          manual_goods_mode: true,
          manual_goods_rows: nextRows,
          overrides: { ...(s.overrides || {}), 'Total cal!A3': 0 },
        }
      }),
    )
  }

  const handleDuplicateSystemMatrix = (idxToDup: number) => {
    const currentFull = { ...overrides }
    const source = systems[idxToDup]
    const nextChar = String.fromCharCode(65 + systems.length)

    const cleanOverridesForDup = idxToDup === activeSystemIdx ? { ...currentFull } : { ...(source.overrides || {}) }
    delete cleanOverridesForDup['__extra_amount']

    const cloned: any = {
      ...source,
      id: `${Date.now()}_${systems.length + 1}`,
      name: `SYSTEM ${nextChar}`,
      overrides: cleanOverridesForDup,
      extraAmount: 0,
    }
    delete cloned.track_count

    const updated = systems.map((sys, idx) =>

      idx === activeSystemIdx

        ? { ...sys, overrides: currentFull, formulaOverrides, includeInstallation, extraAmount, summary, breakdown: calcBreakdown }

        : sys

    )

    setSystems([...updated, cloned])

    setActiveSystemIdx(systems.length)

    setServerQuote(null)

    setOverrides(cleanOverridesForDup)

    toast(`Duplicated into ${cloned.name} Matrix!`)

  }



  const handleRemoveSystemMatrix = async (idxToRemove: number) => {
    if (systems.length <= 1) return
    const targetSystem = systems[idxToRemove]
    const targetName = targetSystem?.name || `System ${idxToRemove + 1}`
    const ok = await confirm({
      title: `Delete ${targetName}?`,
      body: `Are you sure you want to delete ${targetName}? All inputs, matrices, and settings for this system will be permanently removed.`,
      confirmLabel: 'Delete System',
      danger: true,
    })
    if (!ok) return

    const removedName = systems[idxToRemove].name
    const updated = systems.filter((_, idx) => idx !== idxToRemove)
    setSystems(updated)
    const nextIdx = Math.min(activeSystemIdx, updated.length - 1)
    setActiveSystemIdx(nextIdx)
    setOverrides(updated[nextIdx].overrides || {})
    toast(`Removed ${removedName}`)
  }



  const handleUpdateSystemMeta = (idx: number, patch: Record<string, any>) => {
    userEditedCalcRef.current = true
    setSystems((prev) =>

      prev.map((s, i) => (i === idx ? { ...s, ...patch } : s))

    )

  }



  const handleQuotationModeChange = (mode: 'set_wise' | 'unit_wise') => {
    userEditedCalcRef.current = true
    setQuotationMode(mode)
    const updatedSummary = {
      ...project.summary,
      quotation_mode: mode,
      systems,
    }
    onProjectUpdated({
      ...project,
      summary: updatedSummary,
    })
    toast(mode === 'unit_wise' ? 'Switched to Individual Unit-Wise Mode' : 'Switched to System / Set-Wise Mode')
  }

  const discountRequest = project.summary?.discount_request as {
    requested_pct: number
    requested_by: string
    requested_at: string
    status: 'pending' | 'approved' | 'rejected'
    decided_by?: string
    decided_at?: string
  } | undefined

  const [isSendingDiscountRequest, setIsSendingDiscountRequest] = useState(false)
  const [sharedReqPctInput, setSharedReqPctInput] = useState('')



  const setProfitPct = (pct: number) => {
    userEditedCalcRef.current = true
    const cleanPct = isNaN(pct) ? 0 : pct
    setOverrides((prev) => ({ ...prev, __profit_pct: cleanPct, 'Total cal!C26': cleanPct }))
    setSystems((prev) =>
      prev.map((s) => ({
        ...s,
        profitPct: cleanPct,
        overrides: { ...(s.overrides || {}), __profit_pct: cleanPct, 'Total cal!C26': cleanPct },
      }))
    )
  }

  const setDiscountPct = (pct: number) => {
    userEditedCalcRef.current = true
    const cleanPct = isNaN(pct) ? 0 : Math.max(0, pct)
    setOverrides((prev) => ({ ...prev, __discount_pct: cleanPct }))
    setSystems((prev) =>
      prev.map((s) => ({
        ...s,
        discountPct: cleanPct,
        overrides: { ...(s.overrides || {}), __discount_pct: cleanPct },
      }))
    )
  }



  const handleSendDiscountRequest = async (pct: number) => {
    const cleanPct = Math.round(Number(pct) * 100) / 100
    if (!(cleanPct > MAX_STAFF_DISCOUNT_PCT) || cleanPct >= 100) {
      toast('Enter a discount between 10.01% and 99.99% to request approval.', 'err')
      return
    }
    setIsSendingDiscountRequest(true)
    const newRequest = {
      requested_pct: cleanPct,
      requested_by: session.username,
      requested_at: new Date().toISOString(),
      status: 'pending' as const,
    }
    const savedBaseSummary = project.summary || {}
    const payloadSummary = {
      ...savedBaseSummary,
      discount_request: newRequest,
      _discount_request_only: true,
    }
    const cleanClientSummary = {
      ...savedBaseSummary,
      discount_request: newRequest,
    }
    try {
      await api.projectUpdate(
        session.token,
        project.id,
        project.name,
        project.status,
        project.inputs || {},
        project.formula_overrides || {},
        project.total ?? savedBaseSummary.sales ?? 0,
        payloadSummary,
        `Staff @${session.username} submitted discount authorization request for ${cleanPct}%`,
      )
      setSharedReqPctInput('')
      onProjectUpdated({ ...project, summary: cleanClientSummary })
      toast(`Discount approval request for ${cleanPct}% sent to Owner and Administrators!`)
    } catch (e) {
      toast((e as Error).message, 'err')
    } finally {
      setIsSendingDiscountRequest(false)
    }
  }

  const decideDiscountRequest = async (decision: 'approved' | 'rejected') => {
    if (!discountRequest) return
    const isApprove = decision === 'approved'
    const targetPct = isApprove ? Number(discountRequest.requested_pct) : Math.min(10, discountPct)
    const updatedRequest = {
      ...discountRequest,
      status: decision,
      decided_by: session.username,
      decided_at: new Date().toISOString(),
    }

    const nextOverrides = { ...overrides, __discount_pct: targetPct }
    const cleanedNext = cleanOverrides(wb, nextOverrides)
    const liveSys = getEffectiveSystems(nextOverrides, formulaOverrides).map((s) => ({
      ...s,
      discountPct: targetPct,
      overrides: { ...(s.overrides || {}), __discount_pct: targetPct },
    }))
    const sysPayload = liveSys.map((sys, idx) => ({
      name: sys.name || `SYSTEM ${String.fromCharCode(65 + idx)}`,
      quantity: sys.quantity || 1,
      unit: sys.unit || 'SET',
      includeInstallation: sys.includeInstallation ?? includeInstallation,
      extraAmount: sys.extraAmount ?? (idx === activeSystemIdx ? extraAmount : 0),
      overrides: idx === activeSystemIdx ? cleanedNext : (sys.overrides || {}),
      formulaOverrides: idx === activeSystemIdx ? formulaOverrides : (sys.formulaOverrides || {}),
      c2c_overrides: sys.c2c_overrides || {},
      c2c_formula_overrides: sys.c2c_formula_overrides || {},
    }))

    setOverrides(nextOverrides)
    setDiscountInput(String(targetPct))
    setSystems(liveSys)

    let serverSummary: any = null
    let finalSystems = liveSys
    let finalSales = effectiveProjectSales
    let freshServerRes: any = null

    try {
      const tplDefs = project.template_snapshot?.definition ? extractTemplateDefaults(project.template_snapshot) : {}
      const tplForms = project.template_snapshot?.definition ? extractTemplateFormulaOverrides(project.template_snapshot) : {}
      const serverRes = await api.serverCalculate(session.token, {
        org_id: org.id,
        project_id: project.id,
        client_id: project.summary?.client_id || project.summary?.client_info?.client_id || undefined,
        inputs: cleanedNext,
        active_system_idx: activeSystemIdx,
        profit_pct: profitPct,
        discount_pct: targetPct,
        include_installation: includeInstallation,
        extra_amount: extraAmount,
        systems: sysPayload.length > 0 ? sysPayload : undefined,
        special_discount: specialDiscount,
        formula_overrides: { ...tplForms, ...formulaOverrides },
        template_defaults: tplDefs,
      }, org.id)
      if (serverRes?.summary) {
        freshServerRes = serverRes
        const gstFactor = specialDiscount ? 1 : 1.18
        serverSummary = {
          ...serverRes.summary,
          profitPct,
          discountPct: targetPct,
        }
        finalSystems = Array.isArray(serverRes.systems) && serverRes.systems.length > 0
          ? serverRes.systems.map((ss: any, idx: number) => ({
              ...(liveSys[idx] || {}),
              ...ss,
              discountPct: targetPct,
              overrides: { ...((liveSys[idx]?.overrides || ss.overrides) || {}), __discount_pct: targetPct },
            }))
          : liveSys
        finalSales = serverRes.computed_total !== undefined
          ? Math.round(Number(serverRes.computed_total) * gstFactor)
          : Math.round((serverRes.summary.beforeGst || 0) * gstFactor)
      }
    } catch {
      // Fallback cleanly to synchronous workbook math if server calculate fails
    }

    if (!serverSummary) {
      const activeSum = summarize(wb, profitPct, targetPct, includeInstallation, extraAmount, specialDiscount)
      serverSummary = activeSum
      const prevMult = Math.max(0.01, 1 - discountPct / 100)
      finalSales = liveSys.length > 1 && effectiveProjectSales > 0
        ? Math.round((effectiveProjectSales / prevMult) * (1 - targetPct / 100))
        : activeSum.sales
    }

    const updatedSummary = {
      ...project.summary,
      ...serverSummary,
      discount_request: updatedRequest,
      systems: finalSystems,
      quotation_sets: compiledSets,
      profit_pct: profitPct,
      discount_pct: targetPct,
      discountPct: targetPct,
      sales: finalSales,
    }
    const noteText = isApprove
      ? `Owner/Admin approved ${targetPct}% discount requested by @${discountRequest.requested_by}`
      : `Owner/Admin declined ${discountRequest.requested_pct}% discount request by @${discountRequest.requested_by}`

    try {
      await api.projectUpdate(
        session.token,
        project.id,
        name,
        status,
        cleanedNext,
        formulaOverrides,
        finalSales,
        updatedSummary,
        noteText,
      )
      if (freshServerRes) setServerQuote(freshServerRes)
      setSystems(finalSystems)
      onProjectUpdated({
        ...project,
        inputs: cleanedNext,
        summary: updatedSummary,
        total: finalSales,
      })
      toast(
        isApprove
          ? `Approved ${targetPct}% discount for @${discountRequest.requested_by}`
          : `Declined ${discountRequest.requested_pct}% discount request`,
      )
    } catch (e) {
      toast((e as Error).message, 'err')
    }
  }

  const handleApproveDiscountRequest = () => decideDiscountRequest('approved')
  const handleRejectDiscountRequest = () => decideDiscountRequest('rejected')



  const setIncludeInstallation = (inc: boolean) => {
    userEditedCalcRef.current = true
    setOverrides((prev) => ({ ...prev, __include_installation: inc ? 1 : 0 }))

    setSystems((prev) =>

      prev.map((s) => ({

        ...s,

        includeInstallation: inc,

        overrides: { ...(s.overrides || {}), __include_installation: inc ? 1 : 0 },

      }))

    )

  }



  const openRecalcModal = async () => {

    setShowRecalcModal(true)

    try {

      const list = await api.templateList(session.token, org.id)

      const published = (Array.isArray(list) ? list : []).filter((t) => t.status === 'published')

      setRecalcTemplates(published)

      const defaultTpl = published.find((t) => t.is_default) || published[0]

      if (defaultTpl) setTargetTemplateId(defaultTpl.id)

    } catch {

      setRecalcTemplates([])

    }

  }



  // Synchronize template defaults & formula overrides to wb/c2cWb whenever project changes

  useEffect(() => {

    let active = true

    const applyTemplate = async () => {

      let defs: Record<string, number | null> = {}

      let tplFormulas: Record<string, string> = {}
      let c2cDefs: Record<string, number | null> = {}
      let c2cTplFormulas: Record<string, string> = {}

      if (project.template_snapshot?.definition) {

        defs = extractTemplateDefaults(project.template_snapshot.definition)

        tplFormulas = extractTemplateFormulaOverrides(project.template_snapshot.definition)
        c2cDefs = extractC2CTemplateDefaults(project.template_snapshot.definition)
        c2cTplFormulas = extractC2CTemplateFormulaOverrides(project.template_snapshot.definition)

      } else if (isAdminOrOwner) {

        try {

          const list = await api.templateList(session.token, org.id)

          const matching = list.find((t) => t.id === project.template_id || t.version_num === project.template_version)

          if (matching?.definition) {

            defs = extractTemplateDefaults(matching.definition)

            tplFormulas = extractTemplateFormulaOverrides(matching.definition)
            c2cDefs = extractC2CTemplateDefaults(matching.definition)
            c2cTplFormulas = extractC2CTemplateFormulaOverrides(matching.definition)

          }

        } catch {

          // ignore

        }

      }

      if (active) {

        const mergedFormulas = { ...tplFormulas, ...(project.formula_overrides || {}) }

        wb.setTemplateDefaults(defs)

        wb.setFormulaOverrides(mergedFormulas)

        c2cWb?.setTemplateDefaults(filterCutToCutTemplateDefaults(defs, c2cDefs))

        c2cWb?.setFormulaOverrides({ ...mergedFormulas, ...c2cTplFormulas, ...(project.summary?.c2c_formula_overrides || {}) })

        setWbVersion((v) => v + 1)

      }

    }

    applyTemplate()

    return () => {

      active = false

    }

  }, [project.id, project.template_id, project.template_version, project.template_snapshot, org.id, session.token, wb, c2cWb])



  const [wbVersion, setWbVersion] = useState(0)

  // Always preserve template-level formula overrides & defaults across template switches and recalculations
  const templateDefaultsMap = useMemo<Record<string, number | null>>(() => {
    const fromSnap = project.template_snapshot?.definition
      ? extractTemplateDefaults(project.template_snapshot.definition)
      : {}
    return Object.keys(fromSnap).length > 0 ? fromSnap : wb.getTemplateDefaults()
  }, [project.template_snapshot, wb, wbVersion])

  const templateFormulaOverrides = useMemo<Record<string, string>>(() => {
    return project.template_snapshot?.definition
      ? extractTemplateFormulaOverrides(project.template_snapshot.definition)
      : {}
  }, [project.template_snapshot])

  const c2cTemplateDefaultsMap = useMemo<Record<string, number | null>>(() => {
    return project.template_snapshot?.definition
      ? extractC2CTemplateDefaults(project.template_snapshot.definition)
      : {}
  }, [project.template_snapshot])

  const c2cTemplateFormulaOverrides = useMemo<Record<string, string>>(() => {
    return project.template_snapshot?.definition
      ? extractC2CTemplateFormulaOverrides(project.template_snapshot.definition)
      : {}
  }, [project.template_snapshot])

  useEffect(() => {
    if (!isAdminOrOwner) return
    if (wb && wb.sheets.size > 1) return
    let active = true
    api.getFullWorksheets(session.token, org.id)
      .then((res) => {
        if (!active) return
        if (res.actual_workbook?.sheets) {
          wb.loadSheets(res.actual_workbook.sheets, res.named_constants)
          if (c2cWb && res.c2c_workbook?.sheets) {
            c2cWb.loadSheets(res.c2c_workbook.sheets, res.named_constants)
          }
          setWbVersion((v) => v + 1)
        }
      })
      .catch(() => {})
    return () => {
      active = false
    }
  }, [session.token, org.id, wb, c2cWb, isAdminOrOwner])

  // Recalculate summary live whenever inputs, profit %, discount %, or installation toggle change

  const actualSummary: Summary = useMemo(() => {
    wb.setFormulaOverrides({ ...templateFormulaOverrides, ...formulaOverrides })
    wb.setOverrides(overrides)
    return summarize(wb, profitPct, discountPct, includeInstallation, extraAmount, specialDiscount)
  }, [overrides, formulaOverrides, templateFormulaOverrides, profitPct, discountPct, includeInstallation, extraAmount, specialDiscount, wb, wbVersion])

  const activeSysQty = Math.max(0, Number(systems[activeSystemIdx]?.quantity) || 0)

  // Total Combined Bodies across ALL systems & sets (treats whole project as one job for transportation & accommodation)
  // Single authoritative calculation engine
  const { totalCombinedBodies, systemBreakdowns } = useMemo(() => {
    return calculateProjectCombinedBodies(systems, activeSystemIdx, overrides, wb, actualSummary?.bodies)
  }, [systems, activeSystemIdx, overrides, wb, actualSummary?.bodies])

  // Recalculate Cut-to-Cut summary live whenever inputs change
  const liveC2cSummary: Summary | null = useMemo(() => {
    if (!isAdminOrOwner) return null
    const targetWb = c2cWb || wb
    const activeSysC2C = systems[activeSystemIdx]?.c2c_overrides || {}
    const activeSysC2CFormulas = systems[activeSystemIdx]?.c2c_formula_overrides || {}
    const c2cCustom = { ...(project.summary?.c2c_overrides || {}), ...activeSysC2C }
    const c2cCustomFormulas = { ...(project.summary?.c2c_formula_overrides || {}), ...activeSysC2CFormulas }
    const c2cOv = { ...filterCutToCutOverrides(overrides, c2cTemplateDefaultsMap), ...c2cCustom }
    const labourPerBody = overrides['Total cal!B49'] !== undefined ? Number(overrides['Total cal!B49']) : (wb.num('Total cal', 'B49') || 300)
    c2cOv['Total cal!B49'] = labourPerBody

    const projectTrans = overrides['Total cal!N24'] !== undefined ? Number(overrides['Total cal!N24']) : (wb.num('Total cal', 'N24') || 0)
    const projectAccom = overrides['Total cal!N25'] !== undefined ? Number(overrides['Total cal!N25']) : (wb.num('Total cal', 'N25') || 0)
    const activeBreakdown = systemBreakdowns[activeSystemIdx] || calculateSystemBodies(systems[activeSystemIdx], overrides, wb, true, actualSummary?.bodies)
    const { allocatedTransport: c2cTrans, allocatedAccommodation: c2cAccom } = calculateAllocatedLogistics(
      projectTrans,
      projectAccom,
      activeBreakdown.singleSetBodies,
      totalCombinedBodies,
      true,
    )
    c2cOv['Total cal!N24'] = c2cTrans
    c2cOv['Total cal!N25'] = c2cAccom

    if (overrides['Total cal!N23'] !== undefined) c2cOv['Total cal!N23'] = overrides['Total cal!N23']
    c2cOv['__extra_amount'] = extraAmount
    c2cOv['__include_installation'] = includeInstallation ? 1 : 0
    targetWb.setFormulaOverrides({ ...templateFormulaOverrides, ...formulaOverrides, ...c2cTemplateFormulaOverrides, ...c2cCustomFormulas })
    targetWb.setOverrides(c2cOv)
    const res = summarize(targetWb, profitPct, discountPct, includeInstallation, extraAmount, specialDiscount)
    if (targetWb === wb) {
      wb.setOverrides(overrides)
    }
    return res
  }, [isAdminOrOwner, overrides, formulaOverrides, templateFormulaOverrides, c2cTemplateDefaultsMap, c2cTemplateFormulaOverrides, profitPct, discountPct, includeInstallation, extraAmount, specialDiscount, wb, c2cWb, wbVersion, project.summary?.c2c_overrides, project.summary?.c2c_formula_overrides, activeSysQty, totalCombinedBodies, systemBreakdowns, actualSummary?.bodies, systems, activeSystemIdx])

  const [serverCalculating, setServerCalculating] = useState(false)

  const handleOpenOfficialQuotation = () => {
    if (serverCalculating) {
      toast('Calculating latest rates from server. Please wait a moment before opening PDF…', 'err')
      return
    }
    if (!calcIntegrity.valid) {
      toast(`Calculation check failed: ${calcIntegrity.summaryText}`, 'err')
      return
    }
    if (isStaffDiscountBlocked(isAdminOrOwner, discountPct, discountRequest)) {
      toast(`Discount (${discountPct}%) exceeds 10% and is not approved by Owner/Admin. Send a discount request or lower discount to ≤10%.`, 'err')
      return
    }
    setShowOfficialQuotation(true)
  }
  const [serverSynced, setServerSynced] = useState(false)
  const [serverQuote, setServerQuote] = useState<any>(() => {
    const sys0Summary = project.summary?.systems?.[0]?.summary
    const initSummary = (Array.isArray(project.summary?.systems) && project.summary.systems.length > 1 && sys0Summary?.models)
      ? sys0Summary
      : project.summary
    if (initSummary && initSummary.sales && Array.isArray(initSummary.models)) {
      const hasAllSysSummaries = Array.isArray(project.summary?.systems) &&
        project.summary.systems.length > 0 &&
        project.summary.systems.every((s: any) => s?.summary?.models)
      const initBeforeGst = resolveQuotationAmounts(project).beforeGst
      return {
        active_system_idx: 0,
        summary: initSummary,
        ...(hasAllSysSummaries ? { systems: project.summary.systems } : {}),
        computed_total: initBeforeGst,
        c2c_summary: project.summary?.c2cSummary,
        total_combined_bodies: project.summary?.total_combined_bodies,
      }
    }
    return null
  })

  const hasFullLocalWorkbook = isAdminOrOwner && wb.sheets.size > 1
  const calcRequestKey = useMemo(
    () =>
      buildCalcRequestKey({
        activeSystemIdx,
        overrides,
        systems,
        profitPct,
        discountPct,
        includeInstallation,
        extraAmount,
        specialDiscount,
        formulaOverrides,
        c2cOverrides: systems[activeSystemIdx]?.c2c_overrides || project.summary?.c2c_overrides,
        c2cFormulaOverrides: systems[activeSystemIdx]?.c2c_formula_overrides || project.summary?.c2c_formula_overrides,
      }),
    [
      activeSystemIdx,
      overrides,
      systems,
      profitPct,
      discountPct,
      includeInstallation,
      extraAmount,
      specialDiscount,
      formulaOverrides,
      project.summary?.c2c_overrides,
      project.summary?.c2c_formula_overrides,
    ],
  )
  const isServerQuoteCurrent = Boolean(serverQuote && serverQuote.requestKey && serverQuote.requestKey === calcRequestKey)



  const isActiveSysManual = useMemo(
    () => isSystemManualMode(systems[activeSystemIdx], overrides, project.summary, activeSystemIdx, activeWb, true),
    [systems, activeSystemIdx, overrides, project.summary, activeWb],
  )

  const activeSysManualRows = useMemo(
    () => getSystemManualGoodsRows(systems[activeSystemIdx], project.summary, activeSystemIdx),
    [systems, activeSystemIdx, project.summary],
  )

  const areAllSystemsManual = useMemo(() => {
    const liveList = systems.map((s, i) => (i === activeSystemIdx ? { ...s, overrides } : s))
    return liveList.length > 0 && liveList.every((s, i) => isSystemManualMode(s, s.overrides, project.summary, i, activeWb, i === activeSystemIdx))
  }, [systems, activeSystemIdx, overrides, project.summary, activeWb])

  // Authoritative totals from server calculate function, with profit margin applied on Direct Cost Base
  const summary: Summary = useMemo(() => {
    if (isActiveSysManual) {
      const { rawPerSet, perSetAfterDisc } = computeManualRowsTotals(activeSysManualRows, discountPct, activeSysQty)
      const gstVal = (isAdminOrOwner && specialDiscount) ? 0 : perSetAfterDisc * 0.18
      return {
        ...(actualSummary || {}),
        models: [],
        bodies: 0,
        subtotal: rawPerSet,
        installation: 0,
        rawInstallation: 0,
        transport: 0,
        accommodation: 0,
        extraAmount: 0,
        costBase: perSetAfterDisc,
        profitPct: profitPct || 0,
        profitAmount: 0,
        subtotalWithProfit: rawPerSet,
        discountPct: discountPct || 0,
        discountAmount: Math.max(0, rawPerSet - perSetAfterDisc),
        beforeGst: perSetAfterDisc,
        gst: gstVal,
        sales: Math.round(perSetAfterDisc + gstVal),
        totalWeight: 0,
        weightWithMachine: 0,
        labourSubtotal: 0,
        powderTotal: 0,
      } as Summary
    }
    const isServerQuoteValidForActive = serverQuote && (serverQuote.active_system_idx === undefined || serverQuote.active_system_idx === activeSystemIdx)
    const canUseServerSummary = Boolean(isServerQuoteValidForActive && serverQuote?.summary?.models && (!hasFullLocalWorkbook || isServerQuoteCurrent))
    const savedActiveSysSummary = systems[activeSystemIdx]?.summary
    const hasVerifiedSavedSummary = Boolean(
      !userEditedCalcRef.current &&
      ((savedActiveSysSummary?.models && savedActiveSysSummary?.sales !== undefined) ||
        (activeSystemIdx === 0 && project.summary?.calculated_on_server && project.summary?.models)),
    )
    const raw: Summary = canUseServerSummary
      ? serverQuote.summary
      : !hasFullLocalWorkbook && hasVerifiedSavedSummary
      ? (savedActiveSysSummary?.models ? savedActiveSysSummary : project.summary)
      : (actualSummary || (project.summary ?? null))
    if (!raw) return raw

    const projectTrans = (overrides['Total cal!N24'] !== undefined ? Number(overrides['Total cal!N24']) : (wb.num('Total cal', 'N24') || 0))
    const projectAcc = (overrides['Total cal!N25'] !== undefined ? Number(overrides['Total cal!N25']) : (wb.num('Total cal', 'N25') || 0))
    const activeSysInfo = systemBreakdowns[activeSystemIdx] || calculateSystemBodies(systems[activeSystemIdx], overrides, wb, true, actualSummary?.bodies)
    const sysBodies = (raw.bodies && raw.bodies > 0) ? raw.bodies : activeSysInfo.singleSetBodies

    // Proportional shared transport and accommodation per set across total combined bodies
    const isMultiSystemOrSets = activeSysQty > 1 || systems.length > 1
    const { allocatedTransport: sysTrans, allocatedAccommodation: sysAcc } = calculateAllocatedLogistics(
      projectTrans,
      projectAcc,
      sysBodies,
      totalCombinedBodies,
      isMultiSystemOrSets,
    )

    const effectiveDiscountPct = discountPct !== undefined && !isNaN(discountPct) ? discountPct : (raw.discountPct || 0)

    // For staff (!isAdminOrOwner), costBase and profitPct are intentionally stripped on server/DB summaries.
    // Never recompute sales from local masked clientWorkbook or default 25% profit when server-verified sales already exist.
    const isStrippedServerSummary = !isAdminOrOwner && (raw as any).costBase === undefined && raw.sales !== undefined
    if (isStrippedServerSummary) {
      const effBeforeGst = Number(raw.beforeGst ?? 0)
      const effGst = Number(raw.gst ?? (effBeforeGst * 0.18))
      const effSales = Math.round(Number(raw.sales ?? (effBeforeGst + effGst)))
      return {
        ...raw,
        transport: raw.transport ?? sysTrans,
        accommodation: raw.accommodation ?? sysAcc,
        discountPct: raw.discountPct ?? effectiveDiscountPct,
        discountAmount: raw.discountAmount ?? 0,
        beforeGst: effBeforeGst,
        gst: effGst,
        sales: effSales,
      }
    }

    // Re-apply profit margin on Direct Cost Base (costBase = Ex-Works + Transport + Accommodation + Installation + Extra)
    const currentSysExtra = extraAmount !== undefined && !isNaN(extraAmount) ? extraAmount : Number(raw.extraAmount ?? (raw as any).extra_amount ?? 0)
    const effectiveInstallation = includeInstallation ? (raw.installation || 0) : 0
    const effectiveCostBase = (raw.subtotal || 0) + effectiveInstallation + sysTrans + sysAcc + currentSysExtra * (raw.models?.reduce((a: number, m: any) => a + m.qty, 0) || 1)
    const effectiveProfitPct = profitPct !== undefined && !isNaN(profitPct) ? profitPct : (raw.profitPct || 25)

    const profitAmount = effectiveCostBase * (effectiveProfitPct / 100)
    const subtotalWithProfit = effectiveCostBase + profitAmount
    const discountAmount = subtotalWithProfit * (effectiveDiscountPct / 100)
    const beforeGst = subtotalWithProfit - discountAmount
    const gst = (isAdminOrOwner && specialDiscount) ? 0 : beforeGst * 0.18
    const sales = Math.round(beforeGst + gst)

    return {
      ...raw,
      transport: sysTrans,
      accommodation: sysAcc,
      costBase: effectiveCostBase,
      profitPct: effectiveProfitPct,
      profitAmount,
      subtotalWithProfit,
      discountPct: effectiveDiscountPct,
      discountAmount,
      beforeGst,
      gst,
      sales,
    }
  }, [isActiveSysManual, activeSysManualRows, serverQuote, isServerQuoteCurrent, hasFullLocalWorkbook, serverCalculating, actualSummary, project.summary, profitPct, discountPct, includeInstallation, extraAmount, specialDiscount, isAdminOrOwner, activeSystemIdx, totalCombinedBodies, activeSysQty, systems.length, overrides])

  const c2cSummary: Summary | null = useMemo(() => {
    if (!isAdminOrOwner) return null
    const raw: Summary | null = serverQuote?.c2c_summary || liveC2cSummary || (project.summary?.c2cSummary ?? null)
    if (!raw) return null

    // Ensure C2C direct costBase strictly includes: Ex-Works + Transport + Accommodation + Installation + Extra Amount
    const projectTrans = (overrides['Total cal!N24'] !== undefined ? Number(overrides['Total cal!N24']) : (wb.num('Total cal', 'N24') || 0))
    const projectAcc = (overrides['Total cal!N25'] !== undefined ? Number(overrides['Total cal!N25']) : (wb.num('Total cal', 'N25') || 0))
    const labourPerBody = (overrides['Total cal!B49'] !== undefined ? Number(overrides['Total cal!B49']) : (wb.num('Total cal', 'B49') || 300))
    const activeSysInfo = systemBreakdowns[activeSystemIdx] || calculateSystemBodies(systems[activeSystemIdx], overrides, wb, true, actualSummary?.bodies)
    const sysBodies = activeSysInfo.singleSetBodies
    const { allocatedTransport: c2cTrans, allocatedAccommodation: c2cAccom } = calculateAllocatedLogistics(
      projectTrans,
      projectAcc,
      sysBodies,
      totalCombinedBodies,
      true,
    )
    const trans = (raw.transport !== undefined && raw.transport > 0) ? raw.transport : c2cTrans
    const acc = (raw.accommodation !== undefined && raw.accommodation > 0) ? raw.accommodation : c2cAccom
    const systemBodies = raw.bodies || (raw.models?.reduce((acc: number, m: any) => acc + (m.bodies || 0), 0)) || sysBodies
    const inst = includeInstallation ? (systemBodies * labourPerBody) : 0
    const extraTot = (raw.extraAmount ?? extraAmount ?? 0) * (raw.models?.reduce((a: number, m: any) => a + m.qty, 0) || 1)
    const effC2cCostBase = raw.subtotal + inst + trans + acc + extraTot

    return {
      ...raw,
      transport: trans,
      accommodation: acc,
      installation: inst,
      extraAmount: raw.extraAmount ?? extraAmount ?? 0,
      costBase: effC2cCostBase,
    }
  }, [isAdminOrOwner, serverQuote, serverCalculating, liveC2cSummary, project.summary?.c2cSummary, overrides, includeInstallation, extraAmount, wb])



  // Live Unit-Wise Breakdown: Unit Rate = Base Unit Rate + All Transportation Rate + Extra Amount; Total Amount = Unit Rate * Qty
  // Logistics inside summary (transport, accommodation, installation) are already proportionally scaled for this system's set of bodies
  const calcBreakdown = useMemo(() => {
    return computeUnitWiseBreakdown(
      summary,
      activeWb,
      includeInstallation,
      profitPct,
      discountPct,
      summary?.bodies || undefined,
      extraAmount,
    )
  }, [summary, wb, includeInstallation, profitPct, discountPct, extraAmount, wbVersion])



  const getEffectiveSystems = (liveOverrides: Overrides, liveFO: Record<string, string>) => {
    return systems.map((sys, idx) =>
      idx === activeSystemIdx
        ? {
            ...sys,
            overrides: { ...liveOverrides },
            formulaOverrides: { ...liveFO },
            c2c_overrides: sys.c2c_overrides || (idx === 0 ? project.summary?.c2c_overrides : undefined),
            c2c_formula_overrides: sys.c2c_formula_overrides || (idx === 0 ? project.summary?.c2c_formula_overrides : undefined),
            includeInstallation,
            extraAmount,
          }
        : sys
    )
  }

  // Sync calculation with Server Edge Function — debounced (skipped on initial mount when saved server calculation is already valid)
  useEffect(() => {
    const savedActiveSysSummary = systems[activeSystemIdx]?.summary
    const hasVerifiedInitialSummary = Boolean(
      !userEditedCalcRef.current &&
      !workspaceUnsaved &&
      !serverQuote &&
      ((savedActiveSysSummary?.models && savedActiveSysSummary?.sales !== undefined) ||
        (activeSystemIdx === 0 && project.summary?.calculated_on_server && project.summary?.models)),
    )
    if (hasVerifiedInitialSummary) {
      setServerSynced(true)
      setServerCalculating(false)
      return
    }
    let active = true
    const abortController = new AbortController()
    // Responsive debounce: fast timer with AbortController
    const timer = setTimeout(async () => {
      try {
        const effectiveSystems = getEffectiveSystems(overrides, formulaOverrides)
        const calcIndices: number[] = []
        let manualBeforeGstSum = 0
        effectiveSystems.forEach((sys, idx) => {
          const isMan = isSystemManualMode(sys, sys.overrides, project.summary, idx, wb, idx === activeSystemIdx)
          if (isMan) {
            const manRows = getSystemManualGoodsRows(sys, project.summary, idx)
            const q = Math.max(1, Number(sys.quantity) || 1)
            const { totalAfterDisc } = computeManualRowsTotals(manRows, discountPct, q)
            manualBeforeGstSum += totalAfterDisc
          } else {
            calcIndices.push(idx)
          }
        })

        // If all systems are manual item entries, no compactor sheet server calculation is needed
        if (calcIndices.length === 0) {
          if (active) {
            setServerQuote(null)
            setServerSynced(true)
            setServerCalculating(false)
          }
          return
        }

        if (active) setServerCalculating(true)
        const calcOnlySystems = calcIndices.map((idx) => effectiveSystems[idx])
        const staffSafeSystems = isAdminOrOwner
          ? calcOnlySystems
          : calcOnlySystems.map(({ formulaOverrides: _fo, c2c_overrides: _c2c, c2c_formula_overrides: _c2cfo, ...rest }) => rest)
        const mappedActiveIdx = Math.max(0, calcIndices.indexOf(activeSystemIdx))
        const calcActiveSys = calcOnlySystems[mappedActiveIdx]
        const calcActiveInputs = calcActiveSys?.overrides || overrides
        const activeSysC2C = calcActiveSys?.c2c_overrides || {}
        const activeSysC2CFormulas = calcActiveSys?.c2c_formula_overrides || {}
        const mergedC2COv = { ...(project.summary?.c2c_overrides || {}), ...activeSysC2C }
        const mergedC2CFO = { ...(project.summary?.c2c_formula_overrides || {}), ...activeSysC2CFormulas }

        const reqKeyAtStart = calcRequestKey
        const result = await api.calculateServer(session.token, {
          org_id: org.id,
          project_id: project.id,
          client_id: project.summary?.client_id || project.summary?.client_info?.client_id || undefined,
          inputs: calcActiveInputs,
          systems: staffSafeSystems,
          active_system_idx: mappedActiveIdx,
          include_installation: includeInstallation,
          extra_amount: extraAmount,
          profit_pct: profitPct,
          discount_pct: discountPct,
          ...(isAdminOrOwner
            ? {
                special_discount: specialDiscount,
                template_defaults: templateDefaultsMap,
                formula_overrides: { ...templateFormulaOverrides, ...formulaOverrides },
                c2c_overrides: Object.keys(mergedC2COv).length > 0 ? mergedC2COv : undefined,
                c2c_formula_overrides: Object.keys(mergedC2CFO).length > 0 ? mergedC2CFO : undefined,
              }
            : {}),
        }, abortController.signal)

        if (active && (result?.summary || result)) {
          const rawSum = result.summary || result
          const useServerNumbersDirectly = !isAdminOrOwner && rawSum.costBase === undefined && rawSum.sales !== undefined
          const effCostBase = rawSum.costBase ?? (rawSum.subtotal + (rawSum.installation || 0) + (rawSum.transport || 0) + (rawSum.accommodation || 0) + (rawSum.extraAmount || 0) * (rawSum.models?.reduce((a: number, m: any) => a + m.qty, 0) || 1))
          const effProfitPct = profitPct !== undefined && !isNaN(profitPct) ? profitPct : (rawSum.profitPct || 25)
          const effDiscountPct = useServerNumbersDirectly
            ? (rawSum.discountPct ?? 0)
            : (discountPct !== undefined && !isNaN(discountPct) ? discountPct : (rawSum.discountPct || 0))
          const pAmount = effCostBase * (effProfitPct / 100)
          const subWithP = effCostBase + pAmount
          const dAmount = useServerNumbersDirectly ? (rawSum.discountAmount ?? 0) : subWithP * (effDiscountPct / 100)
          const bGst = useServerNumbersDirectly ? (rawSum.beforeGst ?? 0) : (subWithP - dAmount)
          const g = useServerNumbersDirectly ? (rawSum.gst ?? (specialDiscount ? 0 : bGst * 0.18)) : (specialDiscount ? 0 : bGst * 0.18)
          const s = useServerNumbersDirectly ? Math.round(rawSum.sales) : Math.round(bGst + g)

          const normalizedSummary = useServerNumbersDirectly
            ? {
                ...rawSum,
                discountPct: effDiscountPct,
                discountAmount: dAmount,
                beforeGst: bGst,
                gst: g,
                sales: s,
              }
            : {
                ...rawSum,
                costBase: effCostBase,
                profitPct: effProfitPct,
                profitAmount: pAmount,
                subtotalWithProfit: subWithP,
                discountPct: effDiscountPct,
                discountAmount: dAmount,
                beforeGst: bGst,
                gst: g,
                sales: s,
              }

          const fallbackBeforeGst = Array.isArray(result.systems) && result.systems.length > 0
            ? result.systems.reduce((acc: number, sysItem: any) => {
                const sq = Math.max(1, Number(sysItem?.quantity) || 1)
                const amt = sysItem?.amount !== undefined
                  ? Number(sysItem.amount)
                  : Math.round(Number(sysItem?.rate ?? sysItem?.summary?.beforeGst ?? 0) * sq)
                return acc + (Number.isFinite(amt) ? amt : 0)
              }, 0)
            : Math.round(bGst * Math.max(1, Number(calcOnlySystems[mappedActiveIdx]?.quantity) || 1))

          // Re-align returned calc systems back to full system indices so mixed calc+manual systems match cleanly
          const remappedSystems: any[] = effectiveSystems.map((sys, idx) => {
            const calcPos = calcIndices.indexOf(idx)
            if (calcPos >= 0 && Array.isArray(result.systems) && result.systems[calcPos]) {
              return result.systems[calcPos]
            }
            const manRows = getSystemManualGoodsRows(sys, project.summary, idx)
            const q = Math.max(1, Number(sys.quantity) || 1)
            const { perSetAfterDisc, totalAfterDisc } = computeManualRowsTotals(manRows, discountPct, q)
            return {
              id: String(idx + 1),
              name: sanitizeSystemTitleForDisplay(sys.name, `SYSTEM ${String.fromCharCode(65 + idx)}`),
              quantity: q,
              unit: sys.unit || 'SET',
              manual_goods_mode: true,
              rate: Number(perSetAfterDisc.toFixed(2)),
              amount: Number(totalAfterDisc.toFixed(2)),
            }
          })

          const calcComputedBeforeGst = result.computed_total !== undefined ? Number(result.computed_total) : fallbackBeforeGst
          setServerQuote({
            ...result,
            systems: remappedSystems,
            active_system_idx: isActiveSysManual ? mappedActiveIdx : activeSystemIdx,
            requestKey: reqKeyAtStart,
            summary: normalizedSummary,
            computed_total: calcComputedBeforeGst + manualBeforeGstSum,
          })
          setServerSynced(true)
        }
      } catch (err: any) {
        if (err?.name === 'AbortError' || err?.message?.includes('aborted')) {
          return // Quietly ignored because newer edits took precedence
        }
        // Keep the last server result as requested
        console.warn('Server calculation error, keeping last server result:', err)
      } finally {
        if (active) setServerCalculating(false)
      }
    }, 180)

    return () => {
      active = false
      abortController.abort()
      clearTimeout(timer)
    }
  }, [
    calcRequestKey,
    overrides,
    systems,
    activeSystemIdx,
    formulaOverrides,
    templateDefaultsMap,
    templateFormulaOverrides,
    wbVersion,
    project.template_id,
    project.template_version,
    project.template_snapshot,
    profitPct,
    discountPct,
    includeInstallation,
    extraAmount,
    specialDiscount,
    org.id,
    session.token,
    project.summary?.c2c_overrides,
    project.summary?.c2c_formula_overrides,
  ])



  // Compile all systems into quotation_sets for PDF and saving
  const compiledSets = useMemo(() => {
    const liveSystems = getEffectiveSystems(overrides, formulaOverrides)
    return buildCompiledQuotationSets({
      liveSystems,
      activeSystemIdx,
      activeOverrides: overrides,
      activeFormulaOverrides: formulaOverrides,
      templateFormulaOverrides,
      activeSummary: summary,
      activeBreakdown: calcBreakdown,
      wb,
      profitPct,
      discountPct,
      includeInstallation,
      extraAmount,
      specialDiscount,
      isAdminOrOwner,
      bayInput,
      projectInputs: project.inputs,
      rootSummary: project.summary,
      serverSystems: (isServerQuoteCurrent || !hasFullLocalWorkbook) ? serverQuote?.systems : null,
      useServerSetRates: isServerQuoteCurrent,
      systemBreakdowns,
      totalCombinedBodies,
      computeBreakdown: computeUnitWiseBreakdown,
    })
  }, [
    systems,
    activeSystemIdx,
    summary,
    calcBreakdown,
    overrides,
    formulaOverrides,
    templateFormulaOverrides,
    profitPct,
    discountPct,
    includeInstallation,
    extraAmount,
    specialDiscount,
    isAdminOrOwner,
    bayInput,
    project.inputs,
    serverQuote,
    isServerQuoteCurrent,
    hasFullLocalWorkbook,
    systemBreakdowns,
    totalCombinedBodies,
    wb,
  ])



  const currentSnapshot = useMemo(() => {
    return computeProjectSnapshot(
      name,
      status,
      quotationMode,
      systems,
      activeSystemIdx,
      cleanOverrides(wb, overrides),
      formulaOverrides,
      extraAmount,
      includeInstallation,
      wb,
    )
  }, [name, status, quotationMode, systems, activeSystemIdx, wb, wbVersion, overrides, formulaOverrides, extraAmount, includeInstallation])

  // Keep baseline aligned when template defaults/worksheets finish hydrating on mount before any user edit
  useEffect(() => {
    if (wbVersion > 0 && !userEditedCalcRef.current && !workspaceUnsaved) {
      setBaseline(currentSnapshot)
    }
  }, [wbVersion])

  const normRemKey = (r: any) => (r ? `${r.date || ''}|${r.note || ''}|${Boolean(r.dismissed)}` : '')
  const dirty = currentSnapshot !== baseline ||
    projectNotes !== (project.summary?.notes || '') ||
    projectDescription !== (project.summary?.description || (project as any).description || '') ||
    normRemKey(reminder) !== normRemKey(project.summary?.reminder)

  const effectiveDirty = dirty || Boolean(workspaceUnsaved)

  const changedInputsCount = Object.keys(overrides).filter((k) => !k.startsWith('__')).length

  const formulaOverridesCount = Object.keys(formulaOverrides).length



  const setInput = useCallback(

    (key: string, value: number | null | undefined) => {
      userEditedCalcRef.current = true
      setOverrides((prev) => {

        const next = { ...prev }

        if (value === undefined || value === null || isNaN(value)) {

          if (value === 0) {

            next[key] = 0

          } else {

            delete next[key]

          }

        } else {

          next[key] = value

        }

        // If user enters a positive installation amount while turned off, automatically include installation

        if (key === 'Total cal!N23' && typeof value === 'number' && value > 0 && !includeInstallation) {

          next['__include_installation'] = 1

        }

        // Rows for non-master models are strictly linked formulas driven by Bay (A3)
        delete next['Total cal!A7']
        delete next['Total cal!A11']
        delete next['Total cal!A15']
        delete next['Total cal!A19']

        const cleaned = cleanOverrides(wb, next)



        // If this is a shared project charge (Transport, Accommodation, Labour per body), sync across ALL systems

        if (key === 'Total cal!N24' || key === 'Total cal!N25' || key === 'Total cal!B49') {

          setSystems((sysList) =>

            sysList.map((s, idx) => {

              if (idx === activeSystemIdx) return s

              const sOv = { ...(s.overrides || {}) }

              if (cleaned[key] !== undefined) {

                sOv[key] = cleaned[key]

              } else {

                delete sOv[key]

              }

              return { ...s, overrides: sOv }

            })

          )

        }



        return cleaned

      })

    },

    [wb, includeInstallation, activeSystemIdx],

  )



  // Save changes — calls server for authoritative calculation, then persists

  const save = async (
    saveNote?: string,
    overrideState?: {
      status?: ProjectStatus
      orderDetails?: OrderDetails
      reminder?: { date: string; note: string; dismissed?: boolean; created_by?: string; created_by_id?: string } | null
    },
  ): Promise<boolean> => {
    const effectiveStatus = overrideState?.status ?? status
    const effectiveReminder = overrideState?.reminder !== undefined ? overrideState.reminder : reminder

    const nm = name.trim()

    if (!nm) {

      toast('Project name cannot be empty', 'err')

      nameInputRef.current?.focus()

      return false

    }

    if (isStaffDiscountBlocked(isAdminOrOwner, discountPct, discountRequest)) {

      toast(`Cannot save with ${discountPct}% discount (>10%). Send a discount request for Owner/Admin approval or lower discount to ≤10%.`, 'err')

      return false

    }

    if (saveInFlightRef.current) return false
    setSaving(true)
    saveInFlightRef.current = true

    const cleaned = cleanOverrides(wb, overrides)



    try {

      // ── Step 1: Call server-side calculation engine ──

      // Build the systems payload for multi-system calculation

      const currentClean = cleanOverrides(wb, overrides)

      const activeSysC2C = systems[activeSystemIdx]?.c2c_overrides || {}
      const activeSysC2CFormulas = systems[activeSystemIdx]?.c2c_formula_overrides || {}
      const mergedC2COv = { ...(project.summary?.c2c_overrides || {}), ...activeSysC2C }
      const mergedC2CFO = { ...(project.summary?.c2c_formula_overrides || {}), ...activeSysC2CFormulas }

      const liveEffSystems = getEffectiveSystems(overrides, formulaOverrides)
      const calcOnlyIndices: number[] = []
      let saveManualBeforeGst = 0
      liveEffSystems.forEach((sys, idx) => {
        if (isSystemManualMode(sys, sys.overrides, project.summary, idx, wb, idx === activeSystemIdx)) {
          const manRows = getSystemManualGoodsRows(sys, project.summary, idx)
          const q = Math.max(1, Number(sys.quantity) || 1)
          saveManualBeforeGst += computeManualRowsTotals(manRows, discountPct, q).totalAfterDisc
        } else {
          calcOnlyIndices.push(idx)
        }
      })

      const systemsPayload = calcOnlyIndices.map((idx) => {
        const sys = liveEffSystems[idx]
        return {
          name: sys.name || `SYSTEM ${String.fromCharCode(65 + idx)}`,
          quantity: sys.quantity || 1,
          unit: sys.unit || 'SET',
          includeInstallation: sys.includeInstallation ?? includeInstallation,
          extraAmount: sys.extraAmount ?? (idx === activeSystemIdx ? extraAmount : 0),
          overrides: idx === activeSystemIdx ? currentClean : (sys.overrides || {}),
          ...(isAdminOrOwner
            ? {
                formulaOverrides: idx === activeSystemIdx ? formulaOverrides : (sys.formulaOverrides || {}),
                c2c_overrides: idx === activeSystemIdx ? mergedC2COv : (sys.c2c_overrides || {}),
                c2c_formula_overrides: idx === activeSystemIdx ? mergedC2CFO : (sys.c2c_formula_overrides || {}),
              }
            : {}),
        }
      })

      // Get template defaults & formula overrides if available
      const tplDefaults = project.template_snapshot?.definition
        ? extractTemplateDefaults(project.template_snapshot)
        : {}
      const tplFormulas = project.template_snapshot?.definition
        ? extractTemplateFormulaOverrides(project.template_snapshot)
        : {}
      const effectiveAdminFormulas = isAdminOrOwner ? { ...tplFormulas, ...formulaOverrides } : {}

      let serverSummary = summary
      let serverTotal = allSystemsTotals.sales || (summary.sales * activeSysQty)
      let serverCleanedOverrides = cleaned
      let serverSystems: any[] = []
      let serverTotalBodies = totalCombinedBodies
      let freshServerResult: any = null

      try {
        const saveMappedActiveIdx = calcOnlyIndices.length > 0 ? Math.max(0, calcOnlyIndices.indexOf(activeSystemIdx)) : 0
        const calcActiveSysInputs = calcOnlyIndices.length > 0
          ? (calcOnlyIndices[saveMappedActiveIdx] === activeSystemIdx ? currentClean : (liveEffSystems[calcOnlyIndices[saveMappedActiveIdx]]?.overrides || {}))
          : currentClean
        const serverResult = calcOnlyIndices.length > 0
          ? await api.serverCalculate(session.token, {
              org_id: org.id,
              project_id: project.id,
              client_id: project.summary?.client_id || project.summary?.client_info?.client_id || undefined,
              inputs: calcActiveSysInputs,
              active_system_idx: saveMappedActiveIdx,
              profit_pct: profitPct,
              discount_pct: discountPct,
              include_installation: includeInstallation,
              extra_amount: extraAmount,
              systems: systemsPayload.length > 0 ? systemsPayload : undefined,
              ...(isAdminOrOwner
                ? {
                    special_discount: specialDiscount,
                    formula_overrides: effectiveAdminFormulas,
                    template_defaults: tplDefaults,
                    c2c_overrides: Object.keys(mergedC2COv).length > 0 ? mergedC2COv : undefined,
                    c2c_formula_overrides: Object.keys(mergedC2CFO).length > 0 ? mergedC2CFO : undefined,
                  }
                : {}),
            }, org.id)
          : null



        const gstFactor = (isAdminOrOwner && specialDiscount) ? 1 : 1.18
        if (calcOnlyIndices.length === 0) {
          serverTotal = Math.round(saveManualBeforeGst * gstFactor)
          serverCleanedOverrides = cleaned
          serverSystems = []
          serverTotalBodies = 1
        } else if (serverResult && serverResult.summary) {
          const rawSum = serverResult.summary
          const useServerNumbersDirectly = !isAdminOrOwner && rawSum.costBase === undefined && rawSum.sales !== undefined
          const effCostBase = rawSum.costBase ?? (rawSum.subtotal + (rawSum.installation || 0) + (rawSum.transport || 0) + (rawSum.accommodation || 0) + (rawSum.extraAmount || 0) * (rawSum.models?.reduce((a: number, m: any) => a + m.qty, 0) || 1))
          const effProfitPct = profitPct !== undefined && !isNaN(profitPct) ? profitPct : (rawSum.profitPct || 25)
          const effDiscountPct = useServerNumbersDirectly
            ? (rawSum.discountPct ?? 0)
            : (discountPct !== undefined && !isNaN(discountPct) ? discountPct : (rawSum.discountPct || 0))
          const pAmount = effCostBase * (effProfitPct / 100)
          const subWithP = effCostBase + pAmount
          const dAmount = useServerNumbersDirectly ? (rawSum.discountAmount ?? 0) : subWithP * (effDiscountPct / 100)
          const bGst = useServerNumbersDirectly ? (rawSum.beforeGst ?? 0) : (subWithP - dAmount)
          const g = useServerNumbersDirectly ? (rawSum.gst ?? (specialDiscount ? 0 : bGst * 0.18)) : (specialDiscount ? 0 : bGst * 0.18)
          const s = useServerNumbersDirectly ? Math.round(rawSum.sales) : Math.round(bGst + g)

          serverSummary = useServerNumbersDirectly
            ? {
                ...rawSum,
                discountPct: effDiscountPct,
                discountAmount: dAmount,
                beforeGst: bGst,
                gst: g,
                sales: s,
              }
            : {
                ...rawSum,
                costBase: effCostBase,
                profitPct: effProfitPct,
                profitAmount: pAmount,
                subtotalWithProfit: subWithP,
                discountPct: effDiscountPct,
                discountAmount: dAmount,
                beforeGst: bGst,
                gst: g,
                sales: s,
              }
          const calcBeforeGst = serverResult.computed_total !== undefined
            ? Number(serverResult.computed_total)
            : (useServerNumbersDirectly ? bGst : (allSystemsTotals.beforeGst - saveManualBeforeGst))
          serverTotal = saveManualBeforeGst > 0
            ? Math.round((calcBeforeGst + saveManualBeforeGst) * gstFactor)
            : (serverResult.computed_total !== undefined
              ? Math.round(Number(serverResult.computed_total) * gstFactor)
              : (useServerNumbersDirectly ? s : (allSystemsTotals.sales || (s * activeSysQty))))
          serverCleanedOverrides = serverResult.cleaned_overrides ?? cleaned
          serverSystems = calcOnlyIndices.length === liveEffSystems.length
            ? (serverResult.systems || [])
            : liveEffSystems.map((origSys, idx) => {
                const cPos = calcOnlyIndices.indexOf(idx)
                if (cPos >= 0 && Array.isArray(serverResult.systems) && serverResult.systems[cPos]) {
                  return serverResult.systems[cPos]
                }
                const manRows = getSystemManualGoodsRows(origSys, project.summary, idx)
                const q = Math.max(1, Number(origSys.quantity) || 1)
                const { perSetAfterDisc, totalAfterDisc } = computeManualRowsTotals(manRows, discountPct, q)
                return {
                  id: String(idx + 1),
                  name: sanitizeSystemTitleForDisplay(origSys.name, `SYSTEM ${String.fromCharCode(65 + idx)}`),
                  quantity: q,
                  unit: origSys.unit || 'SET',
                  manual_goods_mode: true,
                  rate: Number(perSetAfterDisc.toFixed(2)),
                  amount: Number(totalAfterDisc.toFixed(2)),
                }
              })
          serverTotalBodies = serverResult.total_combined_bodies || totalCombinedBodies
          freshServerResult = {
            ...serverResult,
            computed_total: calcBeforeGst + saveManualBeforeGst,
            systems: serverSystems,
          }
        } else if (!isAdminOrOwner) {
          toast('Server calculation unavailable — quotation was not saved to protect pricing.', 'err')
          return false
        }

      } catch (calcErr) {

        if (!isAdminOrOwner) {
          console.error('Server calculation failed for staff save:', calcErr)
          toast(`Server verification failed (${(calcErr as Error)?.message || 'unavailable'}) — not saved to protect pricing.`, 'err')
          return false
        }

        // Only Admins/Owners with full decrypted engineering workbook can fall back locally
        console.warn('Server calculation unavailable, using admin local values:', calcErr)

      }



      // ── Step 2: Detect granular multi-system, cell, formula, & commercial changes for audit ──

      const detectedChanges = detectMultiSystemChanges(
        project,
        {
          name: nm,
          status: effectiveStatus,
          quotationMode,
          profitPct,
          discountPct,
          includeInstallation,
          specialDiscount,
          extraAmount,
          notes: projectNotes,
          description: projectDescription,
          reminder: effectiveReminder,
          total: serverTotal,
          inputs: serverCleanedOverrides,
          formulaOverrides: formulaOverrides,
          c2cOverrides: mergedC2COv,
          c2cFormulaOverrides: mergedC2CFO,
          systems: systemsPayload.map((sp, i) => ({
            ...sp,
            id: liveEffSystems[i]?.id,
            bay: compiledSets[i]?.bay ?? liveEffSystems[i]?.bay,
          })),
        },
        wb,
      )

      const formattedDiffs = detectedChanges.map((c) => c.diff)

      const noteToSave = saveNote || (formattedDiffs.length > 0 ? formattedDiffs.join('; ') : 'Saved project')

      const ip = await fetchClientIp().catch(() => getCachedClientIp())



      // ── Step 3: Update systems state (sync all systems from authoritative server result) ──

      const updatedSystems = systems.map((sys, idx) => {
        const srvSysSum = serverSystems?.[idx]?.summary
        if (idx === activeSystemIdx) {
          return {
            ...sys,
            overrides: serverCleanedOverrides,
            formulaOverrides: isAdminOrOwner ? formulaOverrides : sys.formulaOverrides,
            includeInstallation,
            extraAmount,
            summary: serverSummary,
            breakdown: calcBreakdown,
          }
        }
        return srvSysSum
          ? {
              ...sys,
              summary: srvSysSum,
            }
          : sys
      })

      // Preserve all systems (SYSTEM A, B, C...) even when quotationMode is 'unit_wise'
      const effectiveSystems = updatedSystems

      setSystems(effectiveSystems)

      const freshSaveBreakdowns = effectiveSystems.map((s, idx) =>
        calculateSystemBodies(s, idx === activeSystemIdx ? serverCleanedOverrides : (s.overrides || {}), wb, idx === activeSystemIdx, serverSummary?.bodies),
      )
      const freshSaveTotalBodies = Math.max(
        1,
        serverTotalBodies || freshSaveBreakdowns.reduce((acc, b) => acc + b.totalBodies, 0),
      )
      const freshActiveBreakdown = computeUnitWiseBreakdown(
        serverSummary,
        activeWb,
        includeInstallation,
        profitPct,
        discountPct,
        serverSummary?.bodies || undefined,
        extraAmount,
      )
      const freshCompiledSets = buildCompiledQuotationSets({
        liveSystems: effectiveSystems,
        activeSystemIdx,
        activeOverrides: serverCleanedOverrides,
        activeFormulaOverrides: formulaOverrides,
        templateFormulaOverrides,
        activeSummary: serverSummary,
        activeBreakdown: freshActiveBreakdown,
        wb,
        profitPct,
        discountPct,
        includeInstallation,
        extraAmount,
        specialDiscount,
        isAdminOrOwner,
        bayInput,
        projectInputs: project.inputs,
        rootSummary: project.summary,
        serverSystems: serverSystems.length > 0 ? serverSystems : (!hasFullLocalWorkbook ? serverQuote?.systems : null),
        useServerSetRates: serverSystems.length > 0,
        systemBreakdowns: freshSaveBreakdowns,
        totalCombinedBodies: freshSaveTotalBodies,
        computeBreakdown: computeUnitWiseBreakdown,
      })

      if (freshServerResult) {
        const saveGstFactor = (isAdminOrOwner && specialDiscount) ? 1 : 1.18
        setServerQuote({
          ...freshServerResult,
          active_system_idx: activeSystemIdx,
          requestKey: calcRequestKey,
          summary: serverSummary,
          systems: serverSystems,
          computed_total: freshServerResult.computed_total !== undefined
            ? Number(freshServerResult.computed_total)
            : Math.round(serverTotal / saveGstFactor),
          total_combined_bodies: freshSaveTotalBodies,
        })
        setServerSynced(true)
      }

      // ── Step 4: Build final summary with server-calculated values ──

      const primaryInputs = effectiveSystems[0]?.overrides || serverCleanedOverrides
      const primaryBay = freshCompiledSets[0]?.bay || (bayInput ? Number(bayInput) : 4)
      let cleanedBodyItems = project.summary?.body_items
      if (cleanedBodyItems && Array.isArray(cleanedBodyItems)) {
        if (!areBodyItemsValidForSets(cleanedBodyItems, freshCompiledSets, primaryInputs, wb, serverSummary)) {
          cleanedBodyItems = undefined
        }
      }

      const allSystemBays = freshCompiledSets.length > 0
        ? freshCompiledSets.map((s: any, idx: number) => getSetBayCount(s, idx, primaryInputs, wb, serverSummary))
        : [primaryBay]
      const expectedBayPart = formatSubjectBayPart(allSystemBays)

      let cleanedClientInfo = project.summary?.client_info
      if (cleanedClientInfo?.subject) {
        const autoMatch = cleanedClientInfo.subject.trim().match(/^QUOTATION FOR SUPPLY\s+([\d,\s]+?)\s*BAYS?\s+MECHANICAL MOBILE COMPACTOR$/i)
        if (autoMatch && autoMatch[1].replace(/\s+/g, '') !== expectedBayPart.replace(/\s+/g, '')) {
          cleanedClientInfo = {
            ...cleanedClientInfo,
            subject: `QUOTATION FOR SUPPLY ${expectedBayPart} BAY MECHANICAL MOBILE COMPACTOR`,
          }
        }
      }

      const primaryFO = effectiveSystems[0]?.formulaOverrides || formulaOverrides

      const hasManualBayZero = Boolean(
        effectiveSystems.length <= 1 &&
        isSystemManualMode(effectiveSystems[0], serverCleanedOverrides, project.summary, 0, wb, activeSystemIdx === 0),
      )
      let manualSetsToSave: any[] | null = null
      let singleManualRowsToSave: any[] | null = null
      if (hasManualBayZero) {
        const manRows = getSystemManualGoodsRows(effectiveSystems[0], project.summary, 0)
        singleManualRowsToSave = manRows
        const manBeforeDisc = manRows.reduce(
          (a: number, r: any) => a + Math.max(0, Number(r.quantity) || 0) * Math.max(0, Number(r.rate) || 0),
          0,
        )
        const manSub = manBeforeDisc * (1 - (Number(discountPct) || 0) / 100)
        const effNoGstSave = isAdminOrOwner && specialDiscount
        const manGst = effNoGstSave ? 0 : manSub * 0.18
        const manSales = Math.round(manSub + manGst)
        serverSummary = {
          ...serverSummary,
          models: [],
          bodies: 0,
          beforeGst: manSub,
          gst: manGst,
          sales: manSales,
        }
        serverTotal = manSales
        const firstSysTitle = sanitizeSystemTitleForDisplay(
          effectiveSystems[0]?.name || project.summary?.quotation_sets?.[0]?.system_title,
          'SYSTEM A',
        )
        const firstSetUnit = manRows[0]?.unit || effectiveSystems[0]?.unit || 'NOS'
        manualSetsToSave = [
          {
            id: effectiveSystems[0]?.id || '1',
            system_title: firstSysTitle,
            set_label: sanitizeSetLabelForDisplay(effectiveSystems[0]?.set_label, 1, firstSetUnit),
            quantity: 1,
            unit: firstSetUnit,
            bay: 0,
            bay_count: 0,
            manual_goods_mode: true,
            manual_goods_rows: manRows,
            rate: Math.round(manSub),
            amount: Number(manSub.toFixed(2)),
            pre_discount_rate: Math.round(manBeforeDisc),
            pre_discount_amount: Number(manBeforeDisc.toFixed(2)),
            items: manRows.map((r: any, rIdx: number) => ({
              id: String(r.id || rIdx + 1),
              sl_no: r.sl_no !== undefined ? r.sl_no : String(rIdx + 1),
              model_name: r.description || `Item ${rIdx + 1}`,
              model_code: r.unit || 'NOS',
              unit: r.unit || 'NOS',
              dimensions: r.sub_description || '',
              unit_qty: Number(r.quantity) || 0,
              rate: Number(r.rate) || 0,
              amount: Number(((Number(r.quantity) || 0) * (Number(r.rate) || 0)).toFixed(2)),
            })),
          },
        ]
      }

      let syncedOrderDetails = project.summary?.order_details
      if ((isAdminOrOwner || (effectiveStatus === 'pending_order' && overrideState?.orderDetails)) && (isWonOrderStatus(effectiveStatus) || overrideState?.orderDetails)) {
        if (overrideState?.orderDetails) {
          syncedOrderDetails = {
            ...overrideState.orderDetails,
            without_bill: isAdminOrOwner ? specialDiscount : Boolean(project.summary?.without_bill || project.summary?.no_gst || project.summary?.special_discount || project.summary?.order_details?.without_bill),
          }
        } else if (isAdminOrOwner) {
          const draftOrderProj: Partial<Project> = {
            ...project,
            name: nm,
            status: effectiveStatus,
            inputs: primaryInputs,
            summary: {
              ...(project.summary || {}),
              systems: effectiveSystems,
              total_combined_bodies: serverTotalBodies,
              special_discount: specialDiscount,
              no_gst: specialDiscount,
              without_bill: specialDiscount,
            },
          }
          const od = normalizeOrderDetails(draftOrderProj, wb)
          const nowIso = new Date().toISOString()
          if (effectiveStatus === 'pending_order' && !od.pending_at) od.pending_at = nowIso
          if (effectiveStatus === 'manufacturing') {
            if (!od.order_no) {
              try {
                od.order_no = await api.orderAssignNextNumber(session.token, org.id)
              } catch {}
            }
            if (!od.manufacturing_started_at) od.manufacturing_started_at = nowIso
          }
          od.without_bill = specialDiscount
          syncedOrderDetails = od
        }
      }

      const primaryTopSummary =
        effectiveSystems.length > 1 && activeSystemIdx !== 0 && effectiveSystems[0]?.summary?.models
          ? effectiveSystems[0].summary
          : serverSummary

      const updatedSummary = {

        ...project.summary,

        ...primaryTopSummary,

        systems: effectiveSystems,

        quotation_sets: manualSetsToSave || freshCompiledSets,

        quotation_mode: quotationMode,

        ...(hasManualBayZero && singleManualRowsToSave
          ? { manual_goods_mode: true, manual_goods_rows: singleManualRowsToSave }
          : { manual_goods_mode: false }),

        extra_amount: extraAmount,

        include_installation: includeInstallation,

        ...(syncedOrderDetails ? { order_details: syncedOrderDetails } : {}),

        ...(isAdminOrOwner
          ? {
              special_discount: specialDiscount,
              no_gst: specialDiscount,
              without_bill: specialDiscount,
            }
          : {}),

        total_combined_bodies: serverTotalBodies,
        c2c_overrides: systems[activeSystemIdx]?.c2c_overrides || project.summary?.c2c_overrides,
        c2c_formula_overrides: systems[activeSystemIdx]?.c2c_formula_overrides || project.summary?.c2c_formula_overrides,

        notes: projectNotes,
        description: projectDescription,
        reminder: effectiveReminder,

        profit_pct: profitPct,

        discount_pct: discountPct,

        changes: formattedDiffs,

        ip,

        calculated_on_server: true,

        ...(cleanedBodyItems ? { body_items: cleanedBodyItems } : { body_items: generateDefaultBodyItems(serverSummary, wb, primaryInputs, freshCompiledSets) }),
        ...(cleanedClientInfo ? { client_info: cleanedClientInfo } : {}),

      }



      // ── Step 5: Persist to Supabase ──

      await api.projectUpdate(

        session.token,

        project.id,

        nm,

        effectiveStatus,

        primaryInputs,

        primaryFO,

        serverTotal,

        updatedSummary,

        noteToSave,

      )

      const savedActiveOverrides: Overrides = { ...(effectiveSystems[activeSystemIdx]?.overrides || serverCleanedOverrides) }
      savedActiveOverrides['__include_installation'] = includeInstallation ? 1 : 0
      if (isAdminOrOwner && specialDiscount) {
        savedActiveOverrides['__special_discount'] = 1
      } else {
        delete savedActiveOverrides['__special_discount']
      }
      const syncedEffectiveSystems = effectiveSystems.map((s, idx) =>
        idx === activeSystemIdx ? { ...s, overrides: savedActiveOverrides } : s,
      )
      setOverrides(savedActiveOverrides)
      setSystems(syncedEffectiveSystems)
      userEditedCalcRef.current = false

      toast(formattedDiffs.length > 0 ? `Saved: ${formattedDiffs.slice(0, 2).join(', ')}${formattedDiffs.length > 2 ? '…' : ''}` : 'Project saved')

      setBaseline(
        computeProjectSnapshot(
          nm,
          effectiveStatus,
          quotationMode,
          syncedEffectiveSystems,
          activeSystemIdx,
          cleanOverrides(wb, savedActiveOverrides),
          formulaOverrides,
          extraAmount,
          includeInstallation,
          wb,
        ),
      )

      const updatedProj: Project = {

        ...project,

        name: nm,

        status: effectiveStatus,

        inputs: primaryInputs,

        formula_overrides: primaryFO,

        total: serverTotal,

        summary: updatedSummary,

        updated_at: new Date().toISOString(),

      }

      lastSavedProjPayloadRef.current = {
        inputs: primaryInputs,
        formula_overrides: primaryFO,
        total: serverTotal,
        summary: updatedSummary,
      }

      onDirtyChange?.(false)
      triggerSaveCalcPulse()
      onProjectUpdated(updatedProj)
      return true

    } catch (e) {

      toast((e as Error).message, 'err')
      return false

    } finally {

      saveInFlightRef.current = false
      setSaving(false)

    }

  }



  // Recalculate using chosen template

  const handleRecalculateWithTarget = async () => {

    try {

      if (saveInFlightRef.current) return
    setSaving(true)
    saveInFlightRef.current = true

      const targetTpl =

        recalcTemplates.find((t) => t.id === targetTemplateId) ||

        recalcTemplates.find((t) => t.is_default) ||

        recalcTemplates[0]

      if (!targetTpl) {

        throw new Error('Please select a target template version.')

      }



      const oldDef = project.template_snapshot?.definition
      const oldDefs = oldDef ? extractTemplateDefaults(oldDef) : {}
      const oldTplFormulas = oldDef ? extractTemplateFormulaOverrides(oldDef) : {}

      const newDef = targetTpl.definition ?? {}

      const newDefs = extractTemplateDefaults(newDef)

      const newTplFormulas = extractTemplateFormulaOverrides(newDef)

      const stripOldTemplateKeys = (src: Overrides): Overrides => {
        const cleaned = { ...src }
        for (const [k, oldV] of Object.entries(oldDefs)) {
          if (cleaned[k] !== undefined && cleaned[k] === oldV) {
            delete cleaned[k]
          }
        }
        return cleaned
      }

      const migratedOverrides = stripOldTemplateKeys(overrides)
      const migratedFormulas: Record<string, string> = {}
      for (const [k, f] of Object.entries(formulaOverrides)) {
        if (oldTplFormulas[k] !== undefined && oldTplFormulas[k] === f) continue
        migratedFormulas[k] = f
      }
      const mergedFormulas = { ...newTplFormulas, ...migratedFormulas }

      const migratedSystems = systems.map((sys, idx) => {
        const sysOv = idx === activeSystemIdx ? migratedOverrides : stripOldTemplateKeys(sys.overrides || {})
        const sysFoRaw = idx === activeSystemIdx ? migratedFormulas : (sys.formulaOverrides || {})
        const sysFo: Record<string, string> = {}
        for (const [k, f] of Object.entries(sysFoRaw)) {
          if (oldTplFormulas[k] !== undefined && oldTplFormulas[k] === f) continue
          sysFo[k] = f as string
        }
        return { ...sys, overrides: sysOv, formulaOverrides: sysFo }
      })

      const activeSysC2C = systems[activeSystemIdx]?.c2c_overrides || {}
      const activeSysC2CFormulas = systems[activeSystemIdx]?.c2c_formula_overrides || {}
      const mergedC2COv = { ...(project.summary?.c2c_overrides || {}), ...activeSysC2C }
      const mergedC2CFO = { ...(project.summary?.c2c_formula_overrides || {}), ...activeSysC2CFormulas }

      const newC2cDefs = extractC2CTemplateDefaults(targetTpl.definition)
      const newC2cFormulas = extractC2CTemplateFormulaOverrides(targetTpl.definition)

      wb.setTemplateDefaults(newDefs)

      wb.setFormulaOverrides(mergedFormulas)
      wb.setOverrides(migratedOverrides)

      c2cWb?.setTemplateDefaults(filterCutToCutTemplateDefaults(newDefs, newC2cDefs))

      c2cWb?.setFormulaOverrides({ ...mergedFormulas, ...newC2cFormulas, ...mergedC2CFO })

      let baseCalcSummary: any = summarize(wb, profitPct, discountPct, includeInstallation, extraAmount, specialDiscount)

      let newTotal = baseCalcSummary.sales
      let serverRecalcRes: any = null
      let serverRecalcSystems: any[] = []
      let serverRecalcBodies = totalCombinedBodies

      try {
        const serverRes = await api.serverCalculate(session.token, {
          org_id: org.id,
          project_id: project.id,
          target_template_id: targetTpl.id,
          client_id: project.summary?.client_id || project.summary?.client_info?.client_id || undefined,
          inputs: migratedOverrides,
          active_system_idx: activeSystemIdx,
          formula_overrides: mergedFormulas,
          template_defaults: newDefs,
          profit_pct: profitPct,
          discount_pct: discountPct,
          include_installation: includeInstallation,
          special_discount: specialDiscount,
          extra_amount: extraAmount,
          systems: migratedSystems.length > 0 ? migratedSystems : undefined,
          c2c_overrides: Object.keys(mergedC2COv).length > 0 ? mergedC2COv : undefined,
          c2c_formula_overrides: Object.keys(mergedC2CFO).length > 0 ? mergedC2CFO : undefined,
        })

        if (serverRes?.summary) {
          serverRecalcRes = serverRes
          serverRecalcSystems = Array.isArray(serverRes.systems) ? serverRes.systems : []
          serverRecalcBodies = serverRes.total_combined_bodies || totalCombinedBodies
          baseCalcSummary = {
            ...baseCalcSummary,
            ...serverRes.summary,
            ...(serverRes.c2c_summary ? { c2c_summary: serverRes.c2c_summary, c2cSummary: serverRes.c2c_summary } : {}),
            ...(serverRes.c2c_all_systems ? { c2c_all_systems: serverRes.c2c_all_systems, c2cAllSystems: serverRes.c2c_all_systems } : {}),
            ...(serverRes.c2c_profit !== undefined ? { c2c_profit: serverRes.c2c_profit, c2cProfit: serverRes.c2c_profit } : {}),
            ...(serverRes.c2c_total !== undefined ? { c2c_total: serverRes.c2c_total, c2cTotal: serverRes.c2c_total } : {}),
            ...(serverRes.c2c_ratio !== undefined ? { c2c_ratio: serverRes.c2c_ratio, c2cRatio: serverRes.c2c_ratio } : {}),
          }

          if (typeof serverRes.computed_total === 'number' && serverRes.computed_total > 0) {
            newTotal = Math.round(serverRes.computed_total * (specialDiscount ? 1 : 1.18))
          } else if (typeof serverRes.summary.sales === 'number' && serverRes.summary.sales > 0) {
            newTotal = Math.round(serverRes.summary.sales)
          }

          setServerQuote({
            ...serverRes,
            active_system_idx: activeSystemIdx,
          })
          setServerSynced(true)
        }
      } catch {
        // Fall back to local workbook summary if edge calculation unavailable
      }

      const finalMigratedSystems = migratedSystems.map((sys, idx) => {
        const srvSum = serverRecalcSystems[idx]?.summary
        if (idx === activeSystemIdx) {
          return {
            ...sys,
            summary: srvSum || baseCalcSummary,
          }
        }
        return srvSum ? { ...sys, summary: srvSum } : sys
      })

      const recalcBreakdowns = finalMigratedSystems.map((s, idx) =>
        calculateSystemBodies(s, idx === activeSystemIdx ? migratedOverrides : (s.overrides || {}), wb, idx === activeSystemIdx, baseCalcSummary?.bodies),
      )
      const recalcTotalBodies = Math.max(
        1,
        serverRecalcBodies || recalcBreakdowns.reduce((acc, b) => acc + b.totalBodies, 0),
      )
      const recalcActiveBreakdown = computeUnitWiseBreakdown(
        baseCalcSummary,
        wb,
        includeInstallation,
        profitPct,
        discountPct,
        baseCalcSummary?.bodies || undefined,
        extraAmount,
      )
      const recalcCompiledSets = buildCompiledQuotationSets({
        liveSystems: finalMigratedSystems,
        activeSystemIdx,
        activeOverrides: migratedOverrides,
        activeFormulaOverrides: migratedFormulas,
        templateFormulaOverrides: newTplFormulas,
        activeSummary: baseCalcSummary,
        activeBreakdown: recalcActiveBreakdown,
        wb,
        profitPct,
        discountPct,
        includeInstallation,
        extraAmount,
        specialDiscount,
        isAdminOrOwner,
        bayInput,
        projectInputs: project.inputs,
        serverSystems: serverRecalcSystems,
        useServerSetRates: serverRecalcSystems.length > 0,
        systemBreakdowns: recalcBreakdowns,
        totalCombinedBodies: recalcTotalBodies,
        computeBreakdown: computeUnitWiseBreakdown,
      })

      const primaryMigratedSummary =
        finalMigratedSystems.length > 1 && activeSystemIdx !== 0 && finalMigratedSystems[0]?.summary?.models
          ? finalMigratedSystems[0].summary
          : baseCalcSummary
      const preservedClientId =
        project.summary?.client_id ||
        project.summary?.client_info?.client_id ||
        (project as any).client_id ||
        undefined
      const preservedClientInfo = project.summary?.client_info

      const newSummary: any = {
        ...(project.summary || {}),
        ...primaryMigratedSummary,
        ...(serverRecalcRes?.c2c_summary ? { c2c_summary: serverRecalcRes.c2c_summary, c2cSummary: serverRecalcRes.c2c_summary } : {}),
        ...(serverRecalcRes?.c2c_all_systems ? { c2c_all_systems: serverRecalcRes.c2c_all_systems, c2cAllSystems: serverRecalcRes.c2c_all_systems } : {}),
        ...(serverRecalcRes?.c2c_profit !== undefined ? { c2c_profit: serverRecalcRes.c2c_profit, c2cProfit: serverRecalcRes.c2c_profit } : {}),
        ...(serverRecalcRes?.c2c_total !== undefined ? { c2c_total: serverRecalcRes.c2c_total, c2cTotal: serverRecalcRes.c2c_total } : {}),
        ...(serverRecalcRes?.c2c_ratio !== undefined ? { c2c_ratio: serverRecalcRes.c2c_ratio, c2cRatio: serverRecalcRes.c2c_ratio } : {}),
        ...(finalMigratedSystems.length > 0 ? { systems: finalMigratedSystems } : {}),
        ...(recalcCompiledSets.length > 0 ? { quotation_sets: recalcCompiledSets } : {}),
        quotation_mode: quotationMode,
        profit_pct: profitPct,
        discount_pct: discountPct,
        include_installation: includeInstallation,
        extra_amount: extraAmount,
        total_combined_bodies: recalcTotalBodies,
        calculated_on_server: Boolean(serverRecalcRes),
        ...(preservedClientId ? { client_id: preservedClientId } : {}),
        ...(preservedClientInfo ? { client_info: preservedClientInfo } : {}),
      }

      const primaryMigratedOverrides = finalMigratedSystems[0]?.overrides || migratedOverrides
      const primaryMigratedFormulas = finalMigratedSystems[0]?.formulaOverrides || migratedFormulas

      setOverrides(migratedOverrides)
      setFormulaOverrides(migratedFormulas)
      if (finalMigratedSystems.length > 0) {
        setSystems(finalMigratedSystems)
      }
      setWbVersion((v) => v + 1)

      await api.projectRecalculateTemplate(
        session.token,
        project.id,
        targetTpl.id,
        primaryMigratedOverrides,
        primaryMigratedFormulas,
        newTotal,
        newSummary,
      )

      toast(`Recalculated with Template v${targetTpl.version_num}${targetTpl.name ? ` — ${targetTpl.name}` : ''}`)
      setShowRecalcModal(false)

      const updated = await api.projectGet(session.token, project.id)
      const safeUpdated = updated?.summary
        ? {
            ...updated,
            summary: {
              ...updated.summary,
              ...(preservedClientId && !updated.summary.client_id ? { client_id: preservedClientId } : {}),
              ...(preservedClientInfo && !updated.summary.client_info ? { client_info: preservedClientInfo } : {}),
            },
          }
        : updated
      setBaseline(
        computeProjectSnapshot(
          safeUpdated.name || name,
          safeUpdated.status || status,
          quotationMode,
          finalMigratedSystems,
          activeSystemIdx,
          cleanOverrides(wb, migratedOverrides),
          migratedFormulas,
          extraAmount,
          includeInstallation,
          wb,
        ),
      )
      onDirtyChange?.(false)
      onProjectUpdated(safeUpdated)

    } catch (e) {

      toast((e as Error).message, 'err')

    } finally {

      saveInFlightRef.current = false
      setSaving(false)

    }

  }



  const handleSaveClientQuotationData = async (
    clientInfo: QuotationClientInfo,
    items: QuotationLineItem[],
    bodyItems: InstallationBodyItem[],
    sets?: any[],
    extraSettings?: Record<string, any>
  ) => {
    if (!isAdminOrOwner && isApprovedLocked) {
      toast('Approved/Won quotations are locked and cannot be modified by staff.', 'err')
      throw new Error('Approved/Won quotations are locked')
    }
    const { audit_changes: rawAuditChanges, ...rawExtraSettings } = extraSettings || {}
    const cleanExtraSettings = sanitizePdfExtraSettingsForRole(isAdminOrOwner, rawExtraSettings)
    const pdfAuditChanges: string[] = Array.isArray(rawAuditChanges) ? rawAuditChanges : []
    const pdfAuditNote = pdfAuditChanges.length > 0
      ? pdfAuditChanges.join('; ')
      : 'Updated official quotation PDF details'

    if (dirty || isStaffRateLocked) {
      // Preserve last saved calculator specs/inputs when calculator has unsaved changes (or staff rate-locked after share);
      // only persist non-financial PDF client info, body items, and layout/technical settings.
      const savedBaseSummary = project.summary || {}
      const resolvedClientId = clientInfo.client_id || savedBaseSummary.client_id || (project as any).client_id || ''
      const linkedClient = resolvedClientId ? getSavedClients(org.id).find((c) => c.id === resolvedClientId) : undefined
      const mergedShared = linkedClient?.shared_with?.length
        ? mergeClientSharedWith(linkedClient.shared_with, savedBaseSummary.shared_with)
        : savedBaseSummary.shared_with
      const isManualAdminSave = Boolean(
        cleanExtraSettings.manual_goods_mode &&
        Array.isArray(cleanExtraSettings.manual_goods_rows),
      )
      const manualBeforeGst = isManualAdminSave
        ? cleanExtraSettings.manual_goods_rows.reduce(
            (a: number, r: any) => a + Math.max(0, Number(r.quantity) || 0) * Math.max(0, Number(r.rate) || 0),
            0,
          ) * (1 - (Number(discountPct) || 0) / 100)
        : 0
      const effSpecDiscDirty = isAdminOrOwner
        ? (cleanExtraSettings.special_discount !== undefined ? Boolean(cleanExtraSettings.special_discount) : specialDiscount)
        : false
      const manualGstVal = (isManualAdminSave && !effSpecDiscDirty) ? manualBeforeGst * 0.18 : 0
      const manualSalesTotal = isManualAdminSave ? Math.round(manualBeforeGst + manualGstVal) : 0

      const savedInputsNext = isManualAdminSave
        ? { ...(project.inputs || {}), 'Total cal!A3': 0 }
        : (project.inputs || {})

      const updatedSummary = {
        ...savedBaseSummary,
        ...cleanExtraSettings,
        client_info: {
          ...clientInfo,
          client_id: resolvedClientId,
        },
        client_id: resolvedClientId,
        ...(mergedShared ? { shared_with: mergedShared } : {}),
        ...(isStaffRateLocked ? {} : { quotation_items: items }),
        body_items: bodyItems,
        quotation_mode: cleanExtraSettings.quotation_mode || savedBaseSummary.quotation_mode || linkedClient?.default_quotation_mode || quotationMode,
        extra_amount: isAdminOrOwner && cleanExtraSettings.extra_amount !== undefined ? cleanExtraSettings.extra_amount : (savedBaseSummary.extra_amount ?? extraAmount),
        ...(!isStaffRateLocked && sets ? { quotation_sets: sets } : {}),
        ...(isManualAdminSave ? { beforeGst: manualBeforeGst, gst: manualGstVal, sales: manualSalesTotal } : {}),
        ...(savedBaseSummary.systems
          ? {
              systems: !isStaffRateLocked && Array.isArray(sets) && sets.length > 0 && savedBaseSummary.systems.length === sets.length
                ? savedBaseSummary.systems.map((sys: any, sIdx: number) => {
                    const matched = sets[sIdx] as any
                    return matched?.manual_goods_mode
                      ? { ...sys, manual_goods_mode: true, manual_goods_rows: matched.manual_goods_rows, bay: 0 }
                      : sys
                  })
                : savedBaseSummary.systems,
            }
          : {}),
        ...(savedBaseSummary.profit_pct !== undefined ? { profit_pct: savedBaseSummary.profit_pct } : {}),
        ...(savedBaseSummary.discount_pct !== undefined ? { discount_pct: savedBaseSummary.discount_pct } : {}),
        ...(pdfAuditChanges.length > 0 ? { changes: pdfAuditChanges } : {}),
      }
      const savedTotal = isManualAdminSave ? manualSalesTotal : Number(project.total ?? savedBaseSummary.sales ?? 0)
      const updatedProject: Project = {
        ...project,
        inputs: savedInputsNext,
        total: savedTotal,
        summary: updatedSummary,
      }
      try {
        await api.projectUpdate(
          session.token,
          project.id,
          project.name,
          project.status,
          savedInputsNext,
          project.formula_overrides || {},
          savedTotal,
          updatedSummary,
          pdfAuditNote,
        )
        toast(isStaffRateLocked ? 'Quotation PDF info saved (commercial rates remain locked)' : 'Quotation PDF details saved (unsaved calculator changes kept local until Save is clicked)')
        if (onProjectUpdated) {
          onProjectUpdated(updatedProject)
        }
      } catch (err) {
        toast((err as Error).message, 'err')
        throw err
      }
      return
    }

    const nextOverrides = { ...overrides }
    if (isAdminOrOwner && cleanExtraSettings?.__profit_pct !== undefined) {
      nextOverrides['__profit_pct'] = cleanExtraSettings.__profit_pct
    }
    if (cleanExtraSettings?.include_installation !== undefined) {
      nextOverrides['__include_installation'] = cleanExtraSettings.include_installation ? 1 : 0
    }
    if (isAdminOrOwner && cleanExtraSettings?.special_discount !== undefined) {
      nextOverrides['__special_discount'] = cleanExtraSettings.special_discount ? 1 : 0
    }
    if (isAdminOrOwner && cleanExtraSettings?.extra_amount !== undefined) {
      nextOverrides['__extra_amount'] = cleanExtraSettings.extra_amount
    }
    setOverrides(nextOverrides)

    if (extraSettings?.quotation_mode === 'set_wise' || extraSettings?.quotation_mode === 'unit_wise') {
      setQuotationMode(extraSettings.quotation_mode)
    }

    const finalCleanOverrides = cleanOverrides(wb, nextOverrides)
    const effectiveSets = (sets && Array.isArray(sets) && sets.length > 0) ? sets : null
    const updatedSystemsList = effectiveSets
      ? effectiveSets.map((matchSet, i) => {
          const origIdx = systems.findIndex((s) => String(s.id) === String(matchSet.id))
          const resolvedIdx = origIdx >= 0 ? origIdx : i
          const sys = systems[resolvedIdx] || systems[0]
          const isCur = resolvedIdx === activeSystemIdx
          return {
            ...sys,
            id: matchSet.id || sys?.id || String(i + 1),
            name: matchSet.system_title || sys?.name || `SYSTEM ${String.fromCharCode(65 + i)}`,
            quantity: matchSet.quantity || sys?.quantity || 1,
            unit: matchSet.unit || sys?.unit || 'SET',
            bay: matchSet.bay !== undefined ? matchSet.bay : (matchSet.bay_count !== undefined ? matchSet.bay_count : sys?.bay),
            ...(matchSet.manual_goods_mode !== undefined ? { manual_goods_mode: Boolean(matchSet.manual_goods_mode) } : {}),
            ...(Array.isArray(matchSet.manual_goods_rows) ? { manual_goods_rows: matchSet.manual_goods_rows } : {}),
            overrides: isCur ? finalCleanOverrides : (sys?.overrides || {}),
            ...(cleanExtraSettings?.include_installation !== undefined ? { includeInstallation: Boolean(cleanExtraSettings.include_installation) } : {}),
            ...(isAdminOrOwner && cleanExtraSettings?.__profit_pct !== undefined ? { profitPct: Number(cleanExtraSettings.__profit_pct) } : {}),
            extraAmount: isCur
              ? (extraSettings?.extra_amount !== undefined ? extraSettings.extra_amount : extraAmount)
              : (sys?.extraAmount ?? 0),
          }
        })
      : systems.map((sys, i) => {
          const isCur = i === activeSystemIdx
          return {
            ...sys,
            overrides: isCur ? finalCleanOverrides : (sys.overrides || {}),
            ...(cleanExtraSettings?.include_installation !== undefined ? { includeInstallation: Boolean(cleanExtraSettings.include_installation) } : {}),
            ...(isAdminOrOwner && cleanExtraSettings?.__profit_pct !== undefined ? { profitPct: Number(cleanExtraSettings.__profit_pct) } : {}),
            extraAmount: isCur
              ? (extraSettings?.extra_amount !== undefined ? extraSettings.extra_amount : extraAmount)
              : (sys.extraAmount ?? 0),
          }
        })

    const activeSysId = systems[activeSystemIdx]?.id
    setSystems(updatedSystemsList)
    if (activeSysId) {
      const nextActiveIdx = updatedSystemsList.findIndex((s) => String(s.id) === String(activeSysId))
      if (nextActiveIdx >= 0 && nextActiveIdx !== activeSystemIdx) {
        setActiveSystemIdx(nextActiveIdx)
      }
    }

    const isManualNonDirtySave = Boolean(
      cleanExtraSettings?.manual_goods_mode &&
      Array.isArray(cleanExtraSettings?.manual_goods_rows),
    )
    const manualSubClean = isManualNonDirtySave
      ? cleanExtraSettings.manual_goods_rows.reduce(
          (a: number, r: any) => a + Math.max(0, Number(r.quantity) || 0) * Math.max(0, Number(r.rate) || 0),
          0,
        ) * (1 - (Number(discountPct) || 0) / 100)
      : 0
    const effSpecDiscSave = isAdminOrOwner
      ? (cleanExtraSettings?.special_discount !== undefined ? Boolean(cleanExtraSettings.special_discount) : specialDiscount)
      : false
    const manualGstClean = (isManualNonDirtySave && !effSpecDiscSave) ? manualSubClean * 0.18 : 0
    const setsSumBeforeGst = effectiveSets
      ? effectiveSets.reduce((acc, s) => acc + (Number(s?.amount) || 0), 0)
      : 0
    const nonManualBeforeGst = setsSumBeforeGst > 0
      ? setsSumBeforeGst
      : Number(allSystemsTotals.beforeGst || (summary.beforeGst * activeSysQty) || 0)
    const nonManualGst = effSpecDiscSave ? 0 : nonManualBeforeGst * 0.18
    const finalSales = isManualNonDirtySave
      ? Math.round(manualSubClean + manualGstClean)
      : Math.round(nonManualBeforeGst + nonManualGst)
    const hasCommercialPdfUpdate = Boolean(
      isAdminOrOwner && (
        cleanExtraSettings?.special_discount !== undefined ||
        cleanExtraSettings?.extra_amount !== undefined ||
        cleanExtraSettings?.__profit_pct !== undefined ||
        cleanExtraSettings?.include_installation !== undefined
      ),
    )
    if (hasCommercialPdfUpdate) {
      setServerQuote(null)
    }

    const targetClientId = clientInfo.client_id || project.summary?.client_id || (project as any).client_id || ''
    const linkedClientFull = targetClientId ? getSavedClients(org.id).find((c) => c.id === targetClientId) : undefined
    const mergedSharedFull = linkedClientFull?.shared_with?.length
      ? mergeClientSharedWith(linkedClientFull.shared_with, project.summary?.shared_with)
      : project.summary?.shared_with

    const updatedSummary = {
      ...project.summary,
      client_info: {
        ...clientInfo,
        client_id: targetClientId,
      },
      client_id: targetClientId,
      ...(mergedSharedFull ? { shared_with: mergedSharedFull } : {}),
      quotation_items: items,
      body_items: bodyItems,
      quotation_mode: cleanExtraSettings.quotation_mode || quotationMode,
      extra_amount: cleanExtraSettings.extra_amount !== undefined ? cleanExtraSettings.extra_amount : extraAmount,
      extraAmount: cleanExtraSettings.extra_amount !== undefined ? cleanExtraSettings.extra_amount : extraAmount,
      ...(cleanExtraSettings.include_installation !== undefined ? { includeInstallation: Boolean(cleanExtraSettings.include_installation) } : {}),
      ...(isAdminOrOwner && cleanExtraSettings.__profit_pct !== undefined ? { profit_pct: Number(cleanExtraSettings.__profit_pct), profitPct: Number(cleanExtraSettings.__profit_pct) } : {}),
      systems: updatedSystemsList,
      ...(sets ? { quotation_sets: sets } : {}),
      ...cleanExtraSettings,
      ...(hasCommercialPdfUpdate && !isManualNonDirtySave
        ? {
            beforeGst: updatedSystemsList.length <= 1 ? (nonManualBeforeGst / Math.max(1, updatedSystemsList[0]?.quantity || 1)) : (project.summary?.beforeGst ?? nonManualBeforeGst),
            gst: nonManualGst,
            sales: finalSales,
          }
        : {}),
      ...(isManualNonDirtySave ? { beforeGst: manualSubClean, gst: manualGstClean, sales: finalSales } : {}),
      ...(pdfAuditChanges.length > 0 ? { changes: pdfAuditChanges } : {}),
    }

    const primaryInputsForUpdate = cleanOverrides(wb, updatedSystemsList[0]?.overrides || finalCleanOverrides)
    const primaryFOForUpdate = updatedSystemsList[0]?.formulaOverrides || formulaOverrides

    const updatedProject: Project = {
      ...project,
      inputs: primaryInputsForUpdate,
      formula_overrides: primaryFOForUpdate,
      total: finalSales,
      summary: updatedSummary,
      updated_at: new Date().toISOString(),
    }

    setBaseline(
      computeProjectSnapshot(
        name,
        status,
        extraSettings?.quotation_mode || quotationMode,
        updatedSystemsList,
        activeSystemIdx,
        finalCleanOverrides,
        formulaOverrides,
        extraSettings?.extra_amount !== undefined ? extraSettings.extra_amount : extraAmount,
        includeInstallation,
        wb,
      ),
    )

    // Save directly to Supabase server FIRST to guarantee persistence across reopen
    try {
      await api.projectUpdate(
        session.token,
        project.id,
        name,
        status,
        primaryInputsForUpdate,
        primaryFOForUpdate,
        finalSales,
        updatedSummary,
        pdfAuditNote,
      )
      toast('Quotation changes saved successfully!')
      if (onProjectUpdated) {
        onProjectUpdated(updatedProject)
      }
    } catch (err) {
      toast((err as Error).message, 'err')
      throw err
    }
  }



  const handleCreateRevisionOrCopy = async (targetName: string) => {
    const cleanTarget = targetName.trim()
    if (!cleanTarget) return
    if (dirty) {
      const ok = await save()
      if (!ok) return
    }
    const savedSnap = dirty ? lastSavedProjPayloadRef.current : null
    const liveCleanedOverrides = cleanOverrides(wb, overrides)
    const liveSystems = savedSnap?.summary?.systems || getEffectiveSystems(overrides, formulaOverrides)
    const primaryInputs = cleanOverrides(wb, liveSystems[0]?.overrides || savedSnap?.inputs || liveCleanedOverrides)
    const primaryFO = liveSystems[0]?.formulaOverrides || savedSnap?.formula_overrides || formulaOverrides
    const primarySummary = savedSnap?.summary || {
      ...project.summary,
      ...(activeSystemIdx === 0 ? summary : (liveSystems[0]?.summary || summary)),
      systems: liveSystems,
      quotation_sets: compiledSets,
      quotation_mode: project.summary?.quotation_mode === 'unit_breakdown' ? 'unit_breakdown' : quotationMode,
      extra_amount: extraAmount,
      include_installation: includeInstallation,
      profit_pct: profitPct,
      discount_pct: discountPct,
    }
    const liveSummary = buildRevisionSummary(primarySummary, cleanTarget)
    onSaveAsCopy(cleanTarget, {
      inputs: primaryInputs,
      formula_overrides: primaryFO,
      total: savedSnap?.total ?? (allSystemsTotals.sales || (summary.sales * Math.max(1, activeSysQty))),
      summary: liveSummary,
    })
  }



  // Handle Ctrl/Cmd + S and Ctrl/Cmd + P

  useEffect(() => {

    const h = (e: KeyboardEvent) => {

      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') {

        e.preventDefault()

        save()

      } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'p') {

        e.preventDefault()

        setShowOfficialQuotation(true)

      } else if (e.key === '/') {
        const activeEl = document.activeElement
        const tag = activeEl?.tagName?.toLowerCase()
        const isEditable = tag === 'input' || tag === 'textarea' || (activeEl as HTMLElement)?.isContentEditable
        if (!isEditable) {
          e.preventDefault()
          if (bayInputRef.current) {
            bayInputRef.current.scrollIntoView({ behavior: 'smooth', block: 'center' })
            bayInputRef.current.focus()
            bayInputRef.current.select()
          }
        }
      }

    }

    window.addEventListener('keydown', h)

    return () => window.removeEventListener('keydown', h)

  })



  // Prevent leaving with unsaved work

  useEffect(() => {

    const h = (e: BeforeUnloadEvent) => {

      if (effectiveDirty) {

        e.preventDefault()

        e.returnValue = ''

      }

    }

    window.addEventListener('beforeunload', h)

    return () => window.removeEventListener('beforeunload', h)

  }, [effectiveDirty])

  useEffect(() => {
    onDirtyChange?.(effectiveDirty)
  }, [effectiveDirty, onDirtyChange])

  useEffect(() => {
    if (saveTriggerRef) {
      saveTriggerRef.current = async () => {
        try {
          return await save()
        } catch {
          return false
        }
      }
    }
    return () => {
      if (saveTriggerRef) saveTriggerRef.current = null
    }
  }, [saveTriggerRef, save])

  const handleNavigateToSheets = () => {
    if (effectiveDirty) {
      toast('Please save your changes first', 'err')
      setPendingLeaveAction(() => () => onNavigateToSheets(activeSystemIdx))
      setShowUnsavedLeaveModal(true)
      return
    }
    onNavigateToSheets(activeSystemIdx)
  }

  const handleDownloadActualExcel = async () => {
    if (effectiveDirty) {
      toast('Quotation has unsaved changes. Save first before downloading Excel.', 'err')
      setUnsavedDownloadAction('Download Actual Excel (.xlsx)')
      return
    }
    if (serverCalculating) {
      toast('Calculating latest rates from server. Please wait a moment before downloading…', 'err')
      return
    }
    if (!calcIntegrity.valid) {
      toast(`Calculation check failed: ${calcIntegrity.summaryText}`, 'err')
      return
    }
    if (!summary?.sales || summary.sales <= 0) {
      toast('Please enter valid system specifications and wait for calculations before downloading.', 'err')
      return
    }
    try {
      toast('Generating Actual Quotation Excel workbook…', 'ok')
      const { exportWorkbookToXLSX, exportMultiSystemWorkbookToXLSX } = await import('../../lib/excelExport')
      let targetWb = wb
      const hasNamedConstants = targetWb && Object.keys(targetWb.getNamedConstants()).length > 0
      if ((!targetWb || targetWb.sheets.size <= 1 || !hasNamedConstants) && session?.token && org?.id) {
        try {
          const res = await api.getFullWorksheets(session.token, org.id)
          if (res?.actual_workbook) {
            targetWb = new Workbook(res.actual_workbook, res.named_constants)
          }
        } catch {}
      }

      const wbToExport = targetWb || activeWb
      if (wbToExport) {
        const tplDefs = project.template_snapshot?.definition
          ? extractTemplateDefaults(project.template_snapshot.definition)
          : wb.getTemplateDefaults()
        const tplFormulas = project.template_snapshot?.definition
          ? extractTemplateFormulaOverrides(project.template_snapshot.definition)
          : {}
        if (Object.keys(tplDefs).length > 0) {
          wbToExport.setTemplateDefaults(tplDefs)
        }
        const mergedActiveFormulas = { ...tplFormulas, ...formulaOverrides }
        wbToExport.setFormulaOverrides(mergedActiveFormulas)

        const qtnNoStr = project.summary?.client_info?.qtn_no || ''
        const clientNameStr = project.summary?.client_info?.client_name || ''
        const qtnTitle = (qtnNoStr || name || project.name || 'Quotation').replace(/[/\\?%*:|"<>]/g, '_')
        const projectTransport = (overrides['Total cal!N24'] !== undefined ? Number(overrides['Total cal!N24']) : (wb.num('Total cal', 'N24') || 0))
        const projectAccommodation = (overrides['Total cal!N25'] !== undefined ? Number(overrides['Total cal!N25']) : (wb.num('Total cal', 'N25') || 0))
        const effProfitPct = profitPct !== undefined ? profitPct : (Number(wbToExport.value('Total cal', 25, 2)) || 25)
        const effDiscountPct = discountPct !== undefined ? discountPct : 0

        if (systems.length > 1) {
          const entries: MultiSystemExcelEntry[] = systems.map((sys, idx) => {
            const compiled = compiledSets[idx]
            const sysQty = Math.max(1, Number(sys.quantity) || 1)
            const isCurrent = idx === activeSystemIdx
            const sysOv = { ...(compiled?.overrides || sys.overrides || {}), ...(isCurrent ? overrides : {}) }
            const sysIncInst = compiled?.includeInstallation ?? sys.includeInstallation ?? includeInstallation
            const sysExtra = compiled?.extraAmount ?? (isCurrent ? extraAmount : Number(sys.extraAmount ?? sysOv['__extra_amount'] ?? 0))

            const sysInfo = systemBreakdowns[idx] || calculateSystemBodies(sys, sysOv, wb, isCurrent, summary?.bodies)
            const sysTotalBodies = sysInfo.singleSetBodies * sysQty
            const { allocatedTransport, allocatedAccommodation } = calculateAllocatedLogistics(
              projectTransport,
              projectAccommodation,
              sysTotalBodies,
              totalCombinedBodies,
              true,
            )

            sysOv['Total cal!N24'] = allocatedTransport
            sysOv['Total cal!N25'] = allocatedAccommodation
            sysOv['__profit_pct'] = effProfitPct
            sysOv['Total cal!C26'] = effProfitPct
            sysOv['__discount_pct'] = effDiscountPct
            sysOv['__extra_amount'] = sysExtra
            sysOv['__include_installation'] = sysIncInst ? 1 : 0

            const entryFormulaOverrides = { ...tplFormulas, ...(isCurrent ? formulaOverrides : (sys.formulaOverrides || {})) }
            let sysSum = compiled?.summary
            if (!sysSum || !isCurrent) {
              const perSetTrans = Math.round(allocatedTransport / sysQty)
              const perSetAcc = Math.round(allocatedAccommodation / sysQty)
              const wbPerSetOv = { ...sysOv, 'Total cal!N24': perSetTrans, 'Total cal!N25': perSetAcc }
              wbToExport.setFormulaOverrides(entryFormulaOverrides)
              wbToExport.setOverrides(wbPerSetOv)
              sysSum = summarize(wbToExport, effProfitPct, effDiscountPct, sysIncInst, sysExtra, specialDiscount)
            }
            const sysBeforeGst = compiled?.amount || Math.round((sysSum?.beforeGst || 0) * sysQty)
            const sysPreDisc = compiled?.pre_discount_amount || Math.round((sysSum?.subtotalWithProfit || sysSum?.beforeGst || 0) * sysQty)
            const sysProfitAmt = Math.round((sysSum?.profitAmount ?? ((sysSum?.beforeGst || 0) - (sysSum?.costBase || 0))) * sysQty)

            return {
              name: sys.name || `SYSTEM ${String.fromCharCode(65 + idx)}`,
              bay: compiled?.bay || sys.bay || 3,
              setsQty: sysQty,
              overrides: sysOv,
              formulaOverrides: entryFormulaOverrides,
              profitPct: effProfitPct,
              discountPct: effDiscountPct,
              includeInstallation: sysIncInst,
              extraAmount: sysExtra,
              allocatedTransport,
              allocatedAccommodation,
              subtotalBeforeGst: sysBeforeGst,
              preDiscountTotal: sysPreDisc,
              profitAmount: sysProfitAmt,
              summary: sysSum,
            }
          })

          const fileName = `${qtnTitle}_All_Systems_Quotation_Actual.xlsx`
          exportMultiSystemWorkbookToXLSX(wbToExport, entries, fileName, {
            title: name || project.name || 'Quotation',
            clientName: clientNameStr,
            qtnNo: qtnNoStr,
            isActual: true,
            profitPct: effProfitPct,
            discountPct: effDiscountPct,
            includeInstallation,
            specialDiscount,
          })
          if (wbToExport === wb) {
            wb.setOverrides(overrides)
            wb.setFormulaOverrides({ ...templateFormulaOverrides, ...formulaOverrides })
          }
          api.logDownloadActivity(session?.token, org?.id, {
            kind: 'excel',
            what: 'All-Systems Actual Quotation Excel (.xlsx)',
            fileName,
            projectId: project.id,
            projectName: name || project.name,
            buyerName: project.summary?.client_info?.buyer_name || clientNameStr || undefined,
            qtnNo: qtnNoStr || undefined,
            total: allSystemsTotals.sales || summary.sales,
            excelType: 'actual',
            systemName: `All ${systems.length} Systems`,
            source: 'calculator',
          })
          toast('Consolidated Multi-System Actual Excel downloaded successfully!', 'ok')
        } else {
          // Apply actual quotation inputs & formula overrides
          const actInputs = { ...(systems[activeSystemIdx]?.overrides || {}), ...overrides }
          const actCleaned = { ...actInputs }

          const activeSysInfo = systemBreakdowns[activeSystemIdx] || calculateSystemBodies(systems[activeSystemIdx], overrides, wb, true, summary?.bodies)
          const activeSingleSetBodies = (summary?.bodies && summary.bodies > 0)
            ? summary.bodies
            : activeSysInfo.singleSetBodies
          const activeSysTotalBodies = activeSingleSetBodies * (activeSysQty > 0 ? activeSysQty : 1)

          const { allocatedTransport: allocatedSysTransport, allocatedAccommodation: allocatedSysAccommodation } = calculateAllocatedLogistics(
            projectTransport,
            projectAccommodation,
            activeSysTotalBodies,
            totalCombinedBodies,
            false,
          )

          actCleaned['Total cal!N24'] = allocatedSysTransport
          actCleaned['Total cal!N25'] = allocatedSysAccommodation

          // Ensure profit margin and discount are synchronized
          actCleaned['__profit_pct'] = effProfitPct
          actCleaned['Total cal!C26'] = effProfitPct
          actCleaned['__discount_pct'] = effDiscountPct
          actCleaned['__extra_amount'] = extraAmount
          actCleaned['__include_installation'] = includeInstallation ? 1 : 0

          wbToExport.setOverrides(actCleaned)
          wbToExport.setFormulaOverrides(mergedActiveFormulas)

          const activeSysName = (systems[activeSystemIdx]?.name || 'System').replace(/\s+/g, '_')
          const fileName = `${qtnTitle}_${activeSysName}_Quotation_Actual.xlsx`

          const activeSysBeforeGst = compiledSets[activeSystemIdx]?.amount || Math.round(summary.beforeGst * activeSysQty)
          const effQtyMult = Math.max(1, activeSysQty || 1)
          const activeProfitAmount = Math.round(
            summary.profitAmount !== undefined
              ? summary.profitAmount * effQtyMult
              : ((summary.beforeGst - (summary.costBase || 0)) * effQtyMult),
          )

          const modelSummaryText = (summary?.models || [])
            .filter((m) => m.qty > 0)
            .map((m) => `${m.qty} ${m.code}`)
            .join(' + ')

          exportWorkbookToXLSX(wbToExport, fileName, undefined, {
            setsQty: activeSysQty,
            subtotalBeforeGst: activeSysBeforeGst,
            sysTransport: allocatedSysTransport,
            sysAccommodation: allocatedSysAccommodation,
            modelSummaryStr: modelSummaryText || undefined,
            isActual: true,
            profitAmount: activeProfitAmount,
            profitPct: effProfitPct,
            discountPct: effDiscountPct,
            includeInstallation,
            specialDiscount,
            extraAmount,
          })
          if (wbToExport === wb) {
            wb.setOverrides(overrides)
            wb.setFormulaOverrides({ ...templateFormulaOverrides, ...formulaOverrides })
          }
          api.logDownloadActivity(session?.token, org?.id, {
            kind: 'excel',
            what: 'Actual Quotation Excel (.xlsx)',
            fileName,
            projectId: project.id,
            projectName: name || project.name,
            buyerName: project.summary?.client_info?.buyer_name || clientNameStr || undefined,
            qtnNo: qtnNoStr || undefined,
            total: activeSysSales,
            excelType: 'actual',
            systemName: systems[activeSystemIdx]?.name || 'SYSTEM A',
            source: 'calculator',
          })
          toast('Actual Quotation Excel spreadsheet downloaded successfully!', 'ok')
        }
      }
    } catch (e: any) {
      toast(`Export failed: ${e?.message || 'Error creating Excel file'}`, 'err')
    }
  }

  const handleDownloadC2CExcel = async () => {
    if (effectiveDirty) {
      toast('Quotation has unsaved changes. Save first before downloading C2C Excel.', 'err')
      setUnsavedDownloadAction('Download Cut-to-Cut (C2C) Excel (.xlsx)')
      return
    }
    if (serverCalculating) {
      toast('Calculating latest rates from server. Please wait a moment before downloading…', 'err')
      return
    }
    if (!calcIntegrity.valid) {
      toast(`Calculation check failed: ${calcIntegrity.summaryText}`, 'err')
      return
    }
    if (!summary?.sales || summary.sales <= 0) {
      toast('Please enter valid system specifications and wait for calculations before downloading.', 'err')
      return
    }
    try {
      toast('Generating Cut-to-Cut Excel workbook…', 'ok')
      const { exportWorkbookToXLSX, exportMultiSystemWorkbookToXLSX } = await import('../../lib/excelExport')
      let targetWb = c2cWb
      const hasNamedConstants = targetWb && Object.keys(targetWb.getNamedConstants()).length > 0
      if ((!targetWb || targetWb.sheets.size <= 1 || !hasNamedConstants) && session?.token && org?.id) {
        try {
          const res = await api.getFullWorksheets(session.token, org.id)
          if (res?.c2c_workbook) {
            targetWb = new Workbook(res.c2c_workbook, res.named_constants)
          }
        } catch {}
      }

      const wbToExport = targetWb || activeWb
      if (wbToExport) {
        const tplDefs = project.template_snapshot?.definition
          ? extractTemplateDefaults(project.template_snapshot.definition)
          : wb.getTemplateDefaults()
        const tplFormulas = project.template_snapshot?.definition
          ? extractTemplateFormulaOverrides(project.template_snapshot.definition)
          : {}
        const c2cTplDefs = project.template_snapshot?.definition
          ? extractC2CTemplateDefaults(project.template_snapshot.definition)
          : c2cTemplateDefaultsMap
        const c2cTplFormulas = project.template_snapshot?.definition
          ? extractC2CTemplateFormulaOverrides(project.template_snapshot.definition)
          : c2cTemplateFormulaOverrides
        if (Object.keys(tplDefs).length > 0 || Object.keys(c2cTplDefs).length > 0) {
          wbToExport.setTemplateDefaults(filterCutToCutTemplateDefaults(tplDefs, c2cTplDefs))
        }

        const qtnNoStr = project.summary?.client_info?.qtn_no || ''
        const clientNameStr = project.summary?.client_info?.client_name || ''
        const qtnTitle = (qtnNoStr || name || project.name || 'Quotation').replace(/[/\\?%*:|"<>]/g, '_')
        const projectTransport = (overrides['Total cal!N24'] !== undefined ? Number(overrides['Total cal!N24']) : (wb.num('Total cal', 'N24') || 0))
        const projectAccommodation = (overrides['Total cal!N25'] !== undefined ? Number(overrides['Total cal!N25']) : (wb.num('Total cal', 'N25') || 0))
        const effProfitPct = profitPct !== undefined ? profitPct : (Number(wbToExport.value('Total cal', 25, 2)) || 25)
        const effDiscountPct = discountPct !== undefined ? discountPct : 0

        if (systems.length > 1) {
          const prevOv = wbToExport.getOverrides()
          const prevFO = wbToExport.getFormulaOverrides()

          const entries: MultiSystemExcelEntry[] = systems.map((sys, idx) => {
            const compiled = compiledSets[idx]
            const sysQty = Math.max(1, Number(sys.quantity) || 1)
            const isCurrent = idx === activeSystemIdx
            const actInputs = isCurrent ? { ...(sys.overrides || {}), ...overrides } : { ...(compiled?.overrides || sys.overrides || {}) }
            const sysCustomC2C = isCurrent
              ? { ...(project.summary?.c2c_overrides || {}), ...(sys.c2c_overrides || {}) }
              : (sys.c2c_overrides || {})
            const sysCustomC2CFO = isCurrent
              ? { ...(project.summary?.c2c_formula_overrides || {}), ...(sys.c2c_formula_overrides || {}) }
              : (sys.c2c_formula_overrides || {})
            const sysIncInst = compiled?.includeInstallation ?? sys.includeInstallation ?? includeInstallation
            const sysExtra = compiled?.extraAmount ?? (isCurrent ? extraAmount : Number(sys.extraAmount ?? actInputs['__extra_amount'] ?? 0))

            const c2cOv: Overrides = { ...filterCutToCutOverrides(actInputs, c2cTplDefs), ...sysCustomC2C }
            const sysInfo = systemBreakdowns[idx] || calculateSystemBodies(sys, actInputs, wb, isCurrent, summary?.bodies)
            const sysTotalBodies = sysInfo.singleSetBodies * sysQty
            const { allocatedTransport, allocatedAccommodation } = calculateAllocatedLogistics(
              projectTransport,
              projectAccommodation,
              sysTotalBodies,
              totalCombinedBodies,
              true,
            )

            c2cOv['Total cal!N24'] = allocatedTransport
            c2cOv['Total cal!N25'] = allocatedAccommodation
            c2cOv['__profit_pct'] = effProfitPct
            c2cOv['Total cal!C26'] = effProfitPct
            c2cOv['__discount_pct'] = effDiscountPct
            c2cOv['__extra_amount'] = sysExtra
            c2cOv['__include_installation'] = sysIncInst ? 1 : 0

            const c2cFO = { ...tplFormulas, ...c2cTplFormulas, ...(isCurrent ? formulaOverrides : (sys.formulaOverrides || {})), ...sysCustomC2CFO }
            wbToExport.setFormulaOverrides(c2cFO)
            wbToExport.setOverrides(c2cOv)
            const c2cSum = summarize(wbToExport, effProfitPct, effDiscountPct, sysIncInst, sysExtra, specialDiscount)

            const sysBeforeGst = compiled?.amount || Math.round((compiled?.summary?.beforeGst || summary.beforeGst) * sysQty)
            const sysPreDisc = compiled?.pre_discount_amount || Math.round((compiled?.summary?.subtotalWithProfit || summary.beforeGst) * sysQty)
            const c2cBaseExclLogistics = Math.max(0, (c2cSum.costBase || 0) - allocatedTransport - allocatedAccommodation)
            const c2cCostBaseAllSets = (c2cBaseExclLogistics * sysQty) + allocatedTransport + allocatedAccommodation
            const c2cMetrics = calculateC2CAnalysis(
              sysBeforeGst,
              c2cCostBaseAllSets,
              (c2cSum.labourSubtotal || 0) * sysQty,
              (c2cSum.totalWeight || 0) * sysQty,
            )

            return {
              name: sys.name || `SYSTEM ${String.fromCharCode(65 + idx)}`,
              bay: compiled?.bay || sys.bay || 3,
              setsQty: sysQty,
              overrides: c2cOv,
              formulaOverrides: c2cFO,
              profitPct: effProfitPct,
              discountPct: effDiscountPct,
              includeInstallation: sysIncInst,
              extraAmount: sysExtra,
              allocatedTransport,
              allocatedAccommodation,
              subtotalBeforeGst: sysBeforeGst,
              preDiscountTotal: sysPreDisc,
              profitAmount: c2cMetrics.profit,
              summary: c2cSum,
              c2cData: {
                profit: c2cMetrics.profit,
                total: c2cMetrics.total,
                ratio: c2cMetrics.ratio,
                costBase: c2cSum.costBase,
                labour: c2cSum.labourSubtotal,
                steelWeight: c2cSum.totalWeight,
                subtotalBeforeGst: sysBeforeGst,
                setsQty: sysQty,
                sysTransport: allocatedTransport,
                sysAccommodation: allocatedAccommodation,
              },
            }
          })

          wbToExport.setOverrides(prevOv)
          wbToExport.setFormulaOverrides(prevFO)

          const fileName = `${qtnTitle}_All_Systems_Cut_to_Cut_Analysis.xlsx`
          exportMultiSystemWorkbookToXLSX(wbToExport, entries, fileName, {
            title: name || project.name || 'Quotation',
            clientName: clientNameStr,
            qtnNo: qtnNoStr,
            isActual: false,
            profitPct: effProfitPct,
            discountPct: effDiscountPct,
            includeInstallation,
            specialDiscount,
          })
          api.logDownloadActivity(session?.token, org?.id, {
            kind: 'excel',
            what: 'All-Systems Cut-to-Cut (C2C) Excel (.xlsx)',
            fileName,
            projectId: project.id,
            projectName: name || project.name,
            buyerName: project.summary?.client_info?.buyer_name || clientNameStr || undefined,
            qtnNo: qtnNoStr || undefined,
            total: allSystemsTotals.sales || summary.sales,
            excelType: 'c2c',
            systemName: `All ${systems.length} Systems`,
            source: 'calculator',
          })
          toast('Consolidated Multi-System Cut-to-Cut Excel downloaded successfully!', 'ok')
        } else {
          // Apply cut-to-cut inputs & formula overrides
          const actInputs = { ...(systems[activeSystemIdx]?.overrides || {}), ...overrides }
          const activeSysC2C = systems[activeSystemIdx]?.c2c_overrides || {}
          const activeSysC2CFormulas = systems[activeSystemIdx]?.c2c_formula_overrides || {}
          const mergedC2COv = { ...(project.summary?.c2c_overrides || {}), ...activeSysC2C }
          const mergedC2CFO = { ...(project.summary?.c2c_formula_overrides || {}), ...activeSysC2CFormulas }
          const c2cInputs = { ...filterCutToCutOverrides(actInputs, c2cTplDefs), ...mergedC2COv }

          const activeSysInfo = systemBreakdowns[activeSystemIdx] || calculateSystemBodies(systems[activeSystemIdx], overrides, wb, true, summary?.bodies)
          const activeSingleSetBodies = (summary?.bodies && summary.bodies > 0)
            ? summary.bodies
            : activeSysInfo.singleSetBodies
          const activeSysTotalBodies = activeSingleSetBodies * (activeSysQty > 0 ? activeSysQty : 1)

          const { allocatedTransport: allocatedSysTransport, allocatedAccommodation: allocatedSysAccommodation } = calculateAllocatedLogistics(
            projectTransport,
            projectAccommodation,
            activeSysTotalBodies,
            totalCombinedBodies,
            false,
          )

          c2cInputs['Total cal!N24'] = allocatedSysTransport
          c2cInputs['Total cal!N25'] = allocatedSysAccommodation
          c2cInputs['__profit_pct'] = effProfitPct
          c2cInputs['Total cal!C26'] = effProfitPct
          c2cInputs['__discount_pct'] = effDiscountPct
          c2cInputs['__extra_amount'] = extraAmount
          c2cInputs['__include_installation'] = includeInstallation ? 1 : 0

          const prevOv = wbToExport.getOverrides()
          const prevFO = wbToExport.getFormulaOverrides()
          wbToExport.setOverrides(c2cInputs)
          wbToExport.setFormulaOverrides({ ...tplFormulas, ...c2cTplFormulas, ...formulaOverrides, ...mergedC2CFO })

          const activeSysName = (systems[activeSystemIdx]?.name || 'System').replace(/\s+/g, '_')
          const fileName = `${qtnTitle}_${activeSysName}_Cut_to_Cut_Analysis.xlsx`

          const activeSysBeforeGst = compiledSets[activeSystemIdx]?.amount || Math.round(summary.beforeGst * activeSysQty)
          const sysC2CProfit = displayC2CProfit
          const sysC2CTotal = displayC2CTotal
          const sysC2CRatio = displayC2CRatio

          const modelSummaryText = (summary?.models || [])
            .filter((m) => m.qty > 0)
            .map((m) => `${m.qty} ${m.code}`)
            .join(' + ')

          const c2cData = {
            profit: sysC2CProfit,
            total: sysC2CTotal,
            ratio: sysC2CRatio,
            costBase: c2cSummary?.costBase,
            labour: c2cSummary?.labourSubtotal,
            steelWeight: c2cSummary?.totalWeight,
            subtotalBeforeGst: activeSysBeforeGst,
            setsQty: activeSysQty,
            sysTransport: allocatedSysTransport,
            sysAccommodation: allocatedSysAccommodation,
          }

          exportWorkbookToXLSX(wbToExport, fileName, c2cData, {
            setsQty: activeSysQty,
            subtotalBeforeGst: activeSysBeforeGst,
            sysTransport: allocatedSysTransport,
            sysAccommodation: allocatedSysAccommodation,
            modelSummaryStr: modelSummaryText || undefined,
            profitPct: effProfitPct,
            discountPct: effDiscountPct,
            includeInstallation,
            specialDiscount,
            extraAmount,
          })
          wbToExport.setOverrides(prevOv)
          wbToExport.setFormulaOverrides(prevFO)
          api.logDownloadActivity(session?.token, org?.id, {
            kind: 'excel',
            what: 'Cut-to-Cut (C2C) Excel (.xlsx)',
            fileName,
            projectId: project.id,
            projectName: name || project.name,
            buyerName: project.summary?.client_info?.buyer_name || clientNameStr || undefined,
            qtnNo: qtnNoStr || undefined,
            total: activeSysSales,
            excelType: 'c2c',
            systemName: systems[activeSystemIdx]?.name || 'SYSTEM A',
            source: 'calculator',
          })
          toast('Cut-to-Cut Excel spreadsheet downloaded successfully!', 'ok')
        }
      }
    } catch (e: any) {
      toast(`Export failed: ${e?.message || 'Error creating Excel file'}`, 'err')
    }
  }



  const hasNewerTemplate = (org.current_template_version || 1) > project.template_version



  // Helper to read current input value

  const getCellVal = (key: string): number => {
    if (key in overrides && overrides[key] !== null && overrides[key] !== undefined) {
      return Number(overrides[key])
    }
    const [sheet, a] = [key.slice(0, key.lastIndexOf('!')), key.slice(key.lastIndexOf('!') + 1)]
    const val = activeWb.num(sheet, a)
    if (!val || val === 0) {
      if (key === 'Total cal!H3') return 90
      if (key === 'Total cal!M3') return 90
      if (key === 'Total cal!B49') return 300
      if (key === 'Total cal!C26') return 25
    }
    return val
  }



  const isApprovedLocked = isWonOrderStatus(status)
  const isSharedLocked = Boolean(project.summary?.shared_locked || project.summary?.locked_after_share || (status as string) === 'shared')
  const isStaffRateLocked = !isAdminOrOwner && isSharedLocked

  const renderGstSummaryRow = (label: string, beforeGstAmount: number, activeGstAmount: number) => (
    <tr style={specialDiscount ? { background: '#fffbeb' } : undefined}>
      <td>
        <div style={{ display: 'flex', alignItems: 'center', gap: 6, flexWrap: 'wrap' }}>
          <span>{label}</span>
          {specialDiscount && (
            <span
              className="chip sm"
              style={{
                background: '#fef2f2',
                color: '#b91c1c',
                borderColor: '#fecaca',
                fontSize: '10.5px',
                fontWeight: 700,
              }}
            >
              GST Not Included (Does not add)
            </span>
          )}
        </div>
      </td>
      <td
        className="r font-mono"
        title={specialDiscount ? '18% GST shown for reference only — not added to Total Quotation Value' : undefined}
      >
        {specialDiscount ? (
          <div>
            <span style={{ textDecoration: 'line-through', color: '#94a3b8' }}>
              {renderLiveVal((beforeGstAmount || 0) * 0.18)}
            </span>
            <span style={{ display: 'block', fontSize: '10px', color: '#b91c1c', fontWeight: 700 }}>
              +₹0 (Not Added)
            </span>
          </div>
        ) : (
          renderLiveVal(activeGstAmount)
        )}
      </td>
    </tr>
  )

  const renderStaffDiscountApprovalBox = () => {
    const liveTargetPct = Math.max(discountPct, summary.discountPct || 0)
    const sameAsReq = discountRequest && Math.abs(Number(discountRequest.requested_pct) - liveTargetPct) < 0.01
    const showPending = discountRequest?.status === 'pending' && (liveTargetPct <= MAX_STAFF_DISCOUNT_PCT || sameAsReq)
    const showApproved = discountRequest?.status === 'approved' && (liveTargetPct <= MAX_STAFF_DISCOUNT_PCT || sameAsReq)
    const showRejected = discountRequest?.status === 'rejected' && (liveTargetPct <= MAX_STAFF_DISCOUNT_PCT || sameAsReq)
    const customReqNum = parseFloat(sharedReqPctInput)
    if (!showPending && !showApproved && !showRejected && liveTargetPct <= MAX_STAFF_DISCOUNT_PCT && !isStaffRateLocked) {
      return null
    }
    return (
      <div style={{ marginTop: '8px', padding: '9px 12px', background: '#fffbeb', border: '1px solid #fde68a', borderRadius: '6px' }}>
        {showPending ? (
          <div style={{ display: 'flex', alignItems: 'center', gap: '8px', color: '#92400e', fontSize: '12px' }}>
            <span>⏳</span>
            <div><strong>Request Sent ({discountRequest!.requested_pct}%)</strong> — Waiting for Owner/Admin approval.</div>
          </div>
        ) : showApproved ? (
          <div style={{ display: 'flex', alignItems: 'center', gap: '8px', color: '#166534', fontSize: '12px' }}>
            <span>✓</span>
            <div><strong>{discountRequest!.requested_pct}% Discount Approved</strong> by @{discountRequest!.decided_by}</div>
          </div>
        ) : showRejected ? (
          <div style={{ display: 'flex', alignItems: 'center', gap: '8px', color: '#991b1b', fontSize: '12px' }}>
            <span>✕</span>
            <div><strong>{discountRequest!.requested_pct}% Discount Declined</strong> by @{discountRequest!.decided_by}.</div>
          </div>
        ) : isStaffRateLocked && !isApprovedLocked ? (
          <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: '8px', flexWrap: 'wrap' }}>
            <span style={{ fontSize: '12px', color: '#92400e' }}>Ask Owner permission for &gt;10% discount:</span>
            <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
              <input
                type="number"
                min={11}
                max={99}
                step={1}
                placeholder="e.g. 15"
                value={sharedReqPctInput}
                onChange={(e) => setSharedReqPctInput(e.target.value)}
                style={{ width: 68, height: 28, padding: '2px 6px', fontSize: 12 }}
              />
              <button
                type="button"
                className="btn primary sm"
                style={{ background: '#d97706', borderColor: '#b45309', fontSize: '12px', padding: '4px 10px' }}
                disabled={isSendingDiscountRequest || isNaN(customReqNum) || customReqNum <= MAX_STAFF_DISCOUNT_PCT || customReqNum >= 100}
                onClick={() => handleSendDiscountRequest(customReqNum)}
              >
                {isSendingDiscountRequest ? 'Sending...' : 'Ask Owner'}
              </button>
            </div>
          </div>
        ) : liveTargetPct > MAX_STAFF_DISCOUNT_PCT ? (
          <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: '8px', flexWrap: 'wrap' }}>
            <div style={{ fontSize: '12px', color: '#92400e' }}>
              ⚠️ <b>{liveTargetPct}%</b> exceeds standard 10% limit.
            </div>
            <button
              type="button"
              className="btn primary sm"
              style={{ background: '#d97706', borderColor: '#b45309', fontSize: '12px', padding: '4px 10px' }}
              onClick={() => handleSendDiscountRequest(liveTargetPct)}
              disabled={isSendingDiscountRequest || isApprovedLocked}
            >
              {isSendingDiscountRequest ? 'Sending Request...' : `Send Request for ${liveTargetPct}% Discount`}
            </button>
          </div>
        ) : null}
      </div>
    )
  }
  const [isEditingMode, setIsEditingMode] = useState<boolean>(() => {
    if (isNewlyCreated && isAdminOrOwner) return true
    if (isNewlyCreated && !isApprovedLocked && !isStaffRateLocked) return true
    try {
      const createdId = sessionStorage.getItem('apollo_just_created_proj_id')
      if (createdId && createdId === project.id && !isApprovedLocked && !isStaffRateLocked) {
        return true
      }
    } catch {}
    return false
  })

  // Enable editing automatically on initial project creation; subsequent visits default to locked until toggled
  useEffect(() => {
    if (isNewlyCreated && isAdminOrOwner) {
      setIsEditingMode(true)
      return
    }
    if (isNewlyCreated && !isApprovedLocked && !isStaffRateLocked) {
      setIsEditingMode(true)
      return
    }
    try {
      const createdId = sessionStorage.getItem('apollo_just_created_proj_id')
      if (createdId && createdId === project.id && !isApprovedLocked && !isStaffRateLocked) {
        setIsEditingMode(true)
        return
      }
    } catch {}
    setIsEditingMode(false)
  }, [project.id, isNewlyCreated, isAdminOrOwner, isApprovedLocked, isStaffRateLocked])

  // Clear creation flag on cleanup so subsequent visits to this project default to disabled
  useEffect(() => {
    return () => {
      try {
        if (!isNewlyCreated && sessionStorage.getItem('apollo_just_created_proj_id') === project.id) {
          sessionStorage.removeItem('apollo_just_created_proj_id')
        }
      } catch {}
    }
  }, [project.id, isNewlyCreated])

  const handleToggleEditing = () => {
    if (isApprovedLocked) {
      toast('This quotation is approved / won and cannot be edited.', 'err')
      return
    }
    if (isStaffRateLocked) {
      toast('🔒 Quotation is locked after sharing. Contact Admin to approve changes.', 'err')
      return
    }
    setIsEditingMode((prev) => !prev)
  }

  const handleToggleSharedLock = async () => {
    if (!isAdminOrOwner) return
    const nextLock = !isSharedLocked
    const nextSummary = { ...project.summary, shared_locked: nextLock, locked_after_share: nextLock }
    try {
      await api.projectUpdate(
        session.token,
        project.id,
        project.name,
        project.status,
        project.inputs,
        project.formula_overrides,
        project.total,
        nextSummary,
        nextLock ? 'Admin locked quotation for staff editing' : 'Admin unlocked quotation for staff editing'
      )
      onProjectUpdated({ ...project, summary: nextSummary })
      toast(nextLock ? 'Quotation locked for staff editing' : 'Quotation unlocked for staff editing')
    } catch (e) {
      toast((e as Error).message, 'err')
    }
  }

  // Render an editable Excel table cell with zero & backspace preservation

  const renderCellInput = (

    key: string,

    step: number = 1,

    min: number = 0,

    unit?: string,

    width?: number,

  ) => {

    const isOverridden = key in overrides && overrides[key] !== null

    const val = getCellVal(key)

    return (

      <CellInput

        key={key}

        cellKey={key}

        val={val}

        step={step}

        min={min}

        unit={unit}

        width={width}

        isOverridden={isOverridden}

        disabled={isApprovedLocked || isStaffRateLocked || !isEditingMode}

        onCommit={setInput}

      />

    )

  }



  // Render a linked / computed cell

  const renderLinkedCell = (val: number | string, formulaBadge: string, hint?: string) => {

    const isNum = typeof val === 'number'

    const displayVal = isNum ? Math.round((val as number) * 100) / 100 : val

    if (!isAdminOrOwner) {

      return (

        <div className="excel-cell-linked plain" title="Calculated specification">

          <span className="excel-linked-val">{displayVal}</span>

        </div>

      )

    }

    return (

      <div className="excel-cell-linked" title={hint ?? `Linked formula: ${formulaBadge}`}>

        <span className="excel-linked-val">{displayVal}</span>

        <span className="excel-linked-badge">{formulaBadge}</span>

      </div>

    )

  }

  // Render a live calculation value with graceful loading state so users don't see stale/hardcoded figures
  const renderLiveVal = (val: number | string | undefined | null, formatter: (n: number) => string = inr2) => {
    if (serverCalculating) {
      return (
        <span
          className="live-calc-pulse"
          title="Calculating live value..."
        >
          —
        </span>
      )
    }
    if (val === undefined || val === null || (typeof val === 'number' && isNaN(val))) {
      return '—'
    }
    return typeof val === 'number' ? formatter(val) : val
  }



  // Small text breakdown for the Body widget: "DFMU: 8 · SFMU: 1 · SFFU: 1"
  const bodyPartsText = (summary?.models || [])
    .filter((m) => m.qty > 0)
    .map((m) => `${m.code}: ${m.qty}`)
    .join(' · ')

  const dfmuModel = (summary?.models || []).find((m) => m.code === 'DFMU')
  const sfmuModel = (summary?.models || []).find((m) => m.code === 'SFMU')
  const sffuModel = (summary?.models || []).find((m) => m.code === 'SFFU')
  const dffuModel = (summary?.models || []).find((m) => m.code === 'DFFU')
  const dfmuDModel = (summary?.models || []).find((m) => m.code === 'DFMU-D')



  const watermarkText = `CONFIDENTIAL · ${org.name.toUpperCase()} · STAFF: ${session.username.toUpperCase()} · REV ${revInfo.currentRev} · ${new Date().toLocaleDateString()}`



  const activeSys = systems[activeSystemIdx]

  const activeSysName = activeSys?.name || `SYSTEM ${String.fromCharCode(65 + activeSystemIdx)}`

  const activeSysUnit = activeSys?.unit || 'SET'

  // Comprehensive Body Calculations for DFMU, SFMU, SFFU, DFFU, DFMU-D
  const bodiesBreakdown = useMemo(() => {
    const activeBreakdown = systemBreakdowns[activeSystemIdx] || calculateSystemBodies(
      activeSys,
      overrides,
      activeWb,
      true,
      summary?.bodies,
    )
    return {
      dfmuBodies: activeBreakdown.dfmuBodies,
      sfmuBodies: activeBreakdown.sfmuBodies,
      sffuBodies: activeBreakdown.sffuBodies,
      dffuBodies: activeBreakdown.dffuBodies,
      dfmudBodies: activeBreakdown.dfmudBodies,
      singleSetBodies: activeBreakdown.singleSetBodies,
      totalBodiesForSets: activeBreakdown.totalBodies,
      activeList: activeBreakdown.models.map((m) => ({ label: m.code, count: m.unitBodies, desc: m.desc })),
      summaryText: activeBreakdown.summaryText,
      tooltipText: activeBreakdown.tooltipText,
    }
  }, [systemBreakdowns, activeSystemIdx, activeSys, overrides, activeWb, summary?.bodies])

  const activeSysTotalBodies = bodiesBreakdown.totalBodiesForSets



  // All Systems Combined Metrics across all systems and quantities

  const allSystemsTotals = useMemo(() => {

    let spTotal = 0

    let trolleyTotal = 0

    let totalWeight = 0

    let weightWithMachine = 0

    let labourSubtotal = 0

    let powderTotal = 0

    let beforeGst = 0
    let costBase = 0

    compiledSets.forEach((s) => {
      const q = Math.max(1, Number(s.quantity) || 1)
      const sum = s.summary || summary
      const sysCostBase = s.breakdown?.totalCostBase || sum.costBase || 0

      spTotal += (sum.steel?.spTotal || 0) * q
      trolleyTotal += (sum.trolley?.total || 0) * q
      totalWeight += (sum.totalWeight || 0) * q
      weightWithMachine += (sum.weightWithMachine || 0) * q
      labourSubtotal += (sum.labourSubtotal || 0) * q
      powderTotal += (sum.powderTotal || 0) * q
      costBase += sysCostBase * q
      beforeGst += (s.amount || Math.round((sum.beforeGst || 0) * q))
    })

    const profitAmount = costBase * (profitPct / 100)
    const subtotalWithProfit = costBase + profitAmount
    const discountAmount = subtotalWithProfit * (discountPct / 100)
    const gst = specialDiscount ? 0 : beforeGst * 0.18
    const sales = Math.round(beforeGst + gst)

    return {
      spTotal,
      trolleyTotal,
      totalWeight,
      weightWithMachine,
      labourSubtotal,
      powderTotal,
      costBase,
      profitAmount,
      subtotalWithProfit,
      discountAmount,
      beforeGst,
      gst,
      sales,
    }
  }, [compiledSets, summary, profitPct, discountPct, specialDiscount])



  // Compute exact Saved vs Unsaved differences whenever dirty
  const liveUnsavedDiffs: ValueChange[] = useMemo(() => {
    if (!effectiveDirty) return []
    const baseProj = savedProjectBaseline || project
    const currentClean = cleanOverrides(wb, overrides)
    const activeSysC2C = systems[activeSystemIdx]?.c2c_overrides || {}
    const activeSysC2CFormulas = systems[activeSystemIdx]?.c2c_formula_overrides || {}
    const mergedC2COv = { ...(project.summary?.c2c_overrides || {}), ...activeSysC2C }
    const mergedC2CFO = { ...(project.summary?.c2c_formula_overrides || {}), ...activeSysC2CFormulas }
    const currentSystems = systems.map((sys, idx) =>
      idx === activeSystemIdx
        ? {
            ...sys,
            overrides: currentClean,
            formulaOverrides,
            includeInstallation,
            extraAmount,
            c2c_overrides: mergedC2COv,
            c2c_formula_overrides: mergedC2CFO,
          }
        : sys,
    )
    const currentTotalSales = Math.round(allSystemsTotals.sales || (summary.sales * Math.max(1, activeSysQty)))
    return detectMultiSystemChanges(
      baseProj,
      {
        name,
        status,
        quotationMode,
        profitPct,
        discountPct,
        includeInstallation,
        extraAmount,
        notes: projectNotes,
        description: projectDescription,
        reminder,
        total: currentTotalSales,
        inputs: currentClean,
        formulaOverrides,
        c2cOverrides: mergedC2COv,
        c2cFormulaOverrides: mergedC2CFO,
        systems: currentSystems,
      },
      wb,
    )
  }, [
    effectiveDirty,
    savedProjectBaseline,
    project,
    wb,
    overrides,
    formulaOverrides,
    systems,
    activeSystemIdx,
    includeInstallation,
    extraAmount,
    allSystemsTotals.sales,
    summary.sales,
    activeSysQty,
    name,
    status,
    quotationMode,
    profitPct,
    discountPct,
    projectNotes,
    projectDescription,
    reminder,
  ])

  // Cut-to-Cut Combined Metrics across all systems (Admin Only)

  const c2cAllSystemsTotals = useMemo(() => {
    if (!isAdminOrOwner || !c2cSummary) return null

    let spTotal = 0
    let trolleyTotal = 0
    let totalWeight = 0
    let weightWithMachine = 0
    let labourSubtotal = 0
    let powderTotal = 0
    let costBase = 0
    let beforeGst = 0
    let sales = 0

    const projectTransport = overrides['Total cal!N24'] !== undefined ? Number(overrides['Total cal!N24']) : (wb.num('Total cal', 'N24') || 0)
    const projectAccommodation = overrides['Total cal!N25'] !== undefined ? Number(overrides['Total cal!N25']) : (wb.num('Total cal', 'N25') || 0)
    const labourPerBody = overrides['Total cal!B49'] !== undefined ? Number(overrides['Total cal!B49']) : (wb.num('Total cal', 'B49') || 300)

    systems.forEach((sys, idx) => {
      const isCurrent = idx === activeSystemIdx
      const q = Math.max(1, Number(sys.quantity) || 1)
      if (isSystemManualMode(sys, isCurrent ? overrides : sys.overrides, project.summary, idx, wb, isCurrent)) {
        const manRows = getSystemManualGoodsRows(sys, project.summary, idx)
        const { totalAfterDisc } = computeManualRowsTotals(manRows, discountPct, q)
        const sysSales = Math.round(totalAfterDisc * (specialDiscount ? 1 : 1.18))
        costBase += totalAfterDisc
        beforeGst += totalAfterDisc
        sales += sysSales
        return
      }

      const targetWb = c2cWb || wb
      const sysCustomC2C = isCurrent
        ? { ...(project.summary?.c2c_overrides || {}), ...(sys.c2c_overrides || {}) }
        : (sys.c2c_overrides || {})
      const sysCustomC2CFO = isCurrent
        ? { ...(project.summary?.c2c_formula_overrides || {}), ...(sys.c2c_formula_overrides || {}) }
        : (sys.c2c_formula_overrides || {})

      const sysOv: Overrides = {
        ...filterCutToCutOverrides(isCurrent ? overrides : (sys.overrides || {}), c2cTemplateDefaultsMap),
        ...sysCustomC2C,
      }
      // In set-wise multi-system mode, Transport and Accommodation are shared project logistics added once at project level
      sysOv['Total cal!N24'] = 0
      sysOv['Total cal!N25'] = 0
      sysOv['Total cal!B49'] = labourPerBody

      const sysExtra = isCurrent
        ? extraAmount
        : (sys.extraAmount !== undefined
          ? Number(sys.extraAmount)
          : (sys.overrides?.['__extra_amount'] !== undefined ? Number(sys.overrides['__extra_amount']) : 0))
      sysOv['__extra_amount'] = sysExtra
      sysOv['__include_installation'] = includeInstallation ? 1 : 0

      if (c2cWb && (Object.keys(templateDefaultsMap).length > 0 || Object.keys(c2cTemplateDefaultsMap).length > 0)) {
        c2cWb.setTemplateDefaults(filterCutToCutTemplateDefaults(templateDefaultsMap, c2cTemplateDefaultsMap))
      }
      targetWb.setFormulaOverrides(
        isCurrent
          ? { ...templateFormulaOverrides, ...c2cTemplateFormulaOverrides, ...formulaOverrides, ...(project.summary?.c2c_formula_overrides || {}) }
          : { ...templateFormulaOverrides, ...c2cTemplateFormulaOverrides, ...(sys.formulaOverrides || {}), ...sysCustomC2CFO },
      )
      targetWb.setOverrides(sysOv)
      const sum = summarize(targetWb, profitPct, discountPct, includeInstallation, sysExtra, specialDiscount)

      // C2C Installation = bodies * labour per body rate entered by user
      const sysBodies = computeSystemTotalBodies(sys, sysOv, targetWb, isCurrent, sum.bodies)
      const sysInstallation = includeInstallation ? (sysBodies * labourPerBody) : 0
      const sysExtraTot = sysExtra * (sum.models?.reduce((a, m) => a + m.qty, 0) || 1)
      const sysCostBase = sum.subtotal + sysInstallation + sysExtraTot

      spTotal += (sum.steel?.spTotal || 0) * q
      trolleyTotal += (sum.trolley?.total || 0) * q
      totalWeight += (sum.totalWeight || 0) * q
      weightWithMachine += (sum.weightWithMachine || 0) * q
      labourSubtotal += (sum.labourSubtotal || 0) * q
      powderTotal += (sum.powderTotal || 0) * q
      costBase += sysCostBase * q
      beforeGst += (sum.beforeGst || 0) * q
      sales += (sum.sales || 0) * q
    })

    // Add single shared project Transport and Accommodation once to total combined C2C cost base
    costBase += projectTransport + projectAccommodation

    // Reset targetWb back to current active system state
    const targetWb = c2cWb || wb
    if (c2cWb && targetWb === c2cWb) {
      targetWb.setFormulaOverrides({ ...templateFormulaOverrides, ...c2cTemplateFormulaOverrides, ...formulaOverrides, ...(project.summary?.c2c_formula_overrides || {}) })
    } else {
      targetWb.setFormulaOverrides({ ...templateFormulaOverrides, ...formulaOverrides })
    }
    targetWb.setOverrides(overrides)



    return {

      spTotal,

      trolleyTotal,

      totalWeight,

      weightWithMachine,

      labourSubtotal,

      powderTotal,

      costBase,

      beforeGst,

      sales: Math.round(sales),

    }

  }, [isAdminOrOwner, c2cSummary, systems, activeSystemIdx, overrides, formulaOverrides, templateDefaultsMap, templateFormulaOverrides, c2cTemplateDefaultsMap, c2cTemplateFormulaOverrides, profitPct, discountPct, includeInstallation, extraAmount, wb, c2cWb, project.summary?.c2c_formula_overrides, project.summary?.c2c_overrides])



  // Cut-to-Cut 3-Line Analysis (Profit, Total, Ratio)

  // Line 1: Profit = Actual Amount with Profit - Cut-to-Cut Pure Cost Base

  // Line 2: Total = Profit + Cut-to-Cut Labour Charges

  // Line 3: Ratio = Total ÷ Cut-to-Cut Steel Weight

  // Single active system C2C metrics
  const singleC2CMetrics = useMemo(() => {
    if (!c2cSummary) return { profit: 0, total: 0, ratio: 0, costBase: 0, labour: 0, steelWeight: 0 }
    return calculateC2CAnalysis(
      summary.beforeGst * activeSysQty,
      c2cSummary.costBase * activeSysQty,
      c2cSummary.labourSubtotal * activeSysQty,
      (c2cSummary.totalWeight || 0) * activeSysQty,
    )
  }, [c2cSummary, summary.beforeGst, activeSysQty])

  const singleC2CProfit = singleC2CMetrics.profit
  const singleC2CTotal = singleC2CMetrics.total
  const singleC2CWeight = singleC2CMetrics.steelWeight
  const singleC2CRatio = singleC2CMetrics.ratio

  // Combined C2C metrics across all systems and quantities
  const allC2CMetrics = useMemo(() => {
    if (!c2cAllSystemsTotals || !allSystemsTotals) return null
    return calculateC2CAnalysis(
      allSystemsTotals.beforeGst,
      c2cAllSystemsTotals.costBase,
      c2cAllSystemsTotals.labourSubtotal,
      c2cAllSystemsTotals.totalWeight,
    )
  }, [c2cAllSystemsTotals, allSystemsTotals])

  const allC2CProfit = allC2CMetrics ? allC2CMetrics.profit : singleC2CProfit
  const allC2CTotal = allC2CMetrics ? allC2CMetrics.total : singleC2CTotal
  const allC2CWeight = allC2CMetrics ? allC2CMetrics.steelWeight : singleC2CWeight
  const allC2CRatio = allC2CMetrics ? allC2CMetrics.ratio : singleC2CRatio

  const isMultiScope = activeSysQty > 1 || systems.length > 1
  const isMultiSystem = systems.length > 1
  const c2cProfit = isMultiScope && allC2CProfit !== null ? allC2CProfit : singleC2CProfit
  const c2cTotal = isMultiScope && allC2CTotal !== null ? allC2CTotal : singleC2CTotal
  const c2cRatio = isMultiScope && allC2CRatio !== null ? allC2CRatio : singleC2CRatio
  const c2cTotalWeight = isMultiScope && allC2CWeight !== null ? allC2CWeight : singleC2CWeight

  // Top widget displays aggregate totals across all systems/sets
  const displayC2CProfit = isMultiScope ? allC2CProfit : singleC2CProfit
  const displayC2CTotal = isMultiScope ? allC2CTotal : singleC2CTotal
  const displayC2CRatio = isMultiScope ? allC2CRatio : singleC2CRatio



  const activeSysSales = Math.round((compiledSets[activeSystemIdx]?.amount || summary.beforeGst * activeSysQty) * (specialDiscount ? 1 : 1.18))

  const isManualBayZeroActive = Boolean(
    areAllSystemsManual ||
    (systems.length <= 1 &&
      currentBay === 0 &&
      project.summary?.manual_goods_mode &&
      Array.isArray(project.summary?.manual_goods_rows) &&
      project.summary.manual_goods_rows.length > 0),
  )

  const effectiveProjectSales = useMemo(() => {
    if (isManualBayZeroActive) {
      if (allSystemsTotals.sales > 0 || activeSysManualRows.some((r) => Number(r.rate) > 0)) {
        return allSystemsTotals.sales
      }
      return resolveQuotationAmounts({
        total: project.total,
        inputs: { ...(project.inputs || {}), 'Total cal!A3': 0 },
        summary: {
          ...(project.summary || {}),
          discount_pct: discountPct,
          special_discount: specialDiscount,
        },
      }).withGst
    }
    return allSystemsTotals.sales || Math.round((summary.sales || 0) * activeSysQty)
  }, [isManualBayZeroActive, activeSysManualRows, project.total, project.inputs, project.summary, discountPct, specialDiscount, allSystemsTotals.sales, summary.sales, activeSysQty])

  const calcIntegrity = useMemo(
    () =>
      verifyCalculatorIntegrity({
        compiledSets,
        allSystemsTotals,
        activeSummary: summary,
        specialDiscount,
        isAdminOrOwner,
        isManualBayZero: isManualBayZeroActive,
        serverQuote,
        isServerQuoteCurrent,
        serverCalculating,
      }),
    [compiledSets, allSystemsTotals, summary, specialDiscount, isAdminOrOwner, isManualBayZeroActive, serverQuote, isServerQuoteCurrent, serverCalculating],
  )

  // Top KPI widgets display: Values come from Cut-to-Cut (c2c) for Admin/Owner as requested
  const kpiSummary: Summary = (isAdminOrOwner && c2cSummary) ? c2cSummary : summary
  const kpiAllSystemsTotals = (isAdminOrOwner && c2cAllSystemsTotals) ? c2cAllSystemsTotals : allSystemsTotals
  const kpiActiveSysSales = (isAdminOrOwner && c2cSummary) ? Math.round((kpiSummary.sales || 0) * activeSysQty) : activeSysSales

  const displaySummary: Summary = kpiSummary
  const displayAllSystemsTotals = kpiAllSystemsTotals

  return (

    <div className="calculator-horizontal-page" data-watermark={watermarkText}>

      {/* Quotation Lock Alert Banner */}

      {isApprovedLocked && (

        <div className="quotation-locked-banner">

          <span className="locked-icon">🔒</span>

          <div className="locked-text">

            <strong>Quotation Won & Locked:</strong> This quotation has been marked as Won. Cell dimensions, quantities, profit margins, and discounts are locked as read-only. To modify values, click <b>Revise ({revInfo.nextRev})</b> or set status to Draft.

          </div>

        </div>

      )}



      {/* Pending Discount Approval Request Banner for Owner / Admin */}

      {isAdminOrOwner && discountRequest?.status === 'pending' && (

        <div

          style={{

            margin: '0 0 14px 0',

            padding: '12px 16px',

            background: '#eff6ff',

            border: '1.5px solid #3b82f6',

            borderRadius: '8px',

            display: 'flex',

            alignItems: 'center',

            justifyContent: 'space-between',

            gap: '12px',

            flexWrap: 'wrap',

          }}

        >

          <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>

            <span style={{ fontSize: '20px' }}>📩</span>

            <div>

              <div style={{ fontWeight: 700, color: '#1e40af', fontSize: '13.5px' }}>

                Discount Authorization Request: {discountRequest.requested_pct}%

              </div>

              <div style={{ fontSize: '12.5px', color: '#1e3a8a', marginTop: '2px' }}>

                Staff member <b>@{discountRequest.requested_by}</b> requested a <b>{discountRequest.requested_pct}% discount</b> on this quotation.

              </div>

            </div>

          </div>

          <div style={{ display: 'flex', gap: '8px' }}>

            <button

              type="button"

              className="btn primary sm"

              style={{ background: '#16a34a', borderColor: '#15803d' }}

              onClick={handleApproveDiscountRequest}

            >

              ✓ Approve {discountRequest.requested_pct}%

            </button>

            <button

              type="button"

              className="btn danger sm"

              onClick={handleRejectDiscountRequest}

            >

              ✕ Reject

            </button>

          </div>

        </div>

      )}



      {/* ------------------------------------------------ TOP TIER 1: Clean Project Header & Controls */}
      <div className="card top-project-bar">
        <div className="top-project-main-layout">
          {/* Main Left Content: Part 1 (Upper) & Part 2 (Lower) */}
          <div className="top-project-content-left">
            {/* FIRST PART: Project Identity, Status Dropdown, Version, Saved Status */}
            <div className="top-project-first-part">
              <label className="field-stack" style={{ margin: 0 }}>
                <span className="field-stack-label">Quotation Name</span>
                <div className="top-name-wrapper" title="Quotation Name">
                  <span className="top-name-icon">{Icon.fileText}</span>
                  <input
                    ref={nameInputRef}
                    type="text"
                    className="top-name-input"
                    value={name}
                    onChange={(e) => { userEditedCalcRef.current = true; setName(e.target.value) }}
                    placeholder="Project name…"
                    disabled={isApprovedLocked}
                  />
                </div>
              </label>

              {displayClientName && (
                <div className="top-client-name-badge" title={`Client: ${displayClientName}`}>
                  <span className="top-client-icon">{Icon.users}</span>
                  <span className="top-client-text">{displayClientName}</span>
                </div>
              )}

              <label className="field-stack" style={{ flex: '1 1 150px', maxWidth: '240px', minWidth: '110px', margin: 0 }}>
                <span className="field-stack-label">Scope / Description</span>
                <div className="top-desc-wrapper" style={{ width: '100%' }}>
                  <input
                    type="text"
                    value={projectDescription}
                    onChange={(e) => setProjectDescription(e.target.value)}
                    placeholder="Scope / description…"
                    disabled={isApprovedLocked}
                    title={isApprovedLocked ? 'Locked: Approved / Order stage quotations cannot be edited here' : 'Project description / scope details (searchable in estimates)'}
                    style={{
                      width: '100%',
                      fontSize: '11px',
                      padding: '2px 7px',
                      borderRadius: '5px',
                      border: '1px solid #cbd5e1',
                      background: isApprovedLocked ? '#f8fafc' : '#ffffff',
                      color: '#334155',
                      outline: 'none',
                      boxSizing: 'border-box',
                    }}
                  />
                </div>
              </label>

              <div className="top-pills">
                <select
                  className={`status-select status-${status === 'on_hold' ? 'on_hold' : isWonOrderStatus(status) ? 'won' : status === 'archived' || status === 'lost' || status === 'cancelled' ? 'loss' : status}`}
                  value={
                    status === 'draft'
                      ? 'quoted'
                      : status === 'lost' || status === 'archived'
                        ? 'loss'
                        : status === 'won' || status === 'approved'
                          ? (isAdminOrOwner ? 'pending_order' : status)
                          : status
                  }
                  onChange={(e) => {
                    const next = e.target.value as ProjectStatus
                    if (next === 'pending_order' && !isApprovedLocked && status !== 'pending_order') {
                      setShowPendingOrderModal(true)
                      return
                    }
                    userEditedCalcRef.current = true
                    setStatus(next)
                  }}
                  disabled={!isAdminOrOwner && isApprovedLocked}
                  title={
                    !isAdminOrOwner && isApprovedLocked
                      ? 'Order status is locked once moved to Pending Order / Production'
                      : !isAdminOrOwner && isStaffRateLocked
                        ? 'Quotation is locked after sharing; you can still move it to Pending Order'
                        : `Status: ${getOrderStageLabel(status)}`
                  }
                >
                  {(!isAdminOrOwner && isStaffRateLocked && !isApprovedLocked
                    ? [
                        {
                          value: status === 'draft' ? 'quoted' : status === 'lost' || status === 'archived' ? 'loss' : status,
                          label: getOrderStageLabel(status),
                        },
                        { value: 'pending_order', label: 'Pending Order' },
                      ]
                    : getAllowedQuoteSelectStatuses(status, isAdminOrOwner)
                  ).map((opt) => (
                    <option key={opt.value} value={opt.value}>
                      {opt.label}
                    </option>
                  ))}
                </select>

                {isAdminOrOwner ? (
                  <button
                    className="chip version-chip"
                    onClick={openRecalcModal}
                    title="Click to switch template version"
                  >
                    {Icon.layers} v{project.template_version}{project.template_snapshot?.name ? ` · ${project.template_snapshot.name}` : ''}
                  </button>
                ) : (
                  <span className="chip version-chip" title="Template Version">
                    {Icon.layers} v{project.template_version}{project.template_snapshot?.name ? ` · ${project.template_snapshot.name}` : ''}
                  </span>
                )}

                {isAdminOrOwner && hasNewerTemplate && (
                  <button
                    className="chip warn-btn"
                    onClick={openRecalcModal}
                    title="Newer template version available"
                  >
                    {Icon.refresh} v{org.current_template_version}
                  </button>
                )}

                {effectiveDirty ? (
                  <span className="chip warn">● Unsaved</span>
                ) : (
                  <span className="chip ok">{Icon.check} Saved</span>
                )}

                {isAdminOrOwner && formulaOverridesCount > 0 && (
                  <span className="chip purple font-mono">
                    {formulaOverridesCount} Rule{formulaOverridesCount !== 1 ? 's' : ''}
                  </span>
                )}

                {revInfo.currentRev ? (
                  <span className="chip primary font-mono font-bold" title={`Quotation Revision: Rev ${revInfo.currentRev}`}>
                    Rev {revInfo.currentRev}
                  </span>
                ) : null}

                {!isAdminOrOwner && (
                  <span className="chip warning font-mono">Member View</span>
                )}
              </div>
            </div>

            {/* SECOND PART: Sheets, Share, Revise (A), Copy, Format Selector, Official Quotation (PDF), Save */}
            <div className="top-project-second-part">
              <div className="top-toolbar-group">
                {isAdminOrOwner && (
                  <button className="top-toolbar-btn" onClick={handleNavigateToSheets} title="Open 15-Sheet Detail Grid">
                    {Icon.grid} Sheets
                  </button>
                )}
                <button
                  className="top-toolbar-btn"
                  onClick={openShareModal}
                  title="Share this quotation with other staff"
                >
                  {Icon.users} Share
                </button>
                <button
                  className="top-toolbar-btn"
                  onClick={() => {
                    setReviseName(parseRevision(name || project.name).nextName)
                    setShowReviseModal(true)
                  }}
                  title={`Create new revision Rev ${revInfo.nextRev}`}
                >
                  {Icon.refresh} Revise ({revInfo.nextRev})
                </button>
                <button className="top-toolbar-btn" onClick={() => setShowCopyModal(true)} title="Duplicate Project">
                  {Icon.copy} Copy
                </button>
                <button
                  className="top-toolbar-btn"
                  onClick={() => setShowReminderModal(true)}
                  style={reminder && !reminder.dismissed ? { background: '#fef3c7', borderColor: '#f59e0b', color: '#92400e', fontWeight: 700 } : undefined}
                  title={reminder && !reminder.dismissed ? `Alarm Reminder: ${reminder.note || 'Follow up'} (Due: ${new Date(reminder.date).toLocaleDateString()} at ${new Date(reminder.date).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' })})` : 'Set a follow-up reminder / alarm for this quotation'}
                >
                  🔔 {reminder && !reminder.dismissed ? `${new Date(reminder.date).toLocaleDateString('en-IN', { month: 'short', day: 'numeric' })}, ${new Date(reminder.date).toLocaleTimeString('en-IN', { hour: '2-digit', minute: '2-digit' })}` : 'Reminder'}
                </button>
                <button
                  type="button"
                  className="top-toolbar-btn"
                  onClick={() => setShowActivityLogModal(true)}
                  title="View activity log & change history for this quotation"
                >
                  📜 Activity
                </button>
                {projectChangeCount > 0 && onOpenProjectChanges && (
                  <button
                    type="button"
                    className="top-toolbar-btn"
                    onClick={onOpenProjectChanges}
                    style={
                      projectUnreadChangeCount > 0
                        ? { background: '#eff6ff', borderColor: '#60a5fa', color: '#1d4ed8', fontWeight: 700 }
                        : { background: '#f8fafc', borderColor: '#cbd5e1', color: '#334155' }
                    }
                    title="View recent changes made by teammates on this quotation"
                  >
                    {projectUnreadChangeCount > 0
                      ? `🔔 Changes (${projectUnreadChangeCount} new)`
                      : `🕒 Changes (${projectChangeCount})`}
                  </button>
                )}
              </div>

              <div className="top-format-selector">
                <span className="top-format-label">Format:</span>
                <button
                  type="button"
                  className={`top-format-btn ${quotationMode === 'set_wise' ? 'active' : ''}`}
                  onClick={() => handleQuotationModeChange('set_wise')}
                  title="System / Set-Wise: SYSTEM A, B, C (1 SET rate)"
                >
                  📦 System / Set-Wise
                </button>
                <button
                  type="button"
                  className={`top-format-btn ${quotationMode === 'unit_wise' ? 'active' : ''}`}
                  onClick={() => handleQuotationModeChange('unit_wise')}
                  title="Individual Unit-Wise: Line-by-line model rates (DFMU, SFMU, SFFU) including transportation & extra amount"
                >
                  📊 Individual Unit-Wise
                </button>
              </div>

              <button
                className="top-pdf-btn"
                onClick={handleOpenOfficialQuotation}
                title="View & Print Official Myriad Storage Quotation Document"
              >
                {Icon.fileText} Official Quotation (PDF)
              </button>

              {isAdminOrOwner && onOpenCadStudio && (
                <button
                  type="button"
                  className="top-toolbar-btn"
                  onClick={onOpenCadStudio}
                  style={{ borderColor: '#2563eb', color: '#1d4ed8', fontWeight: 700 }}
                  title={project.summary?.cad_layout ? 'Open linked AutoCAD (.DXF) layout for this quotation' : 'Open this quotation specs in AutoCAD (.DXF) Studio'}
                >
                  📐 {project.summary?.cad_layout ? 'Open CAD Drawing' : 'Open in CAD'}
                </button>
              )}

              <button
                className={`top-save-btn ${justSavedCalc ? 'btn-save-confirmed' : effectiveDirty ? 'btn-save-ready' : ''}`}
                disabled={saving}
                onClick={() => save()}
                title={saving ? 'Saving quotation to server…' : 'Save quotation changes to server'}
              >
                {saving ? <Spinner size={14} /> : justSavedCalc ? Icon.check : Icon.save} {saving ? 'Saving…' : justSavedCalc ? 'Saved!' : 'Save'}
              </button>
            </div>
          </div>
        </div>
      </div>

      {/* Prominent Active Reminder / Alarm Banner */}
      {reminder && !reminder.dismissed && (
        <div
          style={{
            margin: '0 20px 14px 20px',
            background: '#ffffff',
            border: '1px solid #e2e8f0',
            borderLeft: '3px solid #d97706',
            borderRadius: '12px',
            padding: '12px 18px',
            display: 'flex',
            justifyContent: 'space-between',
            alignItems: 'center',
            flexWrap: 'wrap',
            gap: '10px',
            boxShadow: '0 1px 2px rgba(15, 23, 42, 0.04)',
          }}
        >
          <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
            <span style={{ color: '#d97706', display: 'inline-flex' }}>{Icon.clock}</span>
            <div>
              <div style={{ fontSize: '13px', fontWeight: 700, color: '#0f172a' }}>
                Follow-Up Reminder: <strong>{new Date(reminder.date).toLocaleDateString('en-IN', { month: 'short', day: 'numeric', year: 'numeric' })} at {new Date(reminder.date).toLocaleTimeString('en-IN', { hour: '2-digit', minute: '2-digit' })}</strong>
                {reminder.created_by && (
                  <span style={{ marginLeft: 8, fontSize: '11px', fontWeight: 600, color: '#475569' }}>
                    · Set by @{reminder.created_by}
                  </span>
                )}
              </div>
              <div style={{ fontSize: '12px', color: '#64748b', marginTop: '2px' }}>
                {reminder.note || 'Follow up with client on quotation'}
              </div>
            </div>
          </div>
          <div style={{ display: 'flex', gap: '6px', alignItems: 'center' }}>
            <button
              type="button"
              className="btn xs ghost"
              onClick={() => setShowReminderModal(true)}
              style={{ color: '#334155', borderColor: '#cbd5e1', fontWeight: 600, fontSize: '11.5px', background: '#fff', borderRadius: 8 }}
              title="Reschedule with custom date and time"
            >
              Extend Date &amp; Time
            </button>
            <button
              type="button"
              className="btn xs ghost"
              onClick={() => {
                const nextDate = new Date()
                nextDate.setDate(nextDate.getDate() + 1)
                const pad = (n: number) => String(n).padStart(2, '0')
                const formatted = `${nextDate.getFullYear()}-${pad(nextDate.getMonth() + 1)}-${pad(nextDate.getDate())}T${pad(nextDate.getHours())}:${pad(nextDate.getMinutes())}`
                handleSaveReminder(formatted, reminder.note)
              }}
              style={{ color: '#334155', borderColor: '#cbd5e1', fontWeight: 600, fontSize: '11.5px', background: '#fff', borderRadius: 8 }}
              title="Quick extend 1 day"
            >
              +1 Day
            </button>
            <button
              type="button"
              className="btn xs ghost text-danger"
              onClick={handleClearReminder}
              style={{ borderColor: '#cbd5e1', fontSize: '11.5px', background: '#fff', borderRadius: 8 }}
            >
              Dismiss
            </button>
          </div>
        </div>
      )}

      {/* ------------------------------------------------ TOP TIER 2: Excel Top Metrics Bar */}

      <div className={`excel-kpi-bar ${!isAdminOrOwner ? 'staff-kpi-bar' : ''} ${serverCalculating ? 'is-calculating' : ''}`}>

        {/* TOTAL BODIES WIDGET */}
        <div className="excel-kpi-card" style={{ minWidth: '155px' }} title={bodiesBreakdown.tooltipText}>
          <span className="kpi-label">TOTAL BODIES</span>
          <strong className="kpi-val" style={{ fontSize: '13.5px', color: '#1e40af', lineHeight: 1.25 }}>
            {isMultiSystem && (
              <span style={{ fontSize: '11px', fontWeight: 600, color: '#64748b', marginRight: '4px' }}>
                {activeSysName}{activeSysQty > 1 ? ` (${activeSysQty} ${activeSysUnit}S)` : ''}:
              </span>
            )}
            {bodiesBreakdown.totalBodiesForSets} Bodies
            {activeSysQty > 1 && (
              <span style={{ fontSize: '10px', fontWeight: 600, color: '#64748b', marginLeft: '4px' }}>
                ({bodiesBreakdown.singleSetBodies}/set)
              </span>
            )}
          </strong>
          <span className="kpi-sub" style={{ fontWeight: 700, color: '#047857', fontSize: '10px', marginTop: '2px', display: 'flex', flexDirection: 'column', gap: '1px' }}>
            <span style={{ whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }}>
              {bodiesBreakdown.summaryText}
            </span>
            <span style={{ fontSize: '10px', color: '#64748b' }}>
              {isMultiSystem ? (
                <>All Systems: <strong>{totalCombinedBodies} Bodies</strong></>
              ) : (
                <>{count(displaySummary.compartments * (activeSysQty || 1))} Compartments{activeSysQty > 1 ? ` (${activeSysQty} Sets)` : ''}</>
              )}
            </span>
          </span>
        </div>

        {/* STEEL WEIGHT WIDGETS */}
        {isAdminOrOwner && (
          <>
            <KpiCard
              label="SP TOTAL"
              singleVal={displaySummary.steel.spTotal}
              allVal={displayAllSystemsTotals.spTotal}
              format="kg"
              activeSysName={activeSysName}
              activeSysQty={activeSysQty}
              activeSysUnit={activeSysUnit}
              isMultiSystem={isMultiSystem}
              serverCalculating={serverCalculating}
              subLabel="C2C Steel Weight"
            />
            <KpiCard
              label="TROLLY STEEL"
              singleVal={displaySummary.trolley.total}
              allVal={displayAllSystemsTotals.trolleyTotal}
              format="kg"
              activeSysName={activeSysName}
              activeSysQty={activeSysQty}
              activeSysUnit={activeSysUnit}
              isMultiSystem={isMultiSystem}
              serverCalculating={serverCalculating}
              subLabel="C2C Trolley Weight"
            />
            <KpiCard
              label="TOTAL WEIGHT"
              singleVal={displaySummary.totalWeight}
              allVal={displayAllSystemsTotals.totalWeight}
              format="kg"
              activeSysName={activeSysName}
              activeSysQty={activeSysQty}
              activeSysUnit={activeSysUnit}
              isMultiSystem={isMultiSystem}
              serverCalculating={serverCalculating}
              subLabel="C2C SP + Trolley"
            />
          </>
        )}

        {/* WT WITH MACHINE & COSTING WIDGETS (Admin / Owner ONLY — hidden from Staff) */}
        {isAdminOrOwner && (
          <>
            <KpiCard
              label="WT WITH MACHINE"
              singleVal={displaySummary.weightWithMachine}
              allVal={displayAllSystemsTotals.weightWithMachine}
              format="kg"
              highlight="highlight-mech"
              activeSysName={activeSysName}
              activeSysQty={activeSysQty}
              activeSysUnit={activeSysUnit}
              isMultiSystem={isMultiSystem}
              serverCalculating={serverCalculating}
              subLabel="C2C Total + Mech"
            />
            <KpiCard
              label="LABOUR"
              singleVal={displaySummary.labourSubtotal}
              allVal={displayAllSystemsTotals.labourSubtotal}
              format="inr"
              activeSysName={activeSysName}
              activeSysQty={activeSysQty}
              activeSysUnit={activeSysUnit}
              isMultiSystem={isMultiSystem}
              serverCalculating={serverCalculating}
              subLabel="C2C Total Labour"
            />
            <KpiCard
              label="POWDER COATING"
              singleVal={displaySummary.powderTotal}
              allVal={displayAllSystemsTotals.powderTotal}
              format="inr"
              activeSysName={activeSysName}
              activeSysQty={activeSysQty}
              activeSysUnit={activeSysUnit}
              isMultiSystem={isMultiSystem}
              serverCalculating={serverCalculating}
              subLabel="C2C PC Amount"
            />
            <C2CAnalysisWidget
              profit={displayC2CProfit}
              total={displayC2CTotal}
              ratio={displayC2CRatio}
              systemsCount={systems.length}
              serverCalculating={serverCalculating}
            />
          </>
        )}

        {/* STAFF TOTAL QUOTATION AMOUNT WIDGET (Positioned directly next to Total Bodies) */}
        {!isAdminOrOwner && (
          <TotalQuotationAmountWidget
            activeSysSales={kpiActiveSysSales}
            allSystemsSales={kpiAllSystemsTotals.sales}
            activeSysName={activeSysName}
            activeSysQty={activeSysQty}
            activeSysUnit={activeSysUnit}
            isMultiSystem={isMultiSystem}
            serverCalculating={serverCalculating}
            summary={summary}
          />
        )}

      </div>

      {!calcIntegrity.valid && (
        <div
          className="card mb-3"
          style={{
            background: '#fef2f2',
            border: '1.5px solid #ef4444',
            borderRadius: '10px',
            padding: '12px 16px',
            color: '#991b1b',
            fontSize: '12.5px',
          }}
        >
          <div style={{ fontWeight: 700, marginBottom: '4px' }}>
            ⚠️ Calculation Consistency Alert — Export Blocked Until Synced
          </div>
          <div>{calcIntegrity.summaryText}</div>
        </div>
      )}

      {/* Quotation Locked After Sharing Alerts */}
      {isStaffRateLocked && (
        <div
          className="card mb-3"
          style={{
            background: '#ffffff',
            border: '1px solid #e2e8f0',
            borderLeft: '3px solid #d97706',
            borderRadius: '12px',
            padding: '12px 18px',
          }}
        >
          <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', flexWrap: 'wrap', gap: '8px' }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
              <span style={{ color: '#d97706', display: 'inline-flex' }}>{Icon.lock}</span>
              <div>
                <strong style={{ fontSize: '13px', color: '#0f172a', display: 'block' }}>
                  Quotation Locked
                </strong>
                <span style={{ fontSize: '12px', color: '#64748b' }}>
                  Rates, matrix dimensions, and freight charges are locked. Contact an Administrator to unlock or revise.
                </span>
              </div>
            </div>
            <span className="chip warn sm font-bold" style={{ fontSize: '11px' }}>
              Read-Only
            </span>
          </div>
        </div>
      )}

      {isAdminOrOwner && isSharedLocked && (
        <div
          className="card mb-3"
          style={{
            background: '#ffffff',
            border: '1px solid #e2e8f0',
            borderLeft: '3px solid #2563eb',
            borderRadius: '12px',
            padding: '12px 18px',
          }}
        >
          <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', flexWrap: 'wrap', gap: '8px' }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
              <span style={{ color: '#2563eb', display: 'inline-flex' }}>{Icon.shield}</span>
              <div>
                <strong style={{ fontSize: '13px', color: '#0f172a', display: 'block' }}>
                  Locked for Staff (Admin Edit Access Active)
                </strong>
                <span style={{ fontSize: '12px', color: '#64748b' }}>
                  Staff cannot modify this quotation. You have full edit access or can unlock it for staff.
                </span>
              </div>
            </div>
            <button
              type="button"
              className="btn sm ghost"
              onClick={handleToggleSharedLock}
              style={{ background: '#ffffff', borderColor: '#93c5fd', color: '#1e40af', fontWeight: 700, fontSize: '11.5px' }}
              title="Click to unlock this quotation so staff can edit"
            >
              🔓 Unlock for Staff
            </button>
          </div>
        </div>
      )}
      {/* ------------------------------------------------ Main Horizontal Calculation Matrix */}

      <div className="card excel-calc-card">

        <div className="excel-table-header">

          <div className="excel-table-title-group">

            <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
              <h3 className="excel-table-title" style={{ margin: 0 }}>Calculation Matrix</h3>
              {serverCalculating && (
                <span className="chip warn sm" style={{ fontSize: '10.5px', padding: '1px 7px', display: 'inline-flex', alignItems: 'center', gap: 4 }}>
                  <span className="spinner xs" style={{ width: 10, height: 10 }} /> Recalculating totals…
                </span>
              )}
            </div>

            <span className="tiny text-muted">

              {isAdminOrOwner

                ? 'DFMU drives baseline specifications. SFMU and SFFU allow Depth (D) and Quantity overrides.'

                : 'Adjust project dimensions and quantities below. Quotation totals update automatically.'}

            </span>

          </div>

          <div className="excel-table-header-actions" style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>

            {/* Bay Control: Drives all model rows (DFMU = Bay*2, SFMU/SFFU = Bay) */}

            <div

              className="bay-control-badge"

              style={{

                display: 'inline-flex',

                alignItems: 'center',

                gap: '6px',

                background: '#f0f9ff',

                border: '1px solid #bae6fd',

                borderRadius: '6px',

                padding: '3px 8px',

              }}

            >

              <label

                style={{

                  fontSize: '12px',

                  fontWeight: 700,

                  color: '#0369a1',

                  margin: 0,

                  whiteSpace: 'nowrap',

                  cursor: 'default',

                  display: 'flex',

                  alignItems: 'center',

                  gap: '4px',

                }}

              >

                <span>Bay =</span>

              </label>

              <input
                ref={bayInputRef}
                type="number"
                min={0}
                step={1}
                disabled={isApprovedLocked || isStaffRateLocked || !isEditingMode}
                value={bayInput}
                title="Bay count (Set 0 for custom/manual items entry, or press / to jump here)"
                onPaste={(e) => {
                  const pasted = e.clipboardData?.getData('text')
                  if (pasted) {
                    e.preventDefault()
                    const minAllowed = 0
                    const num = Math.max(minAllowed, Math.round(cleanCopiedNumber(pasted)))
                    setBayInput(String(num))
                    setInput('Total cal!A3', num * 2)
                    setSystems((prev) =>
                      prev.map((s, i) =>
                        i === activeSystemIdx
                          ? {
                              ...s,
                              bay: num,
                              manual_goods_mode: num === 0,
                              ...(num === 0 && (!Array.isArray(s.manual_goods_rows) || s.manual_goods_rows.length === 0)
                                ? { manual_goods_rows: normalizeManualGoodsRows(i === 0 ? project.summary?.manual_goods_rows : null) }
                                : {}),
                              overrides: { ...(s.overrides || {}), 'Total cal!A3': num * 2 },
                            }
                          : s
                      )
                    )
                  }
                }}

                onChange={(e) => {

                  const raw = e.target.value

                  setBayInput(raw)

                  const parsed = parseInt(raw, 10)
                  const minAllowed = 0

                  if (!isNaN(parsed) && parsed >= minAllowed) {

                    setInput('Total cal!A3', parsed * 2)
                    setSystems((prev) =>
                      prev.map((s, i) =>
                        i === activeSystemIdx
                          ? {
                              ...s,
                              bay: parsed,
                              manual_goods_mode: parsed === 0,
                              ...(parsed === 0 && (!Array.isArray(s.manual_goods_rows) || s.manual_goods_rows.length === 0)
                                ? { manual_goods_rows: normalizeManualGoodsRows(i === 0 ? project.summary?.manual_goods_rows : null) }
                                : {}),
                              overrides: { ...(s.overrides || {}), 'Total cal!A3': parsed * 2 },
                            }
                          : s
                      )
                    )

                  }

                }}

                onBlur={() => {

                  const parsed = parseInt(bayInput, 10)
                  const minAllowed = 0

                  if (isNaN(parsed) || parsed < minAllowed) {

                    setBayInput(String(currentBay))

                  }

                }}

                style={{

                  width: '52px',

                  height: '28px',

                  textAlign: 'center',

                  fontWeight: 700,

                  fontSize: '13px',

                  color: '#0f172a',

                  border: '1px solid #cbd5e1',

                  borderRadius: '8px',

                  background: '#ffffff',

                  outline: 'none',

                }}

              />

            </div>

            {/* Enable Editing toggle button */}
            <button
              type="button"
              className={'btn sm ' + (isEditingMode && !isStaffRateLocked && !isApprovedLocked ? 'primary' : 'ghost')}
              onClick={handleToggleEditing}
              title={
                isApprovedLocked
                  ? 'Quotation is approved / won (read-only)'
                  : isStaffRateLocked
                  ? 'Quotation locked after sharing. Contact Admin to approve changes.'
                  : isEditingMode
                  ? 'Editing enabled for Matrix & Logistics. Click to lock view.'
                  : 'Click to enable editing of Matrix & Logistics'
              }
              style={{
                fontSize: '11px',
                padding: '3px 10px',
                display: 'inline-flex',
                alignItems: 'center',
                gap: '5px',
                fontWeight: 700,
                cursor: (isApprovedLocked || isStaffRateLocked) ? 'not-allowed' : 'pointer',
              }}
            >
              {isApprovedLocked
                ? '🔒 Approved (Locked)'
                : isStaffRateLocked
                ? '🔒 Locked After Sharing'
                : isEditingMode
                ? '✏️ Editing Enabled'
                : '🔒 Enable Editing'}
            </button>

          </div>

        </div>



        {/* System Matrix Switcher Tabs (Shown in Set-Wise mode or when multiple systems exist) */}

        {(quotationMode === 'set_wise' || systems.length > 1) && (

          <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', padding: '10px 14px', background: '#f8fafc', borderBottom: '1px solid #e2e8f0', flexWrap: 'wrap', gap: 8 }}>

            <div style={{ display: 'flex', alignItems: 'center', gap: 6, flexWrap: 'wrap' }}>

              <span className="tiny font-bold text-navy" style={{ textTransform: 'uppercase', letterSpacing: '0.05em', marginRight: 4 }}>

                System Matrices ({systems.length}):

              </span>

              {systems.map((sys, idx) => {

                const isActive = idx === activeSystemIdx

                return (

                  <div

                    key={sys.id}

                    onClick={() => handleSwitchSystem(idx)}

                    style={{

                      display: 'inline-flex',

                      alignItems: 'center',

                      gap: 6,

                      padding: '5px 12px',

                      borderRadius: 6,

                      cursor: 'pointer',

                      border: isActive ? '2px solid #2563eb' : '1px solid #cbd5e1',

                      background: isActive ? '#eff6ff' : '#ffffff',

                      color: isActive ? '#1e40af' : '#475569',

                      fontWeight: isActive ? 700 : 500,

                      fontSize: 12,

                      boxShadow: isActive ? '0 1px 3px rgba(37,99,235,0.18)' : 'none',

                      userSelect: 'none',

                    }}

                  >

                    <span>📦 {sys.name}</span>

                    <span style={{ fontSize: 10, background: isActive ? '#dbeafe' : '#f1f5f9', padding: '1px 5px', borderRadius: 4, fontWeight: 600 }}>

                      {sys.quantity || 1} {sys.unit || 'SET'}

                    </span>

                    {systems.length > 1 && (

                      <button

                        type="button"
                        className="icon-btn xs"
                        disabled={isApprovedLocked || isStaffRateLocked || !isEditingMode}
                        onClick={(e) => {
                          e.stopPropagation()
                          if (isApprovedLocked || isStaffRateLocked || !isEditingMode) return
                          handleRemoveSystemMatrix(idx)
                        }}

                        style={{ color: '#ef4444', padding: '1px', marginLeft: 2 }}

                        title="Delete this system matrix"

                      >

                        ✕

                      </button>

                    )}

                  </div>

                )

              })}

              <button

                type="button"
                className="btn ghost sm"
                disabled={isApprovedLocked || isStaffRateLocked || !isEditingMode}
                onClick={handleAddSystemMatrix}

                style={{ fontSize: 11, padding: '3px 8px', border: '1px dashed #94a3b8' }}

                title="Add a new system matrix (e.g. SYSTEM B, SYSTEM C...)"

              >

                + Add System Matrix (SYSTEM {String.fromCharCode(65 + systems.length)})

              </button>

              <button
                type="button"
                className="btn ghost sm"
                disabled={isApprovedLocked || isStaffRateLocked || !isEditingMode}
                onClick={handleAddManualSystemMatrix}
                style={{ fontSize: 11, padding: '3px 8px', border: '1px dashed #2563eb', color: '#1d4ed8', background: '#eff6ff' }}
                title="Add a custom line-item system (Bay = 0) with custom Description, Unit, Qty & Rate"
              >
                + Add Custom Items (SYSTEM {String.fromCharCode(65 + systems.length)})
              </button>

            </div>



            <div style={{ display: 'flex', alignItems: 'flex-end', gap: 10 }}>

              <label className="field-stack" style={{ margin: 0 }}>
                <span className="field-stack-label">Active System</span>
                <input
                  type="text"
                  disabled={isApprovedLocked || isStaffRateLocked || !isEditingMode}
                  value={systems[activeSystemIdx]?.name ?? ''}
                  placeholder={`SYSTEM ${String.fromCharCode(65 + activeSystemIdx)}`}
                  title={isApprovedLocked ? 'Locked: Approved / Order stage' : !isEditingMode ? 'Click Edit Mode to rename system' : 'System display label'}
                  onPaste={(e) => {
                    const pasted = e.clipboardData?.getData('text')
                    if (pasted !== undefined) {
                      e.preventDefault()
                      handleUpdateSystemMeta(activeSystemIdx, { name: cleanCopiedText(pasted) })
                    }
                  }}
                  onChange={(e) => handleUpdateSystemMeta(activeSystemIdx, { name: e.target.value })}
                  onBlur={() => {
                    const rawName = systems[activeSystemIdx]?.name
                    if (typeof rawName === 'string') {
                      const trimmed = cleanCopiedText(rawName)
                      if (trimmed !== rawName) {
                        handleUpdateSystemMeta(activeSystemIdx, { name: trimmed })
                      }
                    }
                  }}
                  style={{ fontSize: 12, fontWeight: 700, padding: '2px 6px', border: '1px solid #cbd5e1', borderRadius: 4, width: 130 }}
                />
              </label>

              <label className="field-stack" style={{ margin: 0 }}>
                <span className="field-stack-label">Sets Qty</span>
                <input

                  type="number"
                  min={1}
                  disabled={isApprovedLocked || isStaffRateLocked || !isEditingMode}
                  value={systems[activeSystemIdx]?.quantity ? Math.max(1, Number(systems[activeSystemIdx].quantity)) : 1}
                  onPaste={(e) => {
                    const pasted = e.clipboardData?.getData('text')
                    if (pasted) {
                      e.preventDefault()
                      const num = Math.max(1, Math.round(cleanCopiedNumber(pasted)))
                      handleUpdateSystemMeta(activeSystemIdx, { quantity: num })
                    }
                  }}

                  onChange={(e) => {
                    const val = e.target.value
                    if (val === '') {
                      handleUpdateSystemMeta(activeSystemIdx, { quantity: '' })
                      return
                    }
                    const num = parseInt(val, 10)
                    handleUpdateSystemMeta(activeSystemIdx, { quantity: isNaN(num) ? 1 : Math.max(1, num) })
                  }}

                  onBlur={() => {
                    const cur = systems[activeSystemIdx]?.quantity
                    if (cur === '' || cur === undefined || isNaN(Number(cur)) || Number(cur) < 1) {
                      handleUpdateSystemMeta(activeSystemIdx, { quantity: 1 })
                    }
                  }}

                  style={{ fontSize: 12, fontWeight: 700, padding: '2px 6px', border: '1px solid #cbd5e1', borderRadius: 4, width: 50, textAlign: 'center' }}

                />
              </label>

              <button

                type="button"
                className="btn ghost sm"
                disabled={isApprovedLocked || isStaffRateLocked || !isEditingMode}
                onClick={() => handleDuplicateSystemMatrix(activeSystemIdx)}

                style={{ fontSize: 10, padding: '2px 6px' }}

                title="Duplicate current system matrix to next system"

              >

                Duplicate

              </button>

            </div>

          </div>

        )}



        {isActiveSysManual ? (
          <div style={{ margin: '10px 0', padding: '14px', background: '#f8fafc', border: '1.5px solid #bfdbfe', borderRadius: 10 }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 8, marginBottom: 10 }}>
              <div>
                <div style={{ fontSize: 13.5, fontWeight: 700, color: '#1e3a8a' }}>
                  ✏️ Custom Items Entry — {activeSysName} (Bay = 0)
                </div>
                <div style={{ fontSize: 11.5, color: '#475569' }}>
                  Enter custom Description of Goods, Specifications, Unit, Quantity, and Rate. Works standalone or alongside calculated systems.
                </div>
              </div>
              <div style={{ display: 'flex', gap: 6, alignItems: 'center' }}>
                <button
                  type="button"
                  className="btn ghost sm"
                  disabled={isApprovedLocked || isStaffRateLocked || !isEditingMode}
                  onClick={() => {
                    setBayInput('4')
                    setInput('Total cal!A3', 8)
                    setSystems((prev) =>
                      prev.map((s, i) =>
                        i === activeSystemIdx
                          ? { ...s, bay: 4, manual_goods_mode: false, overrides: { ...(s.overrides || {}), 'Total cal!A3': 8 } }
                          : s
                      )
                    )
                  }}
                  title="Switch this system back to Compactor Matrix (4 Bay)"
                >
                  Use Compactor Matrix (4 Bay)
                </button>
                <button
                  type="button"
                  className="btn primary sm"
                  disabled={isApprovedLocked || isStaffRateLocked || !isEditingMode}
                  onClick={() =>
                    updateActiveSystemManualRows((prev) => [
                      ...prev,
                      {
                        id: String(Date.now() + prev.length),
                        sl_no: String(prev.length + 1),
                        description: '',
                        sub_description: '',
                        quantity: 1,
                        unit: prev[prev.length - 1]?.unit || 'NOS',
                        rate: 0,
                      },
                    ])
                  }
                >
                  + Add Row
                </button>
              </div>
            </div>

            <div style={{ display: 'flex', flexDirection: 'column', gap: 8 }}>
              {activeSysManualRows.map((row: any, rIdx: number) => {
                const lineAmt = Math.max(0, Number(row.quantity) || 0) * Math.max(0, Number(row.rate) || 0)
                const isReadOnlyManual = isApprovedLocked || isStaffRateLocked || !isEditingMode
                return (
                  <div
                    key={row.id || rIdx}
                    style={{
                      display: 'grid',
                      gridTemplateColumns: '64px minmax(200px, 2fr) minmax(150px, 1.4fr) 82px 86px 115px 115px 38px',
                      gap: 8,
                      alignItems: 'start',
                      background: '#ffffff',
                      padding: 8,
                      borderRadius: 8,
                      border: '1px solid #cbd5e1',
                    }}
                  >
                    <label className="field-stack" style={{ margin: 0 }}>
                      <span className="field-stack-label">Sl.</span>
                      <input
                        type="text"
                        disabled={isReadOnlyManual}
                        value={row.sl_no !== undefined ? row.sl_no : String(rIdx + 1)}
                        onChange={(e) => {
                          const v = e.target.value
                          updateActiveSystemManualRows((prev) => prev.map((r, i) => (i === rIdx ? { ...r, sl_no: v } : r)))
                        }}
                        style={{ padding: '4px 6px', fontSize: 12, borderRadius: 6, border: '1px solid #cbd5e1', textAlign: 'center' }}
                      />
                    </label>
                    <label className="field-stack" style={{ margin: 0 }}>
                      <span className="field-stack-label">Description of Goods (Enter for next line)</span>
                      <textarea
                        rows={2}
                        disabled={isReadOnlyManual}
                        placeholder={'e.g. Heavy Duty Storage Rack / Partition\n(Press Enter for next line)'}
                        value={row.description || ''}
                        onChange={(e) => {
                          const v = e.target.value
                          updateActiveSystemManualRows((prev) => prev.map((r, i) => (i === rIdx ? { ...r, description: v } : r)))
                        }}
                        style={{
                          padding: '5px 8px',
                          fontSize: 12,
                          borderRadius: 6,
                          border: '1px solid #cbd5e1',
                          resize: 'vertical',
                          minHeight: 44,
                          lineHeight: 1.35,
                          fontFamily: 'inherit',
                        }}
                      />
                    </label>
                    <label className="field-stack" style={{ margin: 0 }}>
                      <span className="field-stack-label">Size / Specs (Optional · Multi-line)</span>
                      <textarea
                        rows={2}
                        disabled={isReadOnlyManual}
                        placeholder={'e.g. 2200H x 1830W mm\n(Press Enter for next line)'}
                        value={row.sub_description || ''}
                        onChange={(e) => {
                          const v = e.target.value
                          updateActiveSystemManualRows((prev) => prev.map((r, i) => (i === rIdx ? { ...r, sub_description: v } : r)))
                        }}
                        style={{
                          padding: '5px 8px',
                          fontSize: 12,
                          borderRadius: 6,
                          border: '1px solid #cbd5e1',
                          resize: 'vertical',
                          minHeight: 44,
                          lineHeight: 1.35,
                          fontFamily: 'inherit',
                        }}
                      />
                    </label>
                    <label className="field-stack" style={{ margin: 0 }}>
                      <span className="field-stack-label">Unit</span>
                      <input
                        type="text"
                        disabled={isReadOnlyManual}
                        value={row.unit || 'NOS'}
                        onChange={(e) => {
                          const v = e.target.value
                          updateActiveSystemManualRows((prev) => prev.map((r, i) => (i === rIdx ? { ...r, unit: v } : r)))
                        }}
                        style={{ padding: '4px 6px', fontSize: 12, borderRadius: 6, border: '1px solid #cbd5e1', textAlign: 'center' }}
                      />
                    </label>
                    <label className="field-stack" style={{ margin: 0 }}>
                      <span className="field-stack-label">Qty</span>
                      <input
                        type="number"
                        min={0}
                        step="any"
                        disabled={isReadOnlyManual}
                        value={row.quantity}
                        onChange={(e) => {
                          const v = parseFloat(e.target.value)
                          updateActiveSystemManualRows((prev) => prev.map((r, i) => (i === rIdx ? { ...r, quantity: isNaN(v) ? 0 : Math.max(0, v) } : r)))
                        }}
                        style={{ padding: '4px 6px', fontSize: 12, borderRadius: 6, border: '1px solid #cbd5e1', textAlign: 'center' }}
                      />
                    </label>
                    <label className="field-stack" style={{ margin: 0 }}>
                      <span className="field-stack-label">Rate (₹)</span>
                      <input
                        type="number"
                        min={0}
                        step="any"
                        disabled={isReadOnlyManual}
                        value={row.rate}
                        onChange={(e) => {
                          const v = parseFloat(e.target.value)
                          updateActiveSystemManualRows((prev) => prev.map((r, i) => (i === rIdx ? { ...r, rate: isNaN(v) ? 0 : Math.max(0, v) } : r)))
                        }}
                        style={{ padding: '4px 6px', fontSize: 12, borderRadius: 6, border: '1px solid #cbd5e1', textAlign: 'right', fontFamily: 'monospace' }}
                      />
                    </label>
                    <div style={{ textAlign: 'right', paddingBottom: 4 }}>
                      <div style={{ fontSize: 10, color: '#64748b', fontWeight: 600 }}>Amount</div>
                      <div style={{ fontSize: 12.5, fontWeight: 700, fontFamily: 'monospace', color: '#0f172a' }}>
                        {inr2(lineAmt)}
                      </div>
                    </div>
                    <button
                      type="button"
                      disabled={isReadOnlyManual || activeSysManualRows.length <= 1}
                      onClick={() => updateActiveSystemManualRows((prev) => prev.filter((_, i) => i !== rIdx))}
                      title={activeSysManualRows.length <= 1 ? 'At least 1 row is required' : 'Remove item row'}
                      style={{
                        border: '1px solid #fecaca',
                        background: activeSysManualRows.length <= 1 ? '#f1f5f9' : '#fef2f2',
                        color: activeSysManualRows.length <= 1 ? '#94a3b8' : '#dc2626',
                        borderRadius: 6,
                        padding: '5px 0',
                        fontWeight: 700,
                        cursor: activeSysManualRows.length <= 1 ? 'not-allowed' : 'pointer',
                      }}
                    >
                      ✕
                    </button>
                  </div>
                )
              })}
            </div>
            <div style={{ display: 'flex', justifyContent: 'flex-end', gap: 16, marginTop: 10, fontSize: 12.5, fontWeight: 700, color: '#0f172a' }}>
              <span>{activeSysName} Subtotal (Excl. GST{discountPct > 0 ? `, after ${discountPct}% disc` : ''}): {inr2(summary.beforeGst)}</span>
              {!(isAdminOrOwner && specialDiscount) && <span>+ 18% GST: {inr2(summary.gst)}</span>}
              <span style={{ color: '#047857' }}>System Total: {inr(Math.round(summary.sales * activeSysQty))}</span>
            </div>
          </div>
        ) : (
        <div className="excel-table-container">

          <table className="excel-calc-table">

            <thead>

              <tr>

                <th className="col-model">Model</th>

                <th className="col-spec">ROW</th>

                <th className="col-spec">CLOUM</th>

                <th className="col-dim">HT (mm)</th>

                <th className="col-dim">W (mm)</th>

                <th className="col-dim highlight-col">D (mm)</th>

                <th className="col-gauge">Body G</th>

                <th className="col-gauge">Shelf G</th>

                <th className="col-gauge">Stiffener</th>

                <th className="col-spec">Track</th>

                <th className="col-gauge">Trolley G</th>

                {isAdminOrOwner && (

                  <>

                    <th className="col-rate highlight-rate" style={{ background: '#f0fdf4', color: '#166534', minWidth: '85px' }}>

                      Steel Rate (₹/kg)

                    </th>

                    <th className="col-rate highlight-rate" style={{ background: '#f0fdf4', color: '#166534', minWidth: '85px' }}>

                      Trolley Rate (₹/kg)

                    </th>

                  </>

                )}

                <th className="col-qty highlight-qty">QTY</th>

                {isAdminOrOwner && (

                  <>

                    <th className="col-amount text-center" style={{ minWidth: 120, background: '#e0f2fe', color: '#0369a1', fontWeight: 700, textAlign: 'center' }} title="Total Unit Rate = Base Rate + Trans/Inst/Acc + Extra Charge">

                      Total Unit Rate (₹)

                    </th>

                    <th className="col-amount text-center" style={{ minWidth: 120, background: '#f0fdf4', color: '#15803d', fontWeight: 700, textAlign: 'center' }} title="Total Amount = Total Unit Rate × Qty">

                      Total Amount (₹)

                    </th>

                  </>

                )}

              </tr>

            </thead>

            <tbody>

              {/* 1. DFMU (Master Row: All specifications except locked ROW driven by Bay) */}

              <tr className="excel-row master-row">

                <td className="col-model">

                  <div className="model-tag-box">

                    <strong>DFMU</strong>

                    <span className="master-pill">Master</span>

                  </div>

                </td>

                <td className="col-spec">{renderLinkedCell(currentDfmuRows, '=Bay*2', 'DFMU Rows = Bay × 2')}</td>

                <td className="col-spec">{renderCellInput('Total cal!B3', 1, 1)}</td>

                <td className="col-dim">{renderCellInput('Total cal!C3', 10, 0)}</td>

                <td className="col-dim">{renderCellInput('Total cal!D3', 10, 0)}</td>

                <td className="col-dim highlight-col">{renderCellInput('Total cal!E3', 5, 0)}</td>

                <td className="col-gauge">{renderCellInput('Total cal!F3', 0.1, 0)}</td>

                <td className="col-gauge">{renderCellInput('Total cal!G3', 0.1, 0)}</td>

                <td className="col-gauge">{renderCellInput('Total cal!J3', 0.1, 0)}</td>

                <td className="col-spec">{renderCellInput('Total cal!I3', 1, 0)}</td>

                <td className="col-gauge">{renderCellInput('Total cal!L3', 0.1, 0)}</td>

                {isAdminOrOwner && (

                  <>

                    <td className="col-rate highlight-rate">{renderCellInput('Total cal!H3', 1, 0, '₹', 75)}</td>

                    <td className="col-rate highlight-rate">{renderCellInput('Total cal!M3', 1, 0, '₹', 75)}</td>

                  </>

                )}

                <td className="col-qty highlight-qty">{renderCellInput('Total cal!G4', 1, 0)}</td>

                {isAdminOrOwner && (

                  <>

                    <td

                      className="col-amount text-center font-mono font-bold"

                      style={{ background: '#f0f9ff', color: '#0369a1', textAlign: 'center' }}

                      title={`Base: ${inr2(calcBreakdown.rows.find((r) => r.model_code === 'DFMU')?.unit_rate ?? 0)} + Trans/Inst/Acc: ${inr2(calcBreakdown.rows.find((r) => r.model_code === 'DFMU')?.transportation ?? 0)}${extraAmount > 0 ? ` + Extra: ${inr2(extraAmount)}` : ''}`}

                    >

                      {renderLiveVal(calcBreakdown.rows.find((r) => r.model_code === 'DFMU')?.total_unit_rate ?? (dfmuModel?.unitRate ?? activeWb.num('Total cal', 'D4')))}
                      {dfmuModel?.unitRate !== undefined && dfmuModel.unitRate > 0 && (
                        <div className="tiny muted" style={{ fontSize: 10, fontWeight: 500, color: '#475569' }}>
                          Ex-Works: {inr2(dfmuModel.unitRate)}
                        </div>
                      )}

                    </td>

                    <td className="col-amount text-center font-mono font-bold text-green" style={{ background: '#f0fdf4', textAlign: 'center' }}>

                      {renderLiveVal(calcBreakdown.rows.find((r) => r.model_code === 'DFMU')?.total_price ?? (dfmuModel?.amount ?? activeWb.num('Total cal', 'N4')))}

                    </td>

                  </>

                )}

              </tr>



              {/* 2. SFMU (D & Qty editable; ROW=Bay; all others linked to DFMU) */}

              <tr className="excel-row linked-row">

                <td className="col-model">

                  <div className="model-tag-box">

                    <strong>SFMU</strong>

                    <span className="sub-model-pill">Single Face</span>

                  </div>

                </td>

                <td className="col-spec">{renderLinkedCell(currentBay, '=Bay', 'SFMU Rows = Bay')}</td>

                <td className="col-spec">{renderLinkedCell(activeWb.num('Total cal', 'B3'), '=DFMU')}</td>

                <td className="col-dim">{renderLinkedCell(activeWb.num('Total cal', 'C7'), '=DFMU')}</td>

                <td className="col-dim">{renderLinkedCell(activeWb.num('Total cal', 'D7'), '=DFMU')}</td>

                <td className="col-dim highlight-col editable-cell">{renderCellInput('Total cal!E7', 5, 0)}</td>

                <td className="col-gauge">{renderLinkedCell(activeWb.num('Total cal', 'F7'), '=DFMU')}</td>

                <td className="col-gauge">{renderLinkedCell(activeWb.num('Total cal', 'G7'), '=DFMU')}</td>

                <td className="col-gauge">{renderLinkedCell(activeWb.num('Total cal', 'J7'), '=DFMU')}</td>

                <td className="col-spec">{renderLinkedCell(activeWb.num('Total cal', 'I7'), '=DFMU')}</td>

                <td className="col-gauge">{renderLinkedCell('—', '—')}</td>

                {isAdminOrOwner && (

                  <>

                    <td className="col-rate highlight-rate">{renderLinkedCell(activeWb.num('Total cal', 'H3'), '=DFMU')}</td>

                    <td className="col-rate highlight-rate">{renderLinkedCell('—', '—')}</td>

                  </>

                )}

                <td className="col-qty highlight-qty">{renderCellInput('Total cal!G8', 1, 0)}</td>

                {isAdminOrOwner && (

                  <>

                    <td

                      className="col-amount text-center font-mono font-bold"

                      style={{ background: '#f0f9ff', color: '#0369a1', textAlign: 'center' }}

                      title={`Base: ${inr2(calcBreakdown.rows.find((r) => r.model_code === 'SFMU')?.unit_rate ?? 0)} + Trans/Inst/Acc: ${inr2(calcBreakdown.rows.find((r) => r.model_code === 'SFMU')?.transportation ?? 0)}${extraAmount > 0 ? ` + Extra: ${inr2(extraAmount)}` : ''}`}

                    >

                      {renderLiveVal(calcBreakdown.rows.find((r) => r.model_code === 'SFMU')?.total_unit_rate ?? (sfmuModel?.unitRate ?? activeWb.num('Total cal', 'D8')))}

                    </td>

                    <td className="col-amount text-center font-mono font-bold text-green" style={{ background: '#f0fdf4', textAlign: 'center' }}>

                      {renderLiveVal(calcBreakdown.rows.find((r) => r.model_code === 'SFMU')?.total_price ?? (sfmuModel?.amount ?? activeWb.num('Total cal', 'N8')))}

                    </td>

                  </>

                )}

              </tr>



              {/* 3. SFFU (D & Qty editable; ROW=Bay; all others linked to DFMU) */}

              <tr className="excel-row linked-row">

                <td className="col-model">

                  <div className="model-tag-box">

                    <strong>SFFU</strong>

                    <span className="sub-model-pill">Fixed Unit</span>

                  </div>

                </td>

                <td className="col-spec">{renderLinkedCell(currentBay, '=Bay', 'SFFU Rows = Bay')}</td>

                <td className="col-spec">{renderLinkedCell(activeWb.num('Total cal', 'B3'), '=DFMU')}</td>

                <td className="col-dim">{renderLinkedCell(activeWb.num('Total cal', 'C11'), '=DFMU')}</td>

                <td className="col-dim">{renderLinkedCell(activeWb.num('Total cal', 'D11'), '=DFMU')}</td>

                <td className="col-dim highlight-col editable-cell">{renderCellInput('Total cal!E11', 5, 0)}</td>

                <td className="col-gauge">{renderLinkedCell(activeWb.num('Total cal', 'F11'), '=DFMU')}</td>

                <td className="col-gauge">{renderLinkedCell(activeWb.num('Total cal', 'G11'), '=DFMU')}</td>

                <td className="col-gauge">{renderLinkedCell(activeWb.num('Total cal', 'J11'), '=DFMU')}</td>

                <td className="col-spec">{renderLinkedCell(activeWb.num('Total cal', 'I11'), '=DFMU')}</td>

                <td className="col-gauge">{renderLinkedCell('—', '—')}</td>

                {isAdminOrOwner && (

                  <>

                    <td className="col-rate highlight-rate">{renderLinkedCell(activeWb.num('Total cal', 'H3'), '=DFMU')}</td>

                    <td className="col-rate highlight-rate">{renderLinkedCell('—', '—')}</td>

                  </>

                )}

                <td className="col-qty highlight-qty">{renderCellInput('Total cal!G12', 1, 0)}</td>

                {isAdminOrOwner && (

                  <>

                    <td

                      className="col-amount text-center font-mono font-bold"

                      style={{ background: '#f0f9ff', color: '#0369a1', textAlign: 'center' }}

                      title={`Base: ${inr2(calcBreakdown.rows.find((r) => r.model_code === 'SFFU')?.unit_rate ?? 0)} + Trans/Inst/Acc: ${inr2(calcBreakdown.rows.find((r) => r.model_code === 'SFFU')?.transportation ?? 0)}${extraAmount > 0 ? ` + Extra: ${inr2(extraAmount)}` : ''}`}

                    >

                      {renderLiveVal(calcBreakdown.rows.find((r) => r.model_code === 'SFFU')?.total_unit_rate ?? (sffuModel?.unitRate ?? activeWb.num('Total cal', 'D12')))}

                    </td>

                    <td className="col-amount text-center font-mono font-bold text-green" style={{ background: '#f0fdf4', textAlign: 'center' }}>

                      {renderLiveVal(calcBreakdown.rows.find((r) => r.model_code === 'SFFU')?.total_price ?? (sffuModel?.amount ?? activeWb.num('Total cal', 'N12')))}

                    </td>

                  </>

                )}

              </tr>



              {/* 4. DFFU (Qty editable; ROW=Bay*2; all others linked to DFMU) */}

              <tr className="excel-row linked-row">

                <td className="col-model">

                  <div className="model-tag-box">

                    <strong>DFFU</strong>

                    <span className="sub-model-pill">Fixed Unit</span>

                  </div>

                </td>

                <td className="col-spec">{renderLinkedCell(currentDfmuRows, '=Bay*2', 'DFFU Rows = Bay × 2')}</td>

                <td className="col-spec">{renderLinkedCell(activeWb.num('Total cal', 'B3'), '=DFMU')}</td>

                <td className="col-dim">{renderLinkedCell(activeWb.num('Total cal', 'C15'), '=DFMU')}</td>

                <td className="col-dim">{renderLinkedCell(activeWb.num('Total cal', 'D15'), '=DFMU')}</td>

                <td className="col-dim highlight-col">{renderLinkedCell(activeWb.num('Total cal', 'E15'), '=DFMU')}</td>

                <td className="col-gauge">{renderLinkedCell(activeWb.num('Total cal', 'F15'), '=DFMU')}</td>

                <td className="col-gauge">{renderLinkedCell(activeWb.num('Total cal', 'G15'), '=DFMU')}</td>

                <td className="col-gauge">{renderLinkedCell(activeWb.num('Total cal', 'J15'), '=DFMU')}</td>

                <td className="col-spec">{renderLinkedCell(activeWb.num('Total cal', 'I15'), '=DFMU')}</td>

                <td className="col-gauge">{renderLinkedCell(activeWb.num('Total cal', 'L15'), '=DFMU')}</td>

                {isAdminOrOwner && (

                  <>

                    <td className="col-rate highlight-rate">{renderLinkedCell(activeWb.num('Total cal', 'H3'), '=DFMU')}</td>

                    <td className="col-rate highlight-rate">{renderLinkedCell('—', '—')}</td>

                  </>

                )}

                <td className="col-qty highlight-qty">{renderCellInput('Total cal!G16', 1, 0)}</td>

                {isAdminOrOwner && (

                  <>

                    <td

                      className="col-amount text-center font-mono font-bold"

                      style={{ background: '#f0f9ff', color: '#0369a1', textAlign: 'center' }}

                      title={`Base: ${inr2(calcBreakdown.rows.find((r) => r.model_code === 'DFFU')?.unit_rate ?? 0)} + Trans/Inst/Acc: ${inr2(calcBreakdown.rows.find((r) => r.model_code === 'DFFU')?.transportation ?? 0)}${extraAmount > 0 ? ` + Extra: ${inr2(extraAmount)}` : ''}`}

                    >

                      {renderLiveVal(calcBreakdown.rows.find((r) => r.model_code === 'DFFU')?.total_unit_rate ?? (dffuModel?.unitRate ?? activeWb.num('Total cal', 'D16')))}

                    </td>

                    <td className="col-amount text-center font-mono font-bold text-green" style={{ background: '#f0fdf4', textAlign: 'center' }}>

                      {renderLiveVal(calcBreakdown.rows.find((r) => r.model_code === 'DFFU')?.total_price ?? (dffuModel?.amount ?? activeWb.num('Total cal', 'N16')))}

                    </td>

                  </>

                )}

              </tr>



              {/* 5. DFMU WITH DOOR (Qty editable; ROW=Bay*2; D=DFMU+30; others linked to DFMU) */}

              <tr className="excel-row linked-row">

                <td className="col-model">

                  <div className="model-tag-box">

                    <strong>DFMU-D</strong>

                    <span className="sub-model-pill">With Door</span>

                  </div>

                </td>

                <td className="col-spec">{renderLinkedCell(currentDfmuRows, '=Bay*2', 'DFMU-D Rows = Bay × 2')}</td>

                <td className="col-spec">{renderLinkedCell(activeWb.num('Total cal', 'B3'), '=DFMU')}</td>

                <td className="col-dim">{renderLinkedCell(activeWb.num('Total cal', 'C19'), '=DFMU')}</td>

                <td className="col-dim">{renderLinkedCell(activeWb.num('Total cal', 'D19'), '=DFMU')}</td>

                <td className="col-dim highlight-col">{renderLinkedCell(activeWb.num('Total cal', 'E19'), '=DFMU+30')}</td>

                <td className="col-gauge">{renderLinkedCell(activeWb.num('Total cal', 'F19'), '=DFMU')}</td>

                <td className="col-gauge">{renderLinkedCell(activeWb.num('Total cal', 'G19'), '=DFMU')}</td>

                <td className="col-gauge">{renderLinkedCell(activeWb.num('Total cal', 'J19'), '=DFMU')}</td>

                <td className="col-spec">{renderLinkedCell(activeWb.num('Total cal', 'I19'), '=DFMU')}</td>

                <td className="col-gauge">{renderLinkedCell(activeWb.num('Total cal', 'L19'), '=DFMU')}</td>

                {isAdminOrOwner && (

                  <>

                    <td className="col-rate highlight-rate">{renderLinkedCell(activeWb.num('Total cal', 'H3'), '=DFMU')}</td>

                    <td className="col-rate highlight-rate">{renderLinkedCell(activeWb.num('Total cal', 'M3'), '=DFMU')}</td>

                  </>

                )}

                <td className="col-qty highlight-qty">{renderCellInput('Total cal!G20', 1, 0)}</td>

                {isAdminOrOwner && (

                  <>

                    <td

                      className="col-amount text-center font-mono font-bold"

                      style={{ background: '#f0f9ff', color: '#0369a1', textAlign: 'center' }}

                      title={`Base: ${inr2(calcBreakdown.rows.find((r) => r.model_code === 'DFMU-D' || r.model_code === 'DFFU-D')?.unit_rate ?? 0)} + Trans/Inst/Acc: ${inr2(calcBreakdown.rows.find((r) => r.model_code === 'DFMU-D' || r.model_code === 'DFFU-D')?.transportation ?? 0)}${extraAmount > 0 ? ` + Extra: ${inr2(extraAmount)}` : ''}`}

                    >

                      {renderLiveVal(calcBreakdown.rows.find((r) => r.model_code === 'DFMU-D' || r.model_code === 'DFFU-D')?.total_unit_rate ?? (dfmuDModel?.unitRate ?? activeWb.num('Total cal', 'D20')))}

                    </td>

                    <td className="col-amount text-center font-mono font-bold text-green" style={{ background: '#f0fdf4', textAlign: 'center' }}>

                      {renderLiveVal(calcBreakdown.rows.find((r) => r.model_code === 'DFMU-D' || r.model_code === 'DFFU-D')?.total_price ?? (dfmuDModel?.amount ?? activeWb.num('Total cal', 'N20')))}

                    </td>

                  </>

                )}

              </tr>

            </tbody>

            <tfoot>

              <tr className="excel-foot-row">

                <td colSpan={isAdminOrOwner ? 13 : 11} className="font-bold text-muted text-center" style={{ textAlign: 'center' }}>

                  {isAdminOrOwner ? 'Total Units & Total Value:' : 'Total Units:'}

                </td>

                <td className="col-qty text-center font-bold text-navy font-mono" style={{ fontSize: 13, background: '#fef3c7', textAlign: 'center' }}>

                  {(summary?.models || []).reduce((acc, m) => acc + m.qty, 0)} nos

                </td>

                {isAdminOrOwner && (

                  <>

                    <td className="col-amount text-center text-muted" style={{ textAlign: 'center' }}>—</td>

                    <td className="col-amount text-center font-mono font-bold text-green" style={{ fontSize: 15, background: '#dcfce7', textAlign: 'center' }}>

                      {inr2(calcBreakdown.rows.reduce((sum, r) => sum + r.total_price, 0))}

                    </td>

                  </>

                )}

              </tr>

            </tfoot>

          </table>

        </div>
        )}



        {/* Clean All Systems Overview & Comparison Card (Shown whenever multiple systems exist) */}

        {systems.length > 1 && (

          <div style={{ marginTop: 12, padding: '12px 14px', background: '#f8fafc', borderRadius: 8, border: '1px solid #e2e8f0' }}>

            <div className="row between mb-2">

              <span className="tiny font-bold text-navy" style={{ textTransform: 'uppercase', letterSpacing: '0.05em', fontSize: 11 }}>

                📦 All Systems Combined Quotation Summary ({systems.length} Systems)

              </span>

              <span className="chip primary sm font-bold" style={{ fontSize: 10 }}>

                Single Shared Transport &amp; Labour across all {totalCombinedBodies} Bodies

              </span>

            </div>

            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(280px, 1fr))', gap: 10 }}>

              {compiledSets.map((s, idx) => (

                <div

                  key={s.id}

                  onClick={() => handleSwitchSystem(idx)}

                  style={{

                    padding: '8px 12px',

                    borderRadius: 6,

                    border: idx === activeSystemIdx ? '2px solid #2563eb' : '1px solid #cbd5e1',

                    background: idx === activeSystemIdx ? '#eff6ff' : '#ffffff',

                    cursor: 'pointer',

                  }}

                >

                  <div className="row between">

                    <strong style={{ fontSize: 12 }}>{s.system_title}</strong>

                    <span className="chip sm" style={{ fontSize: 10 }}>{s.set_label}</span>

                  </div>

                  <div className="row between mt-1">

                    <span className="tiny muted">Rate: {inr2(s.rate)}{s.quantity > 1 ? ' / SET' : ''}</span>

                    <strong className="text-green" style={{ fontSize: 12 }}>Total: {inr2(s.amount)}</strong>

                  </div>

                </div>

              ))}

            </div>

            <div style={{ display: 'flex', flexDirection: 'column', gap: 4, marginTop: 10, paddingTop: 10, borderTop: '1px solid #cbd5e1' }}>

              <div className="row between">

                <span className="tiny font-bold text-muted">Combined All Systems Total (Before GST):</span>

                <strong className="font-mono" style={{ fontSize: 13, color: '#0f172a' }}>

                  {inr2(compiledSets.reduce((sum, s) => sum + s.amount, 0))}

                </strong>

              </div>

              {!specialDiscount && (
                <div className="row between">

                  <span className="tiny text-muted">GST @ 18%:</span>

                  <span className="font-mono tiny font-bold text-muted">

                    +{inr2(compiledSets.reduce((sum, s) => sum + s.amount, 0) * 0.18)}

                  </span>

                </div>
              )}

              <div className="row between pt-1" style={{ borderTop: '1px dashed #cbd5e1' }}>

                <strong style={{ fontSize: 13, color: '#166534' }}>Grand Total ({specialDiscount ? 'Final Amount' : 'Sales with GST'}):</strong>

                <strong className="font-mono text-green" style={{ fontSize: 15 }}>

                  {inr2(Math.round(compiledSets.reduce((sum, s) => sum + s.amount, 0) * (specialDiscount ? 1 : 1.18)))}

                </strong>

              </div>

            </div>

          </div>

        )}

      </div>



      {/* ------------------------------------------------ Bottom Split: Charges & Invoice */}

      <div className={`h-bottom-row ${!isAdminOrOwner ? 'staff-bottom-row' : ''}`}>

        {/* Additional Charges & Rates */}

        <div className="card h-charges-card">

          <div className="row between mb-2">

            <h4 className="h-card-subhead" style={{ margin: 0 }}>Labour, Transport &amp; Surcharges</h4>

            {systems.length > 1 && (

              <span className="chip primary sm font-bold" style={{ fontSize: 9.5 }}>

                Shared across all {systems.length} systems ({totalCombinedBodies} bodies)

              </span>

            )}

          </div>

          <div className="h-charges-grid">

            <div className="h-charge-item">

              <label>Labour per Body (₹)</label>

              {renderCellInput('Total cal!B49', 10, 0, '₹', 120)}

            </div>

            <div className="h-charge-item">
              <label>Transport / Freight (₹)</label>
              {renderCellInput('Total cal!N24', 100, 0, '₹', 120)}
              {(activeSysQty > 1 || systems.length > 1) && summary?.transport !== undefined && (
                <div style={{ fontSize: '10px', color: '#64748b', marginTop: '2px' }}>
                  ({inr2(summary.transport)}/Set)
                </div>
              )}
            </div>

            <div className="h-charge-item">
              <label>Accommodation (₹)</label>
              {renderCellInput('Total cal!N25', 100, 0, '₹', 120)}
              {(activeSysQty > 1 || systems.length > 1) && summary?.accommodation !== undefined && (
                <div style={{ fontSize: '10px', color: '#64748b', marginTop: '2px' }}>
                  ({inr2(summary.accommodation)}/Set)
                </div>
              )}
            </div>

            <div className="h-charge-item">

              <label>Other Extra Amount {systems.length > 1 ? `(${activeSysName})` : ''} (₹)</label>

              <input

                type="number"

                min={0}

                step={100}

                value={extraAmount === 0 ? '' : extraAmount}

                disabled={isApprovedLocked || isStaffRateLocked || !isEditingMode}

                placeholder="0"

                onChange={(e) => {

                  const val = Math.max(0, parseFloat(e.target.value) || 0)

                  setExtraAmount(val)

                }}

                className="cell-num-input font-bold"

                style={{ width: '100%', borderColor: extraAmount > 0 ? '#2563eb' : undefined }}

              />

            </div>

          </div>



          <div className="h-cost-breakdown-strip">

            <div className="cost-mini-item">

              <div className="row between" style={{ marginBottom: 2 }}>

                <span className="c-lbl">Installation</span>

                <label style={{ display: 'inline-flex', alignItems: 'center', gap: 4, cursor: (isApprovedLocked || isStaffRateLocked || !isEditingMode) ? 'not-allowed' : 'pointer', margin: 0 }}>

                  <input

                    type="checkbox"

                    checked={includeInstallation}

                    disabled={isApprovedLocked || isStaffRateLocked || !isEditingMode}

                    onChange={(e) => setIncludeInstallation(e.target.checked)}

                    style={{ cursor: isApprovedLocked ? 'not-allowed' : 'pointer', width: 13, height: 13 }}

                  />

                  <span className="tiny font-bold" style={{ fontSize: 9.5, color: includeInstallation ? '#2563eb' : '#94a3b8' }}>

                    {includeInstallation ? 'Including' : 'At your scope'}

                  </span>

                </label>

              </div>

              <strong className="c-val" style={!includeInstallation ? { color: '#94a3b8' } : undefined}>

                {includeInstallation ? inr(summary.installation) : '₹0 (At your scope)'}

              </strong>

            </div>

            <div className="cost-mini-item">

              <span className="c-lbl">Bodies / Compartments</span>

              <strong className="c-val">

                {activeSysQty > 1 ? `${summary.bodies * activeSysQty} (${activeSysQty} Sets)` : (systems.length > 1 ? `${summary.bodies} (Order Total: ${totalCombinedBodies})` : summary.bodies)} / {summary.compartments * activeSysQty}

              </strong>

            </div>

          </div>

          {/* Client Instructions & Project Notes */}
          <div style={{ marginTop: '12px', paddingTop: '10px', borderTop: '1px dashed #cbd5e1' }}>
            <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', marginBottom: '5px' }}>
              <label style={{ fontSize: '11px', fontWeight: 700, color: '#334155', display: 'flex', alignItems: 'center', gap: '5px', margin: 0 }}>
                <span>📝 Internal Quotation Notes &amp; Client Instructions</span>
              </label>
              <span className="chip primary sm" style={{ fontSize: '9.5px', background: '#eff6ff', color: '#1d4ed8', border: '1px solid #bfdbfe', padding: '1px 6px' }}>
                🔒 Team Internal — Never printed on PDF
              </span>
            </div>
            <textarea
              value={projectNotes}
              disabled={isApprovedLocked}
              onChange={(e) => setProjectNotes(e.target.value)}
              placeholder="Write internal staff notes, client instructions, special requirements, delivery timeline, site contacts, discussion logs… (Saved for team & Admin, strictly excluded from customer PDF)"
              rows={3}
              style={{ width: '100%', fontSize: '11.5px', padding: '7px 9px', borderRadius: '6px', border: '1px solid #cbd5e1', background: isApprovedLocked ? '#f8fafc' : '#ffffff', color: '#1e293b', resize: 'vertical', boxSizing: 'border-box', fontFamily: 'inherit', lineHeight: 1.4 }}
            />
          </div>

        </div>



        {/* Quotation & Tax Invoice Breakdown: Admin vs Staff */}

        {isAdminOrOwner ? (

          <div className="card h-summary-card">

            <div className="h-card-header">

              <h4 className="h-card-subhead">Commercial Quotation &amp; Invoice</h4>

              <span className="chip primary sm font-mono">Template v{project.template_version}</span>

            </div>

            <div style={{ overflowX: 'auto', WebkitOverflowScrolling: 'touch', width: '100%' }}>
            <table className="tbl h-tax-tbl">
              <tbody>
                {systems.length > 1 ? (
                  <>
                    {compiledSets.map((s, idx) => {
                      const sQty = s.quantity || 1
                      const sSum = s.summary || summary
                      const sUnitBaseCost = s.breakdown?.totalCostBase || sSum.costBase || 0
                      const sTotalBaseCost = sUnitBaseCost * sQty
                      const isExpanded = !!expandedPerSetBreakdown[idx]
                      const sIncInst = (s as any).includeInstallation ?? includeInstallation
                      const sExtraAmount = Number((s as any).extraAmount ?? sSum.extraAmount ?? 0)
                      const sExtraTotal = sExtraAmount * (sSum.models?.reduce((a: number, m: any) => a + m.qty, 0) || 1)

                      return (
                        <Fragment key={s.id || idx}>
                          <tr
                            onClick={() => togglePerSetBreakdown(idx)}
                            style={{ background: idx === activeSystemIdx ? '#f0f9ff' : undefined, cursor: 'pointer', transition: 'background 0.15s' }}
                            title="Click to toggle 1-Set breakdown details"
                          >
                            <td>
                              <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                                <span style={{ fontWeight: 700, color: '#1e40af', fontSize: '13px' }}>{s.system_title}</span>
                                <span className="chip sm" style={{ fontSize: '10px' }}>{sQty} {s.unit || 'SET'}{sQty > 1 ? 'S' : ''}</span>
                                {idx === activeSystemIdx && <span className="chip primary xs" style={{ fontSize: '9px' }}>Current System</span>}
                                <span className="chip xs" style={{ fontSize: '9.5px', background: isExpanded ? '#1e40af' : '#e0e7ff', color: isExpanded ? '#fff' : '#1e40af', fontWeight: 600, cursor: 'pointer' }}>
                                  {isExpanded ? '▲ Hide 1-Set Breakdown' : '▼ View 1-Set Breakdown'}
                                </span>
                              </div>
                              <div className="tiny muted" style={{ fontSize: '10px', marginTop: '2px' }}>
                                Base Cost: {inr2(sTotalBaseCost)}{sQty > 1 ? ` (${inr2(sUnitBaseCost)} / set)` : ''}
                              </div>
                            </td>
                            <td className="r font-mono font-bold" style={{ verticalAlign: 'middle', fontSize: '13px' }}>
                              {inr2(s.amount)}
                              {sQty > 1 && (
                                <div className="tiny muted" style={{ fontSize: '9.5px', fontWeight: 'normal' }}>
                                  {inr2(s.rate)} / set
                                </div>
                              )}
                            </td>
                          </tr>
                          {isExpanded && (
                            <tr style={{ background: '#f8fafc', borderLeft: '3px solid #3b82f6' }}>
                              <td colSpan={2} style={{ padding: '8px 12px' }}>
                                <div style={{ fontSize: '11px', fontWeight: 700, color: '#1e40af', marginBottom: '6px' }}>
                                  📋 {s.system_title} — Per-Set Breakdown (1 of {sQty} Sets)
                                </div>
                                <table style={{ width: '100%', fontSize: '11px', borderCollapse: 'collapse' }}>
                                  <tbody>
                                    <tr>
                                      <td style={{ color: '#64748b', padding: '2px 0' }}>1-Set Ex-Works Subtotal (N22)</td>
                                      <td className="r font-mono" style={{ padding: '2px 0' }}>{inr2(sSum.subtotal)}</td>
                                    </tr>
                                    <tr>
                                      <td style={{ color: '#64748b', padding: '2px 0' }}>1-Set Transport / Freight (N24)</td>
                                      <td className="r font-mono" style={{ padding: '2px 0' }}>{inr2(sSum.transport)}</td>
                                    </tr>
                                    <tr>
                                      <td style={{ color: '#64748b', padding: '2px 0' }}>1-Set Accommodation (N25)</td>
                                      <td className="r font-mono" style={{ padding: '2px 0' }}>{inr2(sSum.accommodation ?? sSum.accessories)}</td>
                                    </tr>
                                    <tr>
                                      <td style={{ color: '#64748b', padding: '2px 0' }}>1-Set Installation (N23)</td>
                                      <td className="r font-mono" style={{ padding: '2px 0' }}>{sIncInst ? inr2(sSum.installation) : '₹0.00'}</td>
                                    </tr>
                                    {sExtraTotal > 0 && (
                                      <tr>
                                        <td style={{ color: '#64748b', padding: '2px 0' }}>1-Set Other Extra Charges</td>
                                        <td className="r font-mono" style={{ padding: '2px 0' }}>{inr2(sExtraTotal)}</td>
                                      </tr>
                                    )}
                                    <tr style={{ borderTop: '1px dashed #cbd5e1', fontWeight: 600 }}>
                                      <td style={{ padding: '3px 0', color: '#334155' }}>1-Set Direct Cost Base</td>
                                      <td className="r font-mono" style={{ padding: '3px 0' }}>{inr2(sUnitBaseCost)}</td>
                                    </tr>
                                    <tr>
                                      <td style={{ color: '#2563eb', padding: '2px 0' }}>1-Set Profit Margin ({profitPct}%)</td>
                                      <td className="r font-mono" style={{ color: '#2563eb', padding: '2px 0' }}>+{inr2(sUnitBaseCost * (profitPct / 100))}</td>
                                    </tr>
                                    <tr>
                                      <td style={{ color: '#334155', padding: '2px 0' }}>1-Set Subtotal with Profit</td>
                                      <td className="r font-mono" style={{ padding: '2px 0' }}>{inr2(s.pre_discount_rate)}</td>
                                    </tr>
                                    {discountPct > 0 && (
                                      <tr>
                                        <td style={{ color: '#dc2626', padding: '2px 0' }}>1-Set Discount ({discountPct}%)</td>
                                        <td className="r font-mono" style={{ color: '#dc2626', padding: '2px 0' }}>-{inr2(s.pre_discount_rate - s.rate)}</td>
                                      </tr>
                                    )}
                                    <tr style={{ borderTop: '1px dashed #cbd5e1', fontWeight: 700 }}>
                                      <td style={{ padding: '3px 0', color: '#0f172a' }}>1-Set Subtotal Before GST</td>
                                      <td className="r font-mono" style={{ padding: '3px 0' }}>{inr2(s.rate)}</td>
                                    </tr>
                                    <tr>
                                      <td style={{ color: '#64748b', padding: '2px 0' }}>1-Set GST (18%)</td>
                                      <td className="r font-mono" style={{ padding: '2px 0' }}>{inr2(s.rate * 0.18)}</td>
                                    </tr>
                                    <tr style={{ fontWeight: 700, color: '#15803d' }}>
                                      <td style={{ padding: '3px 0' }}>1-Set Total Quotation Value</td>
                                      <td className="r font-mono" style={{ padding: '3px 0' }}>{inr2(Math.round(s.rate * 1.18))}</td>
                                    </tr>
                                  </tbody>
                                </table>
                              </td>
                            </tr>
                          )}
                        </Fragment>
                      )
                    })}
                    <tr className="subtotal-row" style={{ background: '#f8fafc', borderTop: '1.5px solid #cbd5e1' }}>
                      <td>
                        <strong>Total Direct Cost Base ({systems.length} Systems)</strong>
                      </td>
                      <td className="r font-mono font-bold">{inr2(allSystemsTotals.costBase)}</td>
                    </tr>
                    <tr className="profit-row">
                      <td className="wide-control-cell">
                        <div className="profit-margin-control">
                          <div className="margin-title">
                            <strong>Profit Margin (All Systems)</strong>
                          </div>
                          <div className="margin-input-wrap">
                            <input
                              type="number"
                              className="margin-num-input"
                              value={profitInput}
                              disabled={isApprovedLocked}
                              min={0}
                              max={200}
                              step={1}
                              onChange={(e) => handleProfitInputChange(e.target.value)}
                              onBlur={handleProfitInputBlur}
                            />
                            <span className="margin-pct-tag">%</span>
                          </div>
                        </div>
                      </td>
                      <td className="r font-mono font-bold text-blue" style={{ verticalAlign: 'middle', fontSize: '13px' }}>
                        +{inr2(allSystemsTotals.profitAmount)}
                      </td>
                    </tr>
                    <tr>
                      <td>
                        <strong>Subtotal with Profit</strong>
                      </td>
                      <td className="r font-mono font-bold">{inr2(allSystemsTotals.subtotalWithProfit)}</td>
                    </tr>
                    <tr className="discount-row">
                      <td className="wide-control-cell">
                        <div className="profit-margin-control">
                          <div className="margin-title">
                            <strong>Discount (All Systems)</strong>
                          </div>
                          <div className="margin-input-wrap discount-border">
                            <input
                              type="number"
                              className="margin-num-input discount-text"
                              value={discountInput}
                              disabled={isApprovedLocked}
                              min={0}
                              max={100}
                              step={1}
                              onChange={(e) => handleDiscountInputChange(e.target.value)}
                              onBlur={handleDiscountInputBlur}
                            />
                            <span className="margin-pct-tag discount-tag">%</span>
                          </div>
                        </div>
                        {discountRequest?.status === 'pending' && (
                          <div style={{ marginTop: '6px', fontSize: '11.5px', color: '#1e40af', display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap' }}>
                            <span>⏳ Staff @{discountRequest.requested_by} requested {discountRequest.requested_pct}% discount:</span>
                            <button
                              type="button"
                              className="btn primary xs"
                              style={{ padding: '2px 8px', fontSize: '11px', background: '#16a34a', border: 'none' }}
                              onClick={handleApproveDiscountRequest}
                            >
                              Approve
                            </button>
                            <button
                              type="button"
                              className="btn danger xs"
                              style={{ padding: '2px 8px', fontSize: '11px', border: 'none' }}
                              onClick={handleRejectDiscountRequest}
                            >
                              Reject
                            </button>
                          </div>
                        )}
                      </td>
                      <td className="r font-mono font-bold text-danger" style={{ verticalAlign: 'middle', fontSize: '13px' }}>
                        -{inr2(allSystemsTotals.discountAmount)}
                      </td>
                    </tr>
                    <tr className="subtotal-row">
                      <td>
                        <strong>Subtotal Before GST (All Systems)</strong>
                      </td>
                      <td className="r font-mono font-bold">{renderLiveVal(allSystemsTotals.beforeGst)}</td>
                    </tr>
                    {renderGstSummaryRow('GST (18%)', allSystemsTotals.beforeGst, allSystemsTotals.gst)}
                    <tr>
                      <td colSpan={2} style={{ padding: '5px 10px', background: '#f8fafc' }}>
                        <label
                          style={{ display: 'inline-flex', alignItems: 'center', gap: 6, cursor: 'pointer', fontSize: 11.5, fontWeight: 600, color: '#334155', margin: 0 }}
                          title="Special Discount (Owner & Admin Only)"
                        >
                          <input
                            type="checkbox"
                            checked={specialDiscount}
                            onChange={(e) => setSpecialDiscount(e.target.checked)}
                            style={{ width: 13, height: 13, cursor: 'pointer' }}
                          />
                          <span>Special Discount</span>
                        </label>
                      </td>
                    </tr>
                    <tr className="final-sales-row" style={{ background: '#ecfdf5', borderTop: '2px solid #10b981' }}>
                      <td>
                        <div style={{ display: 'flex', flexDirection: 'column' }}>
                          <strong style={{ color: '#065f46', fontSize: '14px' }}>Combined Total Quotation Value ({systems.length} Systems)</strong>
                          <span
                            className="tiny"
                            style={{
                              fontSize: '10.5px',
                              color: specialDiscount ? '#b91c1c' : '#64748b',
                              fontWeight: specialDiscount ? 700 : 400,
                            }}
                          >
                            {specialDiscount
                              ? 'GST Not Included — 18% GST is not added to this total'
                              : 'Combined Quotation Value (Inc. 18% GST)'}
                          </span>
                        </div>
                      </td>
                      <td className="r font-mono font-bold text-green" style={{ fontSize: 20, color: '#047857' }}>
                        {renderLiveVal(allSystemsTotals.sales, inr)}
                      </td>
                    </tr>
                  </>
                ) : (
                  <>
                    {compiledSets[0] && (
                      <Fragment>
                        <tr
                          onClick={() => togglePerSetBreakdown(0)}
                          style={{ background: '#f0f9ff', cursor: 'pointer', transition: 'background 0.15s' }}
                          title="Click to toggle 1-Set breakdown details"
                        >
                          <td>
                            <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                              <span style={{ fontWeight: 700, color: '#1e40af', fontSize: '13px' }}>
                                {compiledSets[0].system_title || 'SYSTEM A'}
                              </span>
                              <span className="chip sm" style={{ fontSize: '10px' }}>
                                {compiledSets[0].quantity} {compiledSets[0].unit || 'SET'}{compiledSets[0].quantity > 1 ? 'S' : ''}
                              </span>
                              <span className="chip xs" style={{ fontSize: '9.5px', background: expandedPerSetBreakdown[0] ? '#1e40af' : '#e0e7ff', color: expandedPerSetBreakdown[0] ? '#fff' : '#1e40af', fontWeight: 600, cursor: 'pointer' }}>
                                {expandedPerSetBreakdown[0] ? '▲ Hide 1-Set Breakdown' : '▼ View 1-Set Breakdown'}
                              </span>
                            </div>
                            <div className="tiny muted" style={{ fontSize: '10px', marginTop: '2px' }}>
                              Base Cost: {inr2((compiledSets[0].breakdown?.totalCostBase || summary.costBase || 0) * (compiledSets[0].quantity || 1))}
                              {compiledSets[0].quantity > 1 && ` (${inr2(compiledSets[0].breakdown?.totalCostBase || summary.costBase || 0)} / set)`}
                            </div>
                          </td>
                          <td className="r font-mono font-bold" style={{ verticalAlign: 'middle', fontSize: '13px' }}>
                            {inr2(compiledSets[0].amount)}
                            {compiledSets[0].quantity > 1 && (
                              <div className="tiny muted" style={{ fontSize: '9.5px', fontWeight: 'normal' }}>
                                {inr2(compiledSets[0].rate)} / set
                              </div>
                            )}
                          </td>
                        </tr>
                        {expandedPerSetBreakdown[0] && (
                          <tr style={{ background: '#f8fafc', borderLeft: '3px solid #3b82f6' }}>
                            <td colSpan={2} style={{ padding: '8px 12px' }}>
                              <div style={{ fontSize: '11px', fontWeight: 700, color: '#1e40af', marginBottom: '6px' }}>
                                📋 {compiledSets[0].system_title || 'SYSTEM A'} — Per-Set Breakdown (1 of {compiledSets[0].quantity} Sets)
                              </div>
                              <table style={{ width: '100%', fontSize: '11px', borderCollapse: 'collapse' }}>
                                <tbody>
                                  <tr>
                                    <td style={{ color: '#64748b', padding: '2px 0' }}>1-Set Ex-Works Subtotal (N22)</td>
                                    <td className="r font-mono" style={{ padding: '2px 0' }}>{inr2(summary.subtotal)}</td>
                                  </tr>
                                  <tr>
                                    <td style={{ color: '#64748b', padding: '2px 0' }}>1-Set Transport / Freight (N24)</td>
                                    <td className="r font-mono" style={{ padding: '2px 0' }}>{inr2(summary.transport)}</td>
                                  </tr>
                                  <tr>
                                    <td style={{ color: '#64748b', padding: '2px 0' }}>1-Set Accommodation (N25)</td>
                                    <td className="r font-mono" style={{ padding: '2px 0' }}>{inr2(summary.accommodation ?? summary.accessories)}</td>
                                  </tr>
                                  <tr>
                                    <td style={{ color: '#64748b', padding: '2px 0' }}>1-Set Installation (N23)</td>
                                    <td className="r font-mono" style={{ padding: '2px 0' }}>{includeInstallation ? inr2(summary.installation) : '₹0.00'}</td>
                                  </tr>
                                  {((extraAmount || 0) * (summary?.models?.reduce((a: number, m: any) => a + m.qty, 0) || 1)) > 0 && (
                                    <tr>
                                      <td style={{ color: '#64748b', padding: '2px 0' }}>1-Set Other Extra Charges</td>
                                      <td className="r font-mono" style={{ padding: '2px 0' }}>
                                        {inr2((extraAmount || 0) * (summary?.models?.reduce((a: number, m: any) => a + m.qty, 0) || 1))}
                                      </td>
                                    </tr>
                                  )}
                                  <tr style={{ borderTop: '1px dashed #cbd5e1', fontWeight: 600 }}>
                                    <td style={{ padding: '3px 0', color: '#334155' }}>1-Set Direct Cost Base</td>
                                    <td className="r font-mono" style={{ padding: '3px 0' }}>{inr2(summary.costBase)}</td>
                                  </tr>
                                  <tr>
                                    <td style={{ color: '#2563eb', padding: '2px 0' }}>1-Set Profit Margin ({profitPct}%)</td>
                                    <td className="r font-mono" style={{ color: '#2563eb', padding: '2px 0' }}>+{inr2(summary.costBase * (profitPct / 100))}</td>
                                  </tr>
                                  <tr>
                                    <td style={{ color: '#334155', padding: '2px 0' }}>1-Set Subtotal with Profit</td>
                                    <td className="r font-mono" style={{ padding: '2px 0' }}>{inr2(summary.subtotalWithProfit)}</td>
                                  </tr>
                                  {discountPct > 0 && (
                                    <tr>
                                      <td style={{ color: '#dc2626', padding: '2px 0' }}>1-Set Discount ({discountPct}%)</td>
                                      <td className="r font-mono" style={{ color: '#dc2626', padding: '2px 0' }}>-{inr2(summary.discountAmount)}</td>
                                    </tr>
                                  )}
                                  <tr style={{ borderTop: '1px dashed #cbd5e1', fontWeight: 700 }}>
                                    <td style={{ padding: '3px 0', color: '#0f172a' }}>1-Set Subtotal Before GST</td>
                                    <td className="r font-mono" style={{ padding: '3px 0' }}>{inr2(summary.beforeGst)}</td>
                                  </tr>
                                  <tr>
                                    <td style={{ color: specialDiscount ? '#b91c1c' : '#64748b', padding: '2px 0' }}>
                                      1-Set GST (18%){specialDiscount ? ' — Not Included (Does not add)' : ''}
                                    </td>
                                    <td className="r font-mono" style={{ padding: '2px 0' }}>
                                      {specialDiscount ? (
                                        <span style={{ textDecoration: 'line-through', color: '#94a3b8' }}>
                                          {inr2(summary.beforeGst * 0.18)}
                                        </span>
                                      ) : (
                                        inr2(summary.gst)
                                      )}
                                    </td>
                                  </tr>
                                  <tr style={{ fontWeight: 700, color: '#15803d' }}>
                                    <td style={{ padding: '3px 0' }}>1-Set Total Quotation Value</td>
                                    <td className="r font-mono" style={{ padding: '3px 0' }}>{inr2(summary.sales)}</td>
                                  </tr>
                                </tbody>
                              </table>
                            </td>
                          </tr>
                        )}
                      </Fragment>
                    )}
                <tr>
                  <td>Ex-Works Subtotal (N22){activeSysQty > 1 ? ` (${activeSysQty} Sets)` : ''}</td>
                  <td className="r font-mono">{renderLiveVal(summary.subtotal * activeSysQty)}</td>
                </tr>

                {/* Packing & Forwarding REMOVED per user request */}

                <tr>

                  <td>Transport / Freight (N24){activeSysQty > 1 ? ` (${activeSysQty} Sets)` : ''}</td>

                  <td className="r font-mono">{renderLiveVal(summary.transport * activeSysQty)}</td>

                </tr>

                <tr>

                  <td>Accommodation (N25){activeSysQty > 1 ? ` (${activeSysQty} Sets)` : ''}</td>

                  <td className="r font-mono">{renderLiveVal((summary.accommodation ?? summary.accessories) * activeSysQty)}</td>

                </tr>

                <tr style={!includeInstallation ? { opacity: 0.75, background: '#f8fafc' } : undefined}>

                  <td>

                    <div className="row between" style={{ alignItems: 'center' }}>

                      <label style={{ display: 'inline-flex', alignItems: 'center', gap: 6, cursor: isApprovedLocked ? 'not-allowed' : 'pointer', margin: 0, fontWeight: 600 }}>

                        <input

                          type="checkbox"

                          checked={includeInstallation}

                          disabled={isApprovedLocked}

                          onChange={(e) => setIncludeInstallation(e.target.checked)}

                          style={{ cursor: isApprovedLocked ? 'not-allowed' : 'pointer', width: 14, height: 14 }}

                        />

                        <span>Installation (N23){activeSysQty > 1 ? ` (${activeSysQty} Sets)` : ''}</span>

                      </label>

                      <span className={`chip sm ${includeInstallation ? 'ok' : 'muted-chip'}`} style={{ fontSize: 9.5 }}>

                        {includeInstallation ? 'Including' : 'At your scope'}

                      </span>

                    </div>

                  </td>

                  <td className="r font-mono">

                    {includeInstallation ? inr2(summary.installation * activeSysQty) : <span className="text-muted">₹0.00</span>}

                  </td>

                </tr>

                {((extraAmount || 0) * (summary?.models?.reduce((a: number, m: any) => a + m.qty, 0) || 1)) > 0 && (
                  <tr>
                    <td>
                      Other Extra Charges{activeSysQty > 1 ? ` (${activeSysQty} Sets)` : ''}
                    </td>
                    <td className="r font-mono">
                      {inr2((extraAmount || 0) * (summary?.models?.reduce((a: number, m: any) => a + m.qty, 0) || 1) * activeSysQty)}
                    </td>
                  </tr>
                )}

                <tr className="subtotal-row">

                  <td>

                    <strong>Direct Cost Base{activeSysQty > 1 ? ` (${activeSysQty} Sets)` : ''}</strong>

                  </td>

                  <td className="r font-mono font-bold">{inr2(summary.costBase * activeSysQty)}</td>

                </tr>

                <tr className="profit-row">

                  <td className="wide-control-cell">

                    <div className="profit-margin-control">

                      <div className="margin-title">

                        <strong>Profit Margin{activeSysQty > 1 ? ` (${activeSysQty} Sets)` : ''}</strong>

                      </div>

                      <div className="margin-input-wrap">

                        <input

                          type="number"

                          className="margin-num-input"

                          value={profitInput}

                          disabled={isApprovedLocked}

                          min={0}

                          max={200}

                          step={1}

                          onChange={(e) => handleProfitInputChange(e.target.value)}

                          onBlur={handleProfitInputBlur}

                        />

                        <span className="margin-pct-tag">%</span>

                      </div>

                    </div>

                  </td>

                  <td className="r font-mono font-bold text-blue" style={{ verticalAlign: 'middle', fontSize: '13px' }}>

                    +{inr2(summary.costBase * activeSysQty * (profitPct / 100))}

                  </td>

                </tr>

                <tr>

                  <td>

                    <strong>Subtotal with Profit{activeSysQty > 1 ? ` (${activeSysQty} Sets)` : ''}</strong>

                  </td>

                  <td className="r font-mono font-bold">{inr2((summary.costBase * activeSysQty) * (1 + profitPct / 100))}</td>

                </tr>

                <tr className="discount-row">

                  <td className="wide-control-cell">

                    <div className="profit-margin-control">

                      <div className="margin-title">

                        <strong>Discount{activeSysQty > 1 ? ` (${activeSysQty} Sets)` : ''}</strong>

                      </div>

                      <div className="margin-input-wrap discount-border">

                        <input

                          type="number"

                          className="margin-num-input discount-text"

                          value={discountInput}

                          disabled={isApprovedLocked}

                          min={0}

                          max={100}

                          step={1}

                          onChange={(e) => handleDiscountInputChange(e.target.value)}

                          onBlur={handleDiscountInputBlur}

                        />

                        <span className="margin-pct-tag discount-tag">%</span>

                      </div>

                    </div>

                    {discountRequest?.status === 'pending' && (

                      <div style={{ marginTop: '6px', fontSize: '11.5px', color: '#1e40af', display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap' }}>

                        <span>⏳ Staff @{discountRequest.requested_by} requested {discountRequest.requested_pct}% discount:</span>

                        <button

                          type="button"

                          className="btn primary xs"

                          style={{ padding: '2px 8px', fontSize: '11px', background: '#16a34a', border: 'none' }}

                          onClick={handleApproveDiscountRequest}

                        >

                          Approve

                        </button>

                        <button

                          type="button"

                          className="btn danger xs"

                          style={{ padding: '2px 8px', fontSize: '11px', border: 'none' }}

                          onClick={handleRejectDiscountRequest}

                        >

                          Reject

                        </button>

                      </div>

                    )}

                  </td>

                  <td className="r font-mono font-bold text-danger" style={{ verticalAlign: 'middle', fontSize: '13px' }}>

                    -{inr2(allSystemsTotals.discountAmount || (summary.discountAmount * activeSysQty))}

                  </td>

                </tr>

                <tr className="subtotal-row">

                  <td>

                    <strong>Subtotal Before GST{activeSysQty > 1 ? ` (${activeSysQty} Sets)` : ''}</strong>

                  </td>

                  <td className="r font-mono font-bold">{renderLiveVal(compiledSets[0]?.amount || (summary.beforeGst * activeSysQty))}</td>

                </tr>

                {renderGstSummaryRow(
                  `GST (18%)${activeSysQty > 1 ? ` (${activeSysQty} Sets)` : ''}`,
                  compiledSets[0]?.amount || (summary.beforeGst * activeSysQty),
                  (compiledSets[0]?.amount || (summary.beforeGst * activeSysQty)) * 0.18,
                )}
                <tr>
                  <td colSpan={2} style={{ padding: '5px 10px', background: '#f8fafc' }}>
                    <label
                      style={{ display: 'inline-flex', alignItems: 'center', gap: 6, cursor: 'pointer', fontSize: 11.5, fontWeight: 600, color: '#334155', margin: 0 }}
                      title="Special Discount (Owner & Admin Only)"
                    >
                      <input
                        type="checkbox"
                        checked={specialDiscount}
                        onChange={(e) => setSpecialDiscount(e.target.checked)}
                        style={{ width: 13, height: 13, cursor: 'pointer' }}
                      />
                      <span>Special Discount</span>
                    </label>
                  </td>
                </tr>

                <tr className="final-sales-row">
                  <td>
                    <div style={{ display: 'flex', flexDirection: 'column' }}>
                      <strong>Total Quotation Value ({activeSysName})</strong>
                      {specialDiscount && (
                        <span className="tiny" style={{ fontSize: '10.5px', color: '#b91c1c', fontWeight: 700 }}>
                          GST Not Included — 18% GST is not added to this total
                        </span>
                      )}
                    </div>
                  </td>
                  <td className="r font-mono font-bold text-green" style={{ fontSize: 18 }}>
                    {renderLiveVal(Math.round((compiledSets[0]?.amount || (summary.beforeGst * activeSysQty)) * (specialDiscount ? 1 : 1.18)), inr)}
                  </td>
                </tr>
                  </>
                )}
              </tbody>

            </table>
            </div>

          </div>

        ) : (

          /* Staff / Member View: Clean Commercial Summary with Discount % and Total Amount */

          <div className="card h-summary-card">

            <div className="h-card-header">

              <h4 className="h-card-subhead">Quotation Commercials</h4>

              <span className="chip primary sm font-mono">Member View</span>

            </div>

            <div style={{ overflowX: 'auto', WebkitOverflowScrolling: 'touch', width: '100%' }}>
            <table className="tbl h-tax-tbl">
              <tbody>
                {systems.length > 1 ? (
                  <>
                    {compiledSets.map((s, idx) => {
                      const sQty = s.quantity || 1
                      const sSum = s.summary || summary
                      const isExpanded = !!expandedPerSetBreakdown[idx]

                      return (
                        <Fragment key={s.id || idx}>
                          <tr
                            onClick={() => togglePerSetBreakdown(idx)}
                            style={{ background: idx === activeSystemIdx ? '#f0f9ff' : undefined, cursor: 'pointer', transition: 'background 0.15s' }}
                            title="Click to toggle 1-Set breakdown details"
                          >
                            <td>
                              <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                                <span style={{ fontWeight: 700, color: '#1e40af' }}>{s.system_title}</span>
                                <span className="chip sm" style={{ fontSize: '10px' }}>{sQty} {s.unit || 'SET'}{sQty > 1 ? 'S' : ''}</span>
                                {idx === activeSystemIdx && <span className="chip primary xs" style={{ fontSize: '9px' }}>Current</span>}
                                <span className="chip xs" style={{ fontSize: '9.5px', background: isExpanded ? '#1e40af' : '#e0e7ff', color: isExpanded ? '#fff' : '#1e40af', fontWeight: 600, cursor: 'pointer' }}>
                                  {isExpanded ? '▲ Hide 1-Set' : '▼ View 1-Set'}
                                </span>
                              </div>
                            </td>
                            <td className="r font-mono font-bold">
                              {inr2(s.amount)}
                              {sQty > 1 && (
                                <div className="tiny muted" style={{ fontSize: '9.5px', fontWeight: 'normal' }}>
                                  {inr2(s.rate)} / set
                                </div>
                              )}
                            </td>
                          </tr>
                          {isExpanded && (
                            <tr style={{ background: '#f8fafc', borderLeft: '3px solid #3b82f6' }}>
                              <td colSpan={2} style={{ padding: '8px 12px' }}>
                                <div style={{ fontSize: '11px', fontWeight: 700, color: '#1e40af', marginBottom: '6px' }}>
                                  📋 {s.system_title} — Per-Set Breakdown (1 of {sQty} Sets)
                                </div>
                                <table style={{ width: '100%', fontSize: '11px', borderCollapse: 'collapse' }}>
                                  <tbody>
                                    <tr>
                                      <td style={{ color: '#64748b', padding: '2px 0' }}>1-Set Base Quotation</td>
                                      <td className="r font-mono" style={{ padding: '2px 0' }}>{inr2(s.pre_discount_rate || sSum.subtotalWithProfit)}</td>
                                    </tr>
                                    {discountPct > 0 && (
                                      <tr>
                                        <td style={{ color: '#dc2626', padding: '2px 0' }}>1-Set Discount ({discountPct}%)</td>
                                        <td className="r font-mono" style={{ color: '#dc2626', padding: '2px 0' }}>-{inr2((s.pre_discount_rate || 0) - (s.rate || 0))}</td>
                                      </tr>
                                    )}
                                    <tr style={{ borderTop: '1px dashed #cbd5e1', fontWeight: 700 }}>
                                      <td style={{ padding: '3px 0', color: '#0f172a' }}>1-Set Subtotal Before GST</td>
                                      <td className="r font-mono" style={{ padding: '3px 0' }}>{inr2(s.rate || sSum.beforeGst)}</td>
                                    </tr>
                                    <tr>
                                      <td style={{ color: '#64748b', padding: '2px 0' }}>1-Set GST (18%)</td>
                                      <td className="r font-mono" style={{ padding: '2px 0' }}>{inr2((s.rate || sSum.beforeGst || 0) * 0.18)}</td>
                                    </tr>
                                    <tr style={{ fontWeight: 700, color: '#15803d' }}>
                                      <td style={{ padding: '3px 0' }}>1-Set Total Quotation Amount</td>
                                      <td className="r font-mono" style={{ padding: '3px 0' }}>{inr2(Math.round((s.rate || sSum.beforeGst || 0) * 1.18))}</td>
                                    </tr>
                                  </tbody>
                                </table>
                              </td>
                            </tr>
                          )}
                        </Fragment>
                      )
                    })}
                    <tr>
                      <td>Base Quotation (All Systems)</td>
                      <td className="r font-mono font-bold">{inr2(allSystemsTotals.subtotalWithProfit)}</td>
                    </tr>
                    <tr className="discount-row">
                      <td className="wide-control-cell">
                        <div className="profit-margin-control">
                          <div className="margin-title">
                            <strong>Discount % (All Systems)</strong>
                          </div>
                          <div className="margin-input-wrap discount-border">
                            <input
                              type="number"
                              className="margin-num-input discount-text"
                              value={discountInput}
                              disabled={isApprovedLocked || isStaffRateLocked}
                              min={0}
                              max={100}
                              step={1}
                              onChange={(e) => handleDiscountInputChange(e.target.value)}
                              onBlur={handleDiscountInputBlur}
                            />
                            <span className="margin-pct-tag discount-tag">%</span>
                          </div>
                        </div>
                        {renderStaffDiscountApprovalBox()}
                      </td>
                      <td className="r font-mono font-bold text-danger" style={{ verticalAlign: 'middle', fontSize: '13px' }}>
                        -{inr2(allSystemsTotals.discountAmount)}
                      </td>
                    </tr>
                    <tr className="subtotal-row">
                      <td>
                        <strong>Subtotal Before GST (All Systems)</strong>
                      </td>
                      <td className="r font-mono font-bold text-navy">{renderLiveVal(allSystemsTotals.beforeGst)}</td>
                    </tr>
                    <tr>
                      <td>GST (18% on Before GST)</td>
                      <td className="r font-mono">{renderLiveVal(allSystemsTotals.gst)}</td>
                    </tr>
                    <tr className="final-sales-row" style={{ background: '#ecfdf5', borderTop: '2px solid #10b981' }}>
                      <td>
                        <strong style={{ fontSize: 14 }}>Combined Total Quotation Amount ({systems.length} Systems)</strong>
                      </td>
                      <td className="r font-mono font-bold text-green" style={{ fontSize: 20, color: '#047857' }}>
                        {renderLiveVal(allSystemsTotals.sales, inr)}
                      </td>
                    </tr>
                  </>
                ) : (
                  <>
                    {compiledSets[0] && (
                      <Fragment>
                        <tr
                          onClick={() => togglePerSetBreakdown(0)}
                          style={{ background: '#f0f9ff', cursor: 'pointer', transition: 'background 0.15s' }}
                          title="Click to toggle 1-Set breakdown details"
                        >
                          <td>
                            <div style={{ display: 'flex', alignItems: 'center', gap: '8px', flexWrap: 'wrap' }}>
                              <span style={{ fontWeight: 700, color: '#1e40af' }}>
                                {compiledSets[0].system_title || 'SYSTEM A'}
                              </span>
                              <span className="chip sm" style={{ fontSize: '10px' }}>
                                {compiledSets[0].quantity} {compiledSets[0].unit || 'SET'}{compiledSets[0].quantity > 1 ? 'S' : ''}
                              </span>
                              <span className="chip xs" style={{ fontSize: '9.5px', background: expandedPerSetBreakdown[0] ? '#1e40af' : '#e0e7ff', color: expandedPerSetBreakdown[0] ? '#fff' : '#1e40af', fontWeight: 600, cursor: 'pointer' }}>
                                {expandedPerSetBreakdown[0] ? '▲ Hide 1-Set Breakdown' : '▼ View 1-Set Breakdown'}
                              </span>
                            </div>
                          </td>
                          <td className="r font-mono font-bold">
                            {inr2(compiledSets[0].amount)}
                            {compiledSets[0].quantity > 1 && (
                              <div className="tiny muted" style={{ fontSize: '9.5px', fontWeight: 'normal' }}>
                                {inr2(compiledSets[0].rate)} / set
                              </div>
                            )}
                          </td>
                        </tr>
                        {expandedPerSetBreakdown[0] && (
                          <tr style={{ background: '#f8fafc', borderLeft: '3px solid #3b82f6' }}>
                            <td colSpan={2} style={{ padding: '8px 12px' }}>
                              <div style={{ fontSize: '11px', fontWeight: 700, color: '#1e40af', marginBottom: '6px' }}>
                                📋 {compiledSets[0].system_title || 'SYSTEM A'} — Per-Set Breakdown (1 of {compiledSets[0].quantity} Sets)
                              </div>
                              <table style={{ width: '100%', fontSize: '11px', borderCollapse: 'collapse' }}>
                                <tbody>
                                  <tr>
                                    <td style={{ color: '#64748b', padding: '2px 0' }}>1-Set Base Quotation</td>
                                    <td className="r font-mono" style={{ padding: '2px 0' }}>{inr2(summary.subtotalWithProfit)}</td>
                                  </tr>
                                  {discountPct > 0 && (
                                    <tr>
                                      <td style={{ color: '#dc2626', padding: '2px 0' }}>1-Set Discount ({discountPct}%)</td>
                                      <td className="r font-mono" style={{ color: '#dc2626', padding: '2px 0' }}>-{inr2(summary.discountAmount)}</td>
                                    </tr>
                                  )}
                                  <tr style={{ borderTop: '1px dashed #cbd5e1', fontWeight: 700 }}>
                                    <td style={{ padding: '3px 0', color: '#0f172a' }}>1-Set Subtotal Before GST</td>
                                    <td className="r font-mono" style={{ padding: '3px 0' }}>{inr2(summary.beforeGst)}</td>
                                  </tr>
                                  <tr>
                                    <td style={{ color: specialDiscount ? '#b91c1c' : '#64748b', padding: '2px 0' }}>
                                      1-Set GST (18%){specialDiscount ? ' — Not Included (Does not add)' : ''}
                                    </td>
                                    <td className="r font-mono" style={{ padding: '2px 0' }}>
                                      {specialDiscount ? (
                                        <span style={{ textDecoration: 'line-through', color: '#94a3b8' }}>
                                          {inr2(summary.beforeGst * 0.18)}
                                        </span>
                                      ) : (
                                        inr2(summary.gst)
                                      )}
                                    </td>
                                  </tr>
                                  <tr style={{ fontWeight: 700, color: '#15803d' }}>
                                    <td style={{ padding: '3px 0' }}>1-Set Total Quotation Amount</td>
                                    <td className="r font-mono" style={{ padding: '3px 0' }}>{inr2(summary.sales)}</td>
                                  </tr>
                                </tbody>
                              </table>
                            </td>
                          </tr>
                        )}
                      </Fragment>
                    )}
                <tr>
                  <td>Base Quotation{activeSysQty > 1 ? ` (${activeSysQty} Sets)` : ''}</td>
                  <td className="r font-mono font-bold">{inr2(compiledSets[0]?.pre_discount_amount || (summary.subtotalWithProfit * activeSysQty))}</td>
                </tr>

                <tr className="discount-row">

                  <td className="wide-control-cell">

                    <div className="profit-margin-control">

                      <div className="margin-title">

                        <strong>Discount %{activeSysQty > 1 ? ` (${activeSysQty} Sets)` : ''}</strong>

                      </div>

                      <div className="margin-input-wrap discount-border">

                        <input

                          type="number"

                          className="margin-num-input discount-text"

                          value={discountInput}

                          disabled={isApprovedLocked || isStaffRateLocked}

                          min={0}

                          max={100}

                          step={1}

                          onChange={(e) => handleDiscountInputChange(e.target.value)}

                          onBlur={handleDiscountInputBlur}

                        />

                        <span className="margin-pct-tag discount-tag">%</span>

                      </div>

                    </div>



                    {renderStaffDiscountApprovalBox()}

                  </td>

                  <td className="r font-mono font-bold text-danger" style={{ verticalAlign: 'middle', fontSize: '13px' }}>

                    -{inr2(allSystemsTotals.discountAmount || ((compiledSets[0]?.pre_discount_amount || (summary.subtotalWithProfit * activeSysQty)) - (compiledSets[0]?.amount || (summary.beforeGst * activeSysQty))))}

                  </td>

                </tr>

                <tr className="subtotal-row">

                  <td>

                    <strong>Subtotal Before GST{activeSysQty > 1 ? ` (${activeSysQty} Sets)` : ''}</strong>

                  </td>

                  <td className="r font-mono font-bold text-navy">{renderLiveVal(compiledSets[0]?.amount || (summary.beforeGst * activeSysQty))}</td>

                </tr>

                {renderGstSummaryRow(
                  `GST (18% on Before GST)${activeSysQty > 1 ? ` (${activeSysQty} Sets)` : ''}`,
                  compiledSets[0]?.amount || (summary.beforeGst * activeSysQty),
                  (compiledSets[0]?.amount || (summary.beforeGst * activeSysQty)) * 0.18,
                )}

                <tr className="final-sales-row">

                  <td>

                    <strong style={{ fontSize: 14 }}>Total Quotation Amount ({activeSysName})</strong>
                  </td>
                  <td className="r font-mono font-bold text-green" style={{ fontSize: 20 }}>
                    {renderLiveVal(Math.round((compiledSets[0]?.amount || (summary.beforeGst * activeSysQty)) * (specialDiscount ? 1 : 1.18)), inr)}
                  </td>
                </tr>
                  </>
                )}
              </tbody>

            </table>
            </div>

          </div>

        )}

      </div>



              {/* ------------------------------------------------ Cut-to-Cut Sheet Breakdown for Admin */}

        {isAdminOrOwner && c2cSummary && (

          <div

            className="card c2c-bottom-sheets-card"

            style={{

              marginTop: '16px',

              padding: '16px 20px',

              border: '1.5px solid #d8b4fe',

              background: '#fdf4ff',

              borderRadius: '8px',

            }}

          >

            <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', marginBottom: '14px', flexWrap: 'wrap', gap: '8px' }}>

              <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>

                <span style={{ fontSize: '20px' }}>✂️</span>

                <div>

                  <h4 style={{ margin: 0, fontSize: '14px', fontWeight: 700, color: '#581c87', display: 'flex', alignItems: 'center', gap: 8 }}>

                    Cut-to-Cut Full Sheet Breakdown (All Sheets)
                    {serverCalculating && (
                      <span className="kpi-calculating-watermark">
                        <span className="spinner xs" style={{ width: 10, height: 10 }} /> Recalculating…
                      </span>
                    )}

                  </h4>

                  <span className="tiny muted">

                    Evaluated internal cost sheets driven live by your project matrix inputs.

                  </span>

                </div>

              </div>

              <div style={{ display: 'flex', gap: '8px', flexWrap: 'wrap' }}>
                <button
                  type="button"
                  className="btn primary sm"
                  style={{ background: '#7c3aed', borderColor: '#6d28d9', color: '#fff', fontSize: '12px', display: 'inline-flex', alignItems: 'center', gap: '6px' }}
                  onClick={handleNavigateToSheets}
                >
                  {Icon.grid} Open 15-Sheet Detail Grid
                </button>
                <button
                  type="button"
                  className="btn sm"
                  disabled={serverCalculating || !summary?.sales || summary.sales <= 0}
                  style={{
                    background: serverCalculating || !summary?.sales || summary.sales <= 0 ? '#94a3b8' : '#0284c7',
                    borderColor: serverCalculating || !summary?.sales || summary.sales <= 0 ? '#94a3b8' : '#0369a1',
                    color: '#fff',
                    fontSize: '12px',
                    display: 'inline-flex',
                    alignItems: 'center',
                    gap: '6px',
                    fontWeight: 600,
                    cursor: serverCalculating || !summary?.sales || summary.sales <= 0 ? 'not-allowed' : 'pointer',
                  }}
                  onClick={handleDownloadActualExcel}
                  title={
                    serverCalculating
                      ? 'Calculating latest rates from server. Please wait…'
                      : !summary?.sales || summary.sales <= 0
                      ? 'Wait for calculations to complete before downloading'
                      : 'Download Actual Quotation Excel spreadsheet (.xlsx) with all 15 sheets and calculated quotation rates'
                  }
                >
                  {serverCalculating ? '⏳ Calculating...' : '📥 Download Actual Excel (.xlsx)'}
                </button>
                <button
                  type="button"
                  className="btn sm"
                  disabled={serverCalculating || !summary?.sales || summary.sales <= 0}
                  style={{
                    background: serverCalculating || !summary?.sales || summary.sales <= 0 ? '#94a3b8' : '#15803d',
                    borderColor: serverCalculating || !summary?.sales || summary.sales <= 0 ? '#94a3b8' : '#166534',
                    color: '#fff',
                    fontSize: '12px',
                    display: 'inline-flex',
                    alignItems: 'center',
                    gap: '6px',
                    fontWeight: 600,
                    cursor: serverCalculating || !summary?.sales || summary.sales <= 0 ? 'not-allowed' : 'pointer',
                  }}
                  onClick={handleDownloadC2CExcel}
                  title={
                    serverCalculating
                      ? 'Calculating latest rates from server. Please wait…'
                      : !summary?.sales || summary.sales <= 0
                      ? 'Wait for calculations to complete before downloading'
                      : 'Download Cut-to-Cut Excel spreadsheet (.xlsx) with all sheets and C2C calculations at E26:G28'
                  }
                >
                  {serverCalculating ? '⏳ Calculating...' : '📥 Download C2C Excel (.xlsx)'}
                </button>
              </div>

            </div>



            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))', gap: '12px' }}>

              <div style={{ background: '#fff', padding: '12px 16px', borderRadius: '10px', border: '1px solid #e2e8f0' }}>

                <div style={{ fontSize: '11px', color: '#64748b', fontWeight: 600 }}>C2C Ex-Works Total (N22)</div>

                <div style={{ fontSize: '15px', fontWeight: 700, color: '#0f172a', fontFamily: 'monospace' }}>{inr2(c2cSummary.subtotal)}</div>

              </div>

              <div style={{ background: '#fff', padding: '12px 16px', borderRadius: '10px', border: '1px solid #e2e8f0' }}>

                <div style={{ fontSize: '11px', color: '#64748b', fontWeight: 600 }}>C2C Steel Weight (J44)</div>

                <div style={{ fontSize: '15px', fontWeight: 700, color: '#0f172a', fontFamily: 'monospace' }}>{kg(c2cSummary.totalWeight)}</div>

              </div>

              <div style={{ background: '#fff', padding: '12px 16px', borderRadius: '10px', border: '1px solid #e2e8f0' }}>

                <div style={{ fontSize: '11px', color: '#64748b', fontWeight: 600 }}>C2C Weight + Mach (J45)</div>

                <div style={{ fontSize: '15px', fontWeight: 700, color: '#0f172a', fontFamily: 'monospace' }}>{kg(c2cSummary.weightWithMachine)}</div>

              </div>

              <div style={{ background: '#fff', padding: '12px 16px', borderRadius: '10px', border: '1px solid #e2e8f0' }}>

                <div style={{ fontSize: '11px', color: '#64748b', fontWeight: 600 }}>C2C Total Labour (N50)</div>

                <div style={{ fontSize: '15px', fontWeight: 700, color: '#0f172a', fontFamily: 'monospace' }}>{inr2(c2cSummary.labourSubtotal)}</div>

              </div>

              <div style={{ background: '#fff', padding: '12px 16px', borderRadius: '10px', border: '1px solid #e2e8f0' }}>

                <div style={{ fontSize: '11px', color: '#64748b', fontWeight: 600 }}>C2C Powder Coating (E39)</div>

                <div style={{ fontSize: '15px', fontWeight: 700, color: '#0f172a', fontFamily: 'monospace' }}>{inr2(c2cSummary.powderTotal)}</div>

              </div>

              <div style={{ background: '#fff', padding: '12px 16px', borderRadius: '10px', border: '1px solid #e2e8f0' }}>

                <div style={{ fontSize: '11px', color: '#64748b', fontWeight: 600 }}>C2C Direct Cost Base</div>

                <div style={{ fontSize: '15px', fontWeight: 700, color: '#0f172a', fontFamily: 'monospace' }}>{inr2(c2cSummary.costBase)}</div>

                <div style={{ fontSize: '9.5px', color: '#64748b', marginTop: '3px' }}>
                  Ex-Works ({inr(c2cSummary.subtotal)}) + Trans ({inr(c2cSummary.transport || 0)}) + Acc ({inr(c2cSummary.accommodation || 0)}) + Inst ({inr(c2cSummary.installation || 0)}){(c2cSummary.extraAmount || 0) > 0 ? ` + Extra (${inr((c2cSummary.extraAmount || 0) * (c2cSummary.models?.reduce((a, m) => a + m.qty, 0) || 1))})` : ''}
                </div>

              </div>

            </div>



            {/* Models Table for C2C */}

            <div style={{ marginTop: '12px', overflowX: 'auto' }}>

              <table className="tbl" style={{ width: '100%', fontSize: '12px', background: '#fff', borderRadius: '10px', border: '1px solid #e2e8f0' }}>

                <thead>

                  <tr style={{ background: '#f8fafc', color: '#475569', textAlign: 'left' }}>

                    <th style={{ padding: '10px 12px' }}>Model</th>

                    <th style={{ padding: '10px 12px', textAlign: 'center' }}>Qty</th>

                    <th style={{ padding: '10px 12px', textAlign: 'center' }}>Actual Unit Rate</th>

                    <th style={{ padding: '10px 12px', textAlign: 'center', color: '#0f172a' }}>C2C Unit Rate</th>

                    <th style={{ padding: '10px 12px', textAlign: 'center' }}>Actual Total</th>

                    <th style={{ padding: '10px 12px', textAlign: 'center', color: '#0f172a' }}>C2C Total</th>

                    <th style={{ padding: '10px 12px', textAlign: 'center', color: '#15803d' }}>Unit Diff (Profit)</th>

                  </tr>

                </thead>

                <tbody>

                  {(summary?.models || []).filter(m => m.qty > 0).map(m => {
                    const c2cM = (c2cSummary?.models || []).find(x => x.code === m.code)

                    const c2cUnitRate = c2cM?.unitRate || 0

                    const c2cAmount = c2cM?.amount || 0

                    const unitDiff = m.unitRate - c2cUnitRate

                    return (

                      <tr key={m.code} style={{ borderTop: '1px solid #f3e8ff' }}>

                        <td style={{ padding: '8px 10px', fontWeight: 700 }}>{m.code}</td>

                        <td style={{ padding: '8px 10px', textAlign: 'center' }}>{m.qty}</td>

                        <td style={{ padding: '8px 10px', textAlign: 'center', fontFamily: 'monospace' }}>{inr2(m.unitRate)}</td>

                        <td style={{ padding: '8px 10px', textAlign: 'center', fontFamily: 'monospace', color: '#7c3aed', fontWeight: 600 }}>{inr2(c2cUnitRate)}</td>

                        <td style={{ padding: '8px 10px', textAlign: 'center', fontFamily: 'monospace' }}>{inr2(m.amount)}</td>

                        <td style={{ padding: '8px 10px', textAlign: 'center', fontFamily: 'monospace', color: '#7c3aed', fontWeight: 600 }}>{inr2(c2cAmount)}</td>

                        <td style={{ padding: '8px 10px', textAlign: 'center', fontFamily: 'monospace', color: '#15803d', fontWeight: 700 }}>+{inr2(unitDiff * m.qty)}</td>

                      </tr>

                    )

                  })}

                </tbody>

              </table>

            </div>

          </div>

        )}



{/* Quotation Security Audit Strip */}

      <div className="quotation-security-watermark-strip">

        <div className="row gap" style={{ alignItems: 'center' }}>

          <span>🔒 <strong>Enterprise Audit Watermark:</strong> {org.name}</span>

          <span>Staff: <strong>@{session.username}</strong></span>

          <span>Quotation: <strong>{revInfo.currentRev ? `Rev ${revInfo.currentRev}` : (name || project.name)}</strong></span>

          <span>Status: <strong className="font-mono">{status.toUpperCase()}</strong></span>

          <span>Date: <strong>{new Date().toLocaleDateString()}</strong></span>

        </div>

        <button

          className="btn ghost sm"

          onClick={handleOpenOfficialQuotation}

          title="View & Print Official Quotation (Exact Myriad Storage 2-Page Document)"

          style={{ padding: '3px 12px', fontSize: '12px', display: 'inline-flex', alignItems: 'center', gap: '6px' }}

        >

          {Icon.fileText} Official Quotation (Print / PDF)

        </button>

      </div>



      {/* Recalculate with chosen template version modal */}

      {showRecalcModal && (

        <div className="modal-backdrop" onClick={() => setShowRecalcModal(false)}>

          <div className="modal" onClick={(e) => e.stopPropagation()}>

            <div className="modal-header">

              <h3>Switch Template Version</h3>

              <button className="icon-btn" onClick={() => setShowRecalcModal(false)}>

                {Icon.close}

              </button>

            </div>

            <div className="modal-body">

              <p className="tiny text-muted">

                Current project template: <strong>v{project.template_version}{project.template_snapshot?.name ? ` — ${project.template_snapshot.name}` : ''}</strong>.

                Select any published template version to recalculate this project:

              </p>



              <div className="field">

                <label>Target Template Version</label>

                <select

                  value={targetTemplateId}

                  onChange={(e) => setTargetTemplateId(e.target.value)}

                >

                  {recalcTemplates.map((t) => (

                    <option key={t.id} value={t.id}>

                      v{t.version_num} — {t.name || 'Standard Template'}{t.is_default ? ' (Active Default)' : ''}{t.description && t.description !== t.name ? ` · ${t.description}` : ''}

                    </option>

                  ))}

                </select>

              </div>



              <div className="callout info tiny">

                Existing inputs and custom formula overrides are preserved. Only template baseline values are updated.

              </div>

            </div>

            <div className="modal-actions">

              <button className="btn ghost" onClick={() => setShowRecalcModal(false)}>

                Cancel

              </button>

              <button

                className="btn primary"

                disabled={saving}

                onClick={handleRecalculateWithTarget}

              >

                {saving ? <Spinner size={14} /> : Icon.refresh} Apply &amp; Recalculate

              </button>

            </div>

          </div>

        </div>

      )}



      {/* Revise Quotation Modal */}

      {showReviseModal && (

        <div className="modal-backdrop" onClick={() => setShowReviseModal(false)}>

          <div className="modal" onClick={(e) => e.stopPropagation()}>

            <div className="modal-header">

              <h3>Create Revision {revInfo.nextRev}</h3>

              <button className="icon-btn" onClick={() => setShowReviseModal(false)}>

                {Icon.close}

              </button>

            </div>

            <div className="modal-body">

              <p className="tiny muted" style={{ marginBottom: 14, lineHeight: 1.5 }}>

                Create new revision <strong>Rev {revInfo.nextRev}</strong> from this quotation.

                Current revision <strong>Rev {revInfo.currentRev}</strong> will be preserved untouched.

              </p>

              <div className="field">

                <label>New Revision Name</label>

                <input

                  type="text"

                  value={reviseName}

                  onChange={(e) => setReviseName(e.target.value)}

                  autoFocus

                />

              </div>

            </div>

            <div className="modal-actions">

              <button className="btn ghost" onClick={() => setShowReviseModal(false)}>

                Cancel

              </button>

              <button

                className="btn primary"

                disabled={!reviseName.trim()}

                onClick={() => {
                  if (!reviseName.trim()) return
                  const revTarget = reviseName.trim()
                  setShowReviseModal(false)
                  void handleCreateRevisionOrCopy(revTarget)
                }}

              >

                {Icon.refresh} Create Rev {revInfo.nextRev}

              </button>

            </div>

          </div>

        </div>

      )}



      {/* Save as copy modal */}

      {showCopyModal && (

        <div className="modal-backdrop" onClick={() => setShowCopyModal(false)}>

          <div className="modal" onClick={(e) => e.stopPropagation()}>

            <div className="modal-header">

              <h3>Save as Copy</h3>

              <button className="icon-btn" onClick={() => setShowCopyModal(false)}>

                {Icon.close}

              </button>

            </div>

            <div className="modal-body">

              <div className="field">

                <label>New Project Name</label>

                <input

                  type="text"

                  value={copyName}

                  onChange={(e) => setCopyName(e.target.value)}

                  autoFocus

                />

              </div>

            </div>

            <div className="modal-actions">

              <button className="btn ghost" onClick={() => setShowCopyModal(false)}>

                Cancel

              </button>

              <button

                className="btn primary"

                onClick={() => {
                  if (!copyName.trim()) return
                  const copyTarget = copyName.trim()
                  setShowCopyModal(false)
                  void handleCreateRevisionOrCopy(copyTarget)
                }}

              >

                {Icon.copy} Create Copy

              </button>

            </div>

          </div>

        </div>

      )}



      {/* Quotation Reminder Modal */}
      {showReminderModal && (
        <div className="overlay" onMouseDown={() => setShowReminderModal(false)}>
          <div className="dialog" role="dialog" onMouseDown={(e) => e.stopPropagation()} style={{ maxWidth: 440 }}>
            <div className="dialog-header">
              <div className="avatar md" style={{ background: '#fef3c7', color: '#b45309', fontWeight: 800 }}>🔔</div>
              <div>
                <h3 style={{ margin: 0, fontSize: 16 }}>Follow-up Alarm &amp; Reminder</h3>
                <p className="tiny muted" style={{ margin: 0 }}>Set an exact date &amp; time alarm to follow up on this quotation</p>
              </div>
            </div>
            <div className="dialog-body" style={{ padding: '16px 20px', display: 'flex', flexDirection: 'column', gap: 14 }}>
              <div>
                <label className="tiny font-bold text-muted" style={{ display: 'block', marginBottom: 6 }}>
                  ⏰ QUICK ALARM PRESETS
                </label>
                <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
                  {[
                    { label: 'Tomorrow 10:00 AM', days: 1, hour: 10, min: 0 },
                    { label: 'In 2 Days 10:00 AM', days: 2, hour: 10, min: 0 },
                    { label: 'Next Week', days: 7, hour: 10, min: 0 },
                    { label: 'In 1 Hour', hoursOffset: 1 },
                    { label: 'In 3 Hours', hoursOffset: 3 },
                  ].map((p) => (
                    <button
                      key={p.label}
                      type="button"
                      className="btn ghost sm"
                      style={{ fontSize: 11, padding: '3px 8px', fontWeight: 600 }}
                      onClick={() => {
                        const d = new Date()
                        if (p.hoursOffset) {
                          d.setHours(d.getHours() + p.hoursOffset)
                        } else {
                          d.setDate(d.getDate() + (p.days || 1))
                          d.setHours(p.hour ?? 10, p.min ?? 0, 0, 0)
                        }
                        const pad = (n: number) => String(n).padStart(2, '0')
                        setReminderDateTimeInput(`${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}T${pad(d.getHours())}:${pad(d.getMinutes())}`)
                      }}
                    >
                      ⏰ {p.label}
                    </button>
                  ))}
                </div>
              </div>

              <div>
                <label className="tiny font-bold text-muted" style={{ display: 'block', marginBottom: 4 }}>
                  EXACT DATE &amp; TIME (ALARM)
                </label>
                <input
                  type="datetime-local"
                  value={reminderDateTimeInput}
                  onChange={(e) => setReminderDateTimeInput(e.target.value)}
                  style={{ width: '100%', padding: '7px 9px', fontSize: 13, border: '1px solid #cbd5e1', borderRadius: 6, fontWeight: 700 }}
                />
              </div>

              <div>
                <label className="tiny font-bold text-muted" style={{ display: 'block', marginBottom: 4 }}>
                  NOTE / ACTION ITEM
                </label>
                <input
                  type="text"
                  value={reminderNoteInput}
                  onChange={(e) => setReminderNoteInput(e.target.value)}
                  placeholder="e.g. Call client for PO confirmation"
                  style={{ width: '100%', padding: '7px 9px', fontSize: 13, border: '1px solid #cbd5e1', borderRadius: 6 }}
                />
              </div>

              {reminder && !reminder.dismissed && (
                <div style={{ padding: '8px 12px', background: '#ecfdf5', borderRadius: 6, border: '1px solid #a7f3d0', fontSize: 12, color: '#065f46' }}>
                  ⏰ Active Alarm: <strong>{new Date(reminder.date).toLocaleDateString('en-IN', { month: 'short', day: 'numeric', year: 'numeric' })} at {new Date(reminder.date).toLocaleTimeString('en-IN', { hour: '2-digit', minute: '2-digit' })}</strong> — "{reminder.note}"
                </div>
              )}
            </div>
            <div className="dialog-footer" style={{ display: 'flex', justifyContent: 'space-between', padding: '12px 20px', background: '#f8fafc', borderTop: '1px solid #e2e8f0' }}>
              <div>
                {reminder && (
                  <button
                    type="button"
                    className="btn ghost sm text-danger"
                    onClick={handleClearReminder}
                  >
                    Clear Alarm
                  </button>
                )}
              </div>
              <div style={{ display: 'flex', gap: 8 }}>
                <button
                  type="button"
                  className="btn ghost sm"
                  onClick={() => setShowReminderModal(false)}
                >
                  Cancel
                </button>
                <button
                  type="button"
                  className="btn primary sm"
                  onClick={() => handleSaveReminder(reminderDateTimeInput, reminderNoteInput)}
                >
                  Save Alarm Reminder
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      <QuotationActivityModal
        open={showActivityLogModal}
        onClose={() => setShowActivityLogModal(false)}
        session={session}
        org={org}
        projectId={project.id}
        projectName={name || project.name}
      />

      {/* Unsaved Leave Guard Modal */}
      {showUnsavedLeaveModal && (
        <div className="overlay" onMouseDown={() => setShowUnsavedLeaveModal(false)}>
          <div className="dialog" role="dialog" onMouseDown={(e) => e.stopPropagation()} style={{ maxWidth: 420 }}>
            <div className="dialog-header" style={{ background: '#ffffff', borderBottom: '1px solid #e2e8f0' }}>
              <div>
                <h3 style={{ margin: 0, fontSize: 15, color: '#0f172a' }}>Unsaved Changes</h3>
                <p className="tiny muted" style={{ margin: '2px 0 0 0' }}>Save changes before leaving?</p>
              </div>
              <button type="button" className="btn ghost xs" onClick={() => { setShowUnsavedLeaveModal(false); setPendingLeaveAction(null) }}>✕</button>
            </div>
            <div className="dialog-body" style={{ padding: '14px 18px', color: '#475569', fontSize: 13, lineHeight: 1.5 }}>
              You have unsaved edits in this calculation. Leaving without saving will discard those edits.
            </div>
            <div className="dialog-footer" style={{ display: 'flex', justifyContent: 'flex-end', gap: 8, padding: '12px 18px', background: '#ffffff', borderTop: '1px solid #e2e8f0' }}>
              <button
                type="button"
                className="btn ghost sm"
                onClick={() => {
                  setShowUnsavedLeaveModal(false)
                  setPendingLeaveAction(null)
                }}
              >
                Cancel
              </button>
              <button
                type="button"
                className="btn ghost sm"
                style={{ border: '1px solid #cbd5e1', color: '#334155' }}
                onClick={() => {
                  setShowUnsavedLeaveModal(false)
                  const action = pendingLeaveAction
                  setPendingLeaveAction(null)
                  if (action) action()
                }}
              >
                Leave Without Saving
              </button>
              <button
                type="button"
                className="btn primary sm"
                disabled={saving}
                onClick={async () => {
                  try {
                    const ok = await save()
                    if (!ok) return
                    setShowUnsavedLeaveModal(false)
                    const action = pendingLeaveAction
                    setPendingLeaveAction(null)
                    if (action) action()
                  } catch (e: any) {
                    toast(e?.message || 'Failed to save', 'err')
                  }
                }}
              >
                {saving ? <Spinner size={14} /> : null} Save & Leave
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Share Quotation Modal */}

      {showShareModal && (

        <div className="overlay" onMouseDown={() => setShowShareModal(false)}>

          <div className="dialog" role="dialog" onMouseDown={(e) => e.stopPropagation()} style={{ maxWidth: 440 }}>

            <div className="dialog-header">

              {Icon.users}

              <div>

                <h3 style={{ margin: 0 }}>Share Quotation</h3>

                <span className="tiny text-muted">“{project.name}”</span>

              </div>

            </div>



            <div className="share-member-list mt-3">

              {loadingMembers ? (

                <div style={{ textAlign: 'center', padding: '16px 0' }}>

                  <Spinner size={20} />

                </div>

              ) : filterShareableStaffMembers(shareMembers, session.username).length === 0 ? (

                <div className="empty" style={{ padding: '14px 0' }}>

                  <p className="tiny muted">No other staff members found.</p>

                </div>

              ) : (

                filterShareableStaffMembers(shareMembers, session.username)

                  .map((m) => {

                    const currentShared = Array.isArray(project.summary?.shared_with)

                      ? project.summary.shared_with

                      : []

                    const isShared = currentShared.includes(m.username)

                    return (

                      <div

                        key={m.username}

                        className="row between p-2"

                        style={{ borderBottom: '1px solid var(--line)' }}

                      >

                        <div className="row gap">

                          <div className="avatar sm" style={{ background: '#1e3a8a', color: '#fff', fontSize: 11 }}>

                            {m.username[0].toUpperCase()}

                          </div>

                          <div>

                            <strong>@{m.username}</strong>

                            <div className="tiny muted">Staff</div>

                          </div>

                        </div>

                        <button

                          className={`btn sm ${isShared ? 'danger ghost' : 'primary'}`}

                          onClick={() => handleToggleShare(m.username)}

                        >

                          {isShared ? 'Revoke Access' : 'Share Access'}

                        </button>

                      </div>

                    )

                  })

              )}

            </div>



            <div className="dialog-actions mt-4">

              <button className="btn primary" onClick={() => setShowShareModal(false)}>

                Done

              </button>

            </div>

          </div>

        </div>

      )}



      {/* Unsaved Download / Share Guard Modal */}
      <UnsavedChangesBlockModal
        open={Boolean(unsavedDownloadAction)}
        actionLabel={unsavedDownloadAction || 'Download Excel'}
        diffs={liveUnsavedDiffs}
        onClose={() => setUnsavedDownloadAction(null)}
        onSave={async () => save()}
        saveButtonText="Save Changes Now"
      />

      {/* Pending Order Entry Form Popup (triggered step-by-step when selecting Pending Order) */}
      <PendingOrderModal
        open={showPendingOrderModal}
        project={
          showPendingOrderModal
            ? {
                ...project,
                name,
                status,
                total: effectiveProjectSales,
                inputs: cleanOverrides(wb, overrides),
                summary: {
                  ...(project.summary || {}),
                  systems: getEffectiveSystems(overrides, formulaOverrides),
                  total_combined_bodies: totalCombinedBodies,
                  special_discount: specialDiscount,
                  no_gst: specialDiscount,
                  without_bill: specialDiscount,
                  reminder,
                },
              }
            : null
        }
        org={org}
        token={session.token}
        actorUsername={session.username}
        wb={wb}
        saving={saving}
        onCancel={() => setShowPendingOrderModal(false)}
        onConfirm={async (orderDetails, nextRem) => {
          const remPayload = nextRem
            ? {
                ...nextRem,
                created_by: session.username,
                created_by_id: session.user_id,
              }
            : reminder
          if (!isAdminOrOwner && (isStaffRateLocked || (!effectiveDirty && !userEditedCalcRef.current))) {
            setSaving(true)
            try {
              const nextSummaryLocal = {
                ...(project.summary || {}),
                order_details: orderDetails,
                ...(remPayload !== undefined ? { reminder: remPayload } : {}),
              }
              await api.projectUpdate(
                session.token,
                project.id,
                project.name,
                'pending_order',
                project.inputs,
                project.formula_overrides,
                project.total,
                {
                  ...nextSummaryLocal,
                  _order_transition_only: true,
                },
                'Moved quotation to Pending Order',
              )
              setStatus('pending_order')
              if (remPayload) setReminder(remPayload)
              setShowPendingOrderModal(false)
              userEditedCalcRef.current = false
              setBaseline(
                computeProjectSnapshot(
                  name.trim() || project.name,
                  'pending_order',
                  quotationMode,
                  systems,
                  activeSystemIdx,
                  cleanOverrides(wb, overrides),
                  formulaOverrides,
                  extraAmount,
                  includeInstallation,
                  wb,
                ),
              )
              onDirtyChange?.(false)
              triggerSaveCalcPulse()
              onProjectUpdated({
                ...project,
                status: 'pending_order',
                summary: nextSummaryLocal,
                updated_at: new Date().toISOString(),
              })
              toast(`${project.name} moved to Pending Order`)
            } catch (err) {
              toast((err as Error).message, 'err')
            } finally {
              setSaving(false)
            }
            return
          }
          setStatus('pending_order')
          if (remPayload) setReminder(remPayload)
          setShowPendingOrderModal(false)
          await save('Moved quotation to Pending Order', {
            status: 'pending_order',
            orderDetails,
            reminder: remPayload,
          })
        }}
      />

      {/* Official 2-Page Quotation Document — ALWAYS renders ONLY last saved quotation data */}

      {showOfficialQuotation && (() => {
        const refSavedProj = savedProjectBaseline || project
        const savedInputs = refSavedProj.inputs || {}
        const savedFO = refSavedProj.formula_overrides || {}
        const savedSumObj: any = refSavedProj.summary || {}
        const savedWb = new Workbook(
          { sheets: Array.from(wb.sheets.values()) },
          wb.getNamedConstants(),
        )
        savedWb.setTemplateDefaults(wb.getTemplateDefaults())
        savedWb.setFormulaOverrides({ ...templateFormulaOverrides, ...savedFO })
        savedWb.setOverrides(savedInputs)

        const savedProfitPct = savedSumObj.profit_pct !== undefined
          ? Number(savedSumObj.profit_pct)
          : (savedInputs['__profit_pct'] !== undefined ? Number(savedInputs['__profit_pct']) : 25)
        const savedDiscountPct = savedSumObj.discount_pct !== undefined
          ? Number(savedSumObj.discount_pct)
          : (savedInputs['__discount_pct'] !== undefined ? Number(savedInputs['__discount_pct']) : 0)
        const savedIncInst = savedSumObj.include_installation !== undefined
          ? Boolean(savedSumObj.include_installation)
          : (savedInputs['__include_installation'] !== undefined ? Number(savedInputs['__include_installation']) !== 0 : true)
        const savedExtra = savedSumObj.extra_amount !== undefined
          ? Number(savedSumObj.extra_amount)
          : (savedInputs['__extra_amount'] !== undefined ? Number(savedInputs['__extra_amount']) : 0)
        const savedNoGst = isAdminOrOwner && isSpecialDiscountProject(refSavedProj)

        const savedSummary: Summary = (!effectiveDirty && !savedSumObj.models)
          ? summary
          : (savedSumObj.models ? (savedSumObj as Summary) : summarize(savedWb, savedProfitPct, savedDiscountPct, savedIncInst, savedExtra, savedNoGst))

        const savedQuotationMode: 'set_wise' | 'unit_wise' | 'unit_breakdown' =
          savedSumObj.quotation_mode || (!effectiveDirty ? quotationMode : 'set_wise')

        const savedBaseTrackDefault = Number(wb.getTemplateDefaults()['Total cal!I3'] ?? wb.raw('Total cal', 2, 8) ?? 2) || 2
        const savedSystemsArr: any[] = Array.isArray(savedSumObj.systems) ? savedSumObj.systems : []
        const canReconcileLiveSet = Boolean(
          !effectiveDirty &&
          !(savedSystemsArr.length <= 1 && currentBay === 0 && savedSumObj.manual_goods_mode) &&
          (!isAdminOrOwner || wb.sheets.size > 1),
        )
        const savedSets = (Array.isArray(savedSumObj.quotation_sets) && savedSumObj.quotation_sets.length > 0)
          ? savedSumObj.quotation_sets.map((s: any, idx: number) => {
              const idIsUnique = s?.id !== undefined && savedSumObj.quotation_sets.filter((q: any) => String(q?.id) === String(s.id)).length === 1
              const liveMatch = canReconcileLiveSet
                ? (idIsUnique
                    ? (compiledSets.find((cs: any) => cs?.id !== undefined && String(cs.id) === String(s.id)) ?? compiledSets[idx])
                    : compiledSets[idx])
                : undefined
              const sysIdIsUnique = s?.id !== undefined && savedSystemsArr.filter((sys: any) => String(sys?.id) === String(s.id)).length === 1
              const sysMatch =
                (sysIdIsUnique ? savedSystemsArr.find((sys: any) => sys?.id !== undefined && String(sys.id) === String(s.id)) : undefined) ??
                savedSystemsArr[idx]
              const resolvedTrack = liveMatch?.track_count
                ? Math.max(1, Math.round(Number(liveMatch.track_count) || 2))
                : resolveSetTrackCount(s, idx, savedSystemsArr, savedInputs, savedBaseTrackDefault)
              const shouldUseLiveAmounts = Boolean(
                liveMatch &&
                Number(liveMatch.amount) > 0 &&
                Number(liveMatch.quantity || 1) === Number(s.quantity || 1) &&
                Math.abs((Number(s.amount) || 0) - Number(liveMatch.amount)) > 1,
              )
              return {
                ...s,
                system_title: sanitizeSystemTitleForDisplay(s.system_title, `SYSTEM ${String.fromCharCode(65 + idx)}`),
                set_label: sanitizeSetLabelForDisplay(s.set_label, s.quantity, s.unit),
                ...(shouldUseLiveAmounts
                  ? {
                      rate: liveMatch.rate,
                      amount: liveMatch.amount,
                      pre_discount_rate: liveMatch.pre_discount_rate,
                      pre_discount_amount: liveMatch.pre_discount_amount,
                      items: liveMatch.items && liveMatch.items.length > 0 ? liveMatch.items : s.items,
                      summary: liveMatch.summary || s.summary,
                      breakdown: liveMatch.breakdown || s.breakdown,
                      ...(liveMatch.manual_goods_mode !== undefined ? { manual_goods_mode: liveMatch.manual_goods_mode, manual_goods_rows: liveMatch.manual_goods_rows } : {}),
                    }
                  : {}),
                track_count: resolvedTrack,
                ...(s?.overrides || sysMatch?.overrides
                  ? { overrides: { ...(sysMatch?.overrides || {}), ...(s?.overrides || {}) } }
                  : {}),
              }
            })
          : (!effectiveDirty ? compiledSets : [])

        const savedCombinedBodies = savedSumObj.total_combined_bodies ?? (savedSets.length > 0 ? undefined : (!effectiveDirty ? totalCombinedBodies : savedSummary.bodies))

        const savedProject: Project = effectiveDirty
          ? refSavedProj
          : {
              ...refSavedProj,
              summary: {
                ...savedSumObj,
                ...savedSummary,
                quotation_mode: savedQuotationMode,
                systems: savedSumObj.systems || getEffectiveSystems(savedInputs, savedFO),
                quotation_sets: savedSets,
                include_installation: savedIncInst,
                extra_amount: savedExtra,
                profit_pct: savedProfitPct,
                discount_pct: savedDiscountPct,
              },
            }

        return (
          <OfficialQuotationDocument
            project={savedProject}
            summary={savedSummary}
            wb={savedWb}
            role={org.role}
            isAdminOrOwner={isAdminOrOwner}
            orgId={org.id}
            username={session.username}
            userId={session.user_id}
            initialQuotationMode={savedQuotationMode}
            initialExtraAmount={savedExtra}
            initialSets={savedSets}
            totalCombinedBodies={savedCombinedBodies}
            isUnsavedWarning={effectiveDirty}
            unsavedDiffs={liveUnsavedDiffs}
            onSaveFromParent={async () => save()}
            isBayZeroOverride={systems.length <= 1 && currentBay === 0}
            onClose={() => setShowOfficialQuotation(false)}
            onSaveClientInfo={handleSaveClientQuotationData}
          />
        )
      })()}

    </div>

  )

}

