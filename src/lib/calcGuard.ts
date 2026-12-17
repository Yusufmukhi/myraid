/**
 * Authoritative Calculation Integrity & Parity Guard.
 *
 * Ensures that Calculator, Server Edge Engine, Saved QTN Totals, Excel Exports,
 * and Official PDF Quotations never silently display or export mismatched numbers.
 */

export interface CalcIntegrityIssue {
  code: string
  message: string
  expected?: number
  actual?: number
  diff?: number
}

export interface CalcIntegrityResult {
  valid: boolean
  issues: CalcIntegrityIssue[]
  summaryText: string
}

const r2 = (v: number) => Math.round(v * 100) / 100

function isValidFiniteNonNeg(n: unknown): boolean {
  return typeof n === 'number' && Number.isFinite(n) && n >= 0
}

function finalizeResult(issues: CalcIntegrityIssue[]): CalcIntegrityResult {
  return {
    valid: issues.length === 0,
    issues,
    summaryText: issues.map((i) => i.message).join(' | '),
  }
}

export interface CalculatorIntegrityParams {
  compiledSets: Array<{
    id?: string
    system_title?: string
    quantity?: number
    rate?: number
    amount?: number
    summary?: any
  }>
  allSystemsTotals: {
    beforeGst: number
    gst: number
    sales: number
  }
  activeSummary: {
    beforeGst?: number
    subtotalWithProfit?: number
    discountAmount?: number
    costBase?: number
    sales?: number
  } | null | undefined
  specialDiscount: boolean
  isAdminOrOwner: boolean
  isManualBayZero?: boolean
  serverQuote?: {
    computed_total?: number
    summary?: any
  } | null
  isServerQuoteCurrent?: boolean
  serverCalculating?: boolean
}

/**
 * Verifies Calculator invariants:
 * - Every set has valid rate, quantity, and amount (`round(rate * qty) ≈ amount`)
 * - Sum of set amounts matches `allSystemsTotals.beforeGst`
 * - GST is strictly 0 under Special Discount or ~18% otherwise
 * - `round(beforeGst + gst) === sales`
 * - When server calculation is synced for non-manual quotes, local total matches server total
 */
export function verifyCalculatorIntegrity(params: CalculatorIntegrityParams): CalcIntegrityResult {
  const issues: CalcIntegrityIssue[] = []
  const {
    compiledSets,
    allSystemsTotals,
    activeSummary,
    specialDiscount,
    isAdminOrOwner,
    isManualBayZero = false,
    serverQuote,
    isServerQuoteCurrent = false,
    serverCalculating = false,
  } = params

  if (!isManualBayZero) {
    if (!isValidFiniteNonNeg(allSystemsTotals.beforeGst) || !isValidFiniteNonNeg(allSystemsTotals.gst) || !isValidFiniteNonNeg(allSystemsTotals.sales)) {
      issues.push({
        code: 'CALC_NON_FINITE',
        message: 'Calculator totals contain an invalid or negative number. Please review inputs.',
      })
      return finalizeResult(issues)
    }

    let setsSum = 0
    for (let i = 0; i < compiledSets.length; i++) {
      const s = compiledSets[i]
      const qty = Math.max(1, Number(s.quantity) || 1)
      const rate = Number(s.rate)
      const amt = Number(s.amount)
      if (!Number.isFinite(rate) || rate < 0 || !Number.isFinite(amt) || amt < 0) {
        issues.push({
          code: 'SET_INVALID_NUMBER',
          message: `${s.system_title || `System ${i + 1}`} has invalid rate or amount.`,
        })
        continue
      }
      const expectedAmt = Math.round(rate * qty)
      if (Math.abs(expectedAmt - amt) > 2) {
        issues.push({
          code: 'SET_RATE_QTY_MISMATCH',
          message: `${s.system_title || `System ${i + 1}`}: Rate × Qty (₹${expectedAmt.toLocaleString('en-IN')}) ≠ Amount (₹${amt.toLocaleString('en-IN')}).`,
          expected: expectedAmt,
          actual: amt,
          diff: r2(amt - expectedAmt),
        })
      }
      setsSum += amt
    }

    const tolSets = Math.max(2, compiledSets.length)
    if (compiledSets.length > 0 && Math.abs(setsSum - allSystemsTotals.beforeGst) > tolSets) {
      issues.push({
        code: 'SETS_SUBTOTAL_MISMATCH',
        message: `Systems sum before GST (₹${Math.round(setsSum).toLocaleString('en-IN')}) ≠ Subtotal (₹${Math.round(allSystemsTotals.beforeGst).toLocaleString('en-IN')}).`,
        expected: r2(setsSum),
        actual: r2(allSystemsTotals.beforeGst),
        diff: r2(allSystemsTotals.beforeGst - setsSum),
      })
    }

    const expectedGst = specialDiscount ? 0 : allSystemsTotals.beforeGst * 0.18
    if (specialDiscount && allSystemsTotals.gst !== 0) {
      issues.push({
        code: 'SPECIAL_DISC_GST_NONZERO',
        message: `Special Discount requires ₹0 GST, found ₹${r2(allSystemsTotals.gst)}.`,
        expected: 0,
        actual: r2(allSystemsTotals.gst),
      })
    } else if (!specialDiscount && Math.abs(expectedGst - allSystemsTotals.gst) > 2) {
      issues.push({
        code: 'GST_MISMATCH',
        message: `18% GST mismatch: expected ₹${Math.round(expectedGst).toLocaleString('en-IN')}, got ₹${Math.round(allSystemsTotals.gst).toLocaleString('en-IN')}.`,
        expected: r2(expectedGst),
        actual: r2(allSystemsTotals.gst),
      })
    }

    const expectedSales = Math.round(allSystemsTotals.beforeGst + allSystemsTotals.gst)
    if (Math.abs(expectedSales - allSystemsTotals.sales) > 1) {
      issues.push({
        code: 'SALES_TOTAL_MISMATCH',
        message: `Total quotation amount (₹${allSystemsTotals.sales.toLocaleString('en-IN')}) ≠ Before GST + GST (₹${expectedSales.toLocaleString('en-IN')}).`,
        expected: expectedSales,
        actual: allSystemsTotals.sales,
      })
    }

    if (
      activeSummary &&
      isAdminOrOwner &&
      activeSummary.subtotalWithProfit !== undefined &&
      activeSummary.discountAmount !== undefined &&
      activeSummary.beforeGst !== undefined
    ) {
      const expectedActiveBeforeGst = activeSummary.subtotalWithProfit - activeSummary.discountAmount
      if (Math.abs(expectedActiveBeforeGst - activeSummary.beforeGst) > 2) {
        issues.push({
          code: 'DISCOUNT_BEFORE_GST_MISMATCH',
          message: `Profit − Discount (₹${Math.round(expectedActiveBeforeGst).toLocaleString('en-IN')}) ≠ Before GST (₹${Math.round(activeSummary.beforeGst).toLocaleString('en-IN')}).`,
          expected: r2(expectedActiveBeforeGst),
          actual: r2(activeSummary.beforeGst),
        })
      }
    }

    if (
      isServerQuoteCurrent &&
      !serverCalculating &&
      serverQuote &&
      serverQuote.computed_total !== undefined &&
      Number.isFinite(Number(serverQuote.computed_total))
    ) {
      const srvBeforeGst = Number(serverQuote.computed_total)
      const srvSales = Math.round(srvBeforeGst * (specialDiscount ? 1 : 1.18))
      const tolSrv = Math.max(8, compiledSets.length * 4)
      if (Math.abs(srvSales - allSystemsTotals.sales) > tolSrv) {
        issues.push({
          code: 'SERVER_CLIENT_DRIFT',
          message: `Local total (₹${allSystemsTotals.sales.toLocaleString('en-IN')}) differs from verified server total (₹${srvSales.toLocaleString('en-IN')}). Wait for sync or re-save.`,
          expected: srvSales,
          actual: allSystemsTotals.sales,
          diff: allSystemsTotals.sales - srvSales,
        })
      }
    }
  }

  return finalizeResult(issues)
}

export interface PdfIntegrityParams {
  effectiveQuotationMode: 'set_wise' | 'unit_wise' | 'unit_breakdown'
  isManualGoodsMode: boolean
  isMultiSystem: boolean
  specialDiscount: boolean
  hasDiscount: boolean
  effectiveDiscountPct: number
  subtotal: number
  totalBeforeDiscount: number
  totalDiscountAmount: number
  gst18: number
  roundOff: string | number
  grandTotal: number
  manualGoodsRows: Array<{ quantity: number; rate: number }>
  sets: Array<{ system_title?: string; quantity: number; rate: number; amount: number }>
  setDisplayAmounts: Array<{ rate: number; amount: number }>
  lineItemDisplayAmounts: Array<{ rate: number; amount: number }>
  multiSystemUnitDisplayRows: Array<Array<{ qty: number; rate: number; amount: number }>>
  breakdownRows: Array<{ final_amount: number }>
}

/**
 * Verifies PDF document math invariants before preview/print/download/WhatsApp sharing.
 * Blocks export whenever displayed rows, discount, GST, round-off, and grand total diverge.
 */
export function verifyPdfDocumentIntegrity(params: PdfIntegrityParams): CalcIntegrityResult {
  const issues: CalcIntegrityIssue[] = []
  const {
    effectiveQuotationMode,
    isManualGoodsMode,
    specialDiscount,
    hasDiscount,
    effectiveDiscountPct,
    subtotal,
    totalBeforeDiscount,
    totalDiscountAmount,
    gst18,
    roundOff,
    grandTotal,
    manualGoodsRows,
    sets,
    setDisplayAmounts,
    lineItemDisplayAmounts,
    multiSystemUnitDisplayRows,
    breakdownRows,
  } = params

  if (
    !isValidFiniteNonNeg(subtotal) ||
    !isValidFiniteNonNeg(gst18) ||
    !isValidFiniteNonNeg(grandTotal) ||
    !Number.isFinite(Number(roundOff))
  ) {
    issues.push({
      code: 'PDF_NON_FINITE',
      message: 'PDF total calculation contains an invalid or negative value.',
    })
    return finalizeResult(issues)
  }

  if (specialDiscount && Math.abs(gst18) > 0.01) {
    issues.push({
      code: 'PDF_SPECIAL_DISC_GST',
      message: `Special Discount requires ₹0 GST, but PDF shows ₹${r2(gst18)}.`,
      expected: 0,
      actual: r2(gst18),
    })
  } else if (!specialDiscount && Math.abs(subtotal * 0.18 - gst18) > 1.5) {
    issues.push({
      code: 'PDF_GST_MISMATCH',
      message: `PDF 18% GST mismatch: expected ₹${r2(subtotal * 0.18)}, got ₹${r2(gst18)}.`,
      expected: r2(subtotal * 0.18),
      actual: r2(gst18),
    })
  }

  const rawGrand = subtotal + gst18
  const expectedGrand = Math.round(rawGrand)
  if (Math.abs(expectedGrand - grandTotal) > 1) {
    issues.push({
      code: 'PDF_GRAND_TOTAL_MISMATCH',
      message: `PDF Grand Total (₹${grandTotal.toLocaleString('en-IN')}) ≠ Subtotal + GST (₹${expectedGrand.toLocaleString('en-IN')}).`,
      expected: expectedGrand,
      actual: grandTotal,
    })
  }

  const expectedRoundOff = Number((grandTotal - rawGrand).toFixed(2))
  if (Math.abs(expectedRoundOff - Number(roundOff)) > 0.02) {
    issues.push({
      code: 'PDF_ROUNDOFF_MISMATCH',
      message: `PDF Round Off (${roundOff}) ≠ Grand Total − Exact Total (${expectedRoundOff.toFixed(2)}).`,
      expected: expectedRoundOff,
      actual: Number(roundOff),
    })
  }

  if (hasDiscount) {
    const netFromPre = totalBeforeDiscount - totalDiscountAmount
    if (Math.abs(netFromPre - subtotal) > 2) {
      issues.push({
        code: 'PDF_DISCOUNT_MISMATCH',
        message: `Total Before Discount − Discount (₹${r2(netFromPre)}) ≠ After Discount Subtotal (₹${r2(subtotal)}).`,
        expected: r2(netFromPre),
        actual: r2(subtotal),
      })
    }
  }

  const targetRowSum = hasDiscount ? totalBeforeDiscount : subtotal
  if (isManualGoodsMode) {
    const rawManual = manualGoodsRows.reduce(
      (acc, r) => acc + Math.max(0, Number(r.quantity) || 0) * Math.max(0, Number(r.rate) || 0),
      0,
    )
    const expManualSub = rawManual * (1 - Math.min(Math.max(Number(effectiveDiscountPct) || 0, 0), 99.99) / 100)
    if (Math.abs(expManualSub - subtotal) > 2) {
      issues.push({
        code: 'PDF_MANUAL_ROWS_MISMATCH',
        message: `Manual items sum (₹${r2(expManualSub)}) ≠ PDF Subtotal (₹${r2(subtotal)}).`,
        expected: r2(expManualSub),
        actual: r2(subtotal),
      })
    }
  } else if (effectiveQuotationMode === 'set_wise') {
    const dispSum = setDisplayAmounts.reduce((acc, s) => acc + (Number(s.amount) || 0), 0)
    const tol = Math.max(2, sets.length * 2)
    if (sets.length > 0 && Math.abs(dispSum - targetRowSum) > tol) {
      issues.push({
        code: 'PDF_SET_ROWS_MISMATCH',
        message: `Displayed system rows sum (₹${Math.round(dispSum).toLocaleString('en-IN')}) ≠ Table Total (₹${Math.round(targetRowSum).toLocaleString('en-IN')}).`,
        expected: r2(targetRowSum),
        actual: r2(dispSum),
      })
    }
    for (let i = 0; i < sets.length; i++) {
      const s = sets[i]
      const qty = Math.max(1, Number(s.quantity) || 1)
      const exp = Math.round((Number(s.rate) || 0) * qty)
      if (Math.abs(exp - (Number(s.amount) || 0)) > 2) {
        issues.push({
          code: 'PDF_SET_RATE_QTY_MISMATCH',
          message: `${s.system_title || `System ${i + 1}`} row: Rate × ${qty} (₹${exp.toLocaleString('en-IN')}) ≠ Amount (₹${Math.round(Number(s.amount) || 0).toLocaleString('en-IN')}).`,
          expected: exp,
          actual: Number(s.amount) || 0,
        })
      }
    }
  } else if (effectiveQuotationMode === 'unit_wise') {
    if (sets.length > 1) {
      const allUnitRowsSum = multiSystemUnitDisplayRows.reduce(
        (acc, rows) => acc + rows.reduce((rAcc, r) => rAcc + (Number(r.amount) || 0), 0),
        0,
      )
      const tol = Math.max(3, sets.length * 2)
      if (Math.abs(allUnitRowsSum - targetRowSum) > tol) {
        issues.push({
          code: 'PDF_MULTISYS_UNIT_SUM_MISMATCH',
          message: `Unit rows sum (₹${Math.round(allUnitRowsSum).toLocaleString('en-IN')}) ≠ Table Total (₹${Math.round(targetRowSum).toLocaleString('en-IN')}).`,
          expected: r2(targetRowSum),
          actual: r2(allUnitRowsSum),
        })
      }
    } else if (lineItemDisplayAmounts.length > 0) {
      const singleUnitSum = lineItemDisplayAmounts.reduce((acc, it) => acc + (Number(it.amount) || 0), 0)
      if (Math.abs(singleUnitSum - targetRowSum) > 2) {
        issues.push({
          code: 'PDF_UNIT_SUM_MISMATCH',
          message: `Unit rows sum (₹${Math.round(singleUnitSum).toLocaleString('en-IN')}) ≠ Table Total (₹${Math.round(targetRowSum).toLocaleString('en-IN')}).`,
          expected: r2(targetRowSum),
          actual: r2(singleUnitSum),
        })
      }
    }
  } else if (effectiveQuotationMode === 'unit_breakdown') {
    if (sets.length > 1) {
      issues.push({
        code: 'PDF_BREAKDOWN_MULTISYS_UNSUPPORTED',
        message: '7-Col Breakdown only shows 1 system; switch to Set-Wise or Unit-Wise for multi-system quotations.',
      })
    } else if (breakdownRows.length > 0) {
      const q = sets[0]?.quantity ? Math.max(1, Number(sets[0].quantity)) : 1
      const brSum = breakdownRows.reduce((acc, r) => acc + (Number(r.final_amount) || 0) * q, 0)
      if (Math.abs(brSum - subtotal) > 2) {
        issues.push({
          code: 'PDF_BREAKDOWN_SUM_MISMATCH',
          message: `7-Col Breakdown rows sum (₹${Math.round(brSum).toLocaleString('en-IN')}) ≠ Subtotal (₹${Math.round(subtotal).toLocaleString('en-IN')}).`,
          expected: r2(subtotal),
          actual: r2(brSum),
        })
      }
    }
  }

  return finalizeResult(issues)
}
