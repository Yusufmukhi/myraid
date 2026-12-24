import { api, OrderVendor } from './api'

export const DEFAULT_ORDER_COLORS = [
  'RAL 7032 STR (Pebble Grey)',
  'RAL 7035 STR (Light Grey)',
  'DA Grey STR',
  'Off White STR',
  'Siemens Grey',
  'Blue & Grey',
]

function storageKey(orgId?: string | null): string {
  return `myriad_saved_order_colors_${orgId || 'default'}`
}

function hiddenDefaultsKey(orgId?: string | null): string {
  return `myriad_hidden_default_colors_${orgId || 'default'}`
}

export function getHiddenDefaultOrderColors(orgId?: string | null): string[] {
  if (typeof window === 'undefined' || typeof localStorage === 'undefined') return []
  try {
    const raw = localStorage.getItem(hiddenDefaultsKey(orgId))
    const parsed = raw ? JSON.parse(raw) : []
    return Array.isArray(parsed)
      ? parsed.map((c) => String(c || '').trim()).filter(Boolean)
      : []
  } catch {
    return []
  }
}

export function hideDefaultOrderColor(orgId: string | null | undefined, colorName: string): void {
  const clean = colorName.trim()
  if (!clean) return
  if (!DEFAULT_ORDER_COLORS.some((d) => d.toLowerCase() === clean.toLowerCase())) return
  if (typeof window === 'undefined' || typeof localStorage === 'undefined') return
  try {
    const existing = getHiddenDefaultOrderColors(orgId)
    if (existing.some((c) => c.toLowerCase() === clean.toLowerCase())) return
    localStorage.setItem(hiddenDefaultsKey(orgId), JSON.stringify([...existing, clean]))
  } catch {}
}

export function unhideDefaultOrderColor(orgId: string | null | undefined, colorName: string): void {
  const clean = colorName.trim()
  if (!clean) return
  if (typeof window === 'undefined' || typeof localStorage === 'undefined') return
  try {
    const existing = getHiddenDefaultOrderColors(orgId)
    const next = existing.filter((c) => c.toLowerCase() !== clean.toLowerCase())
    if (next.length !== existing.length) {
      localStorage.setItem(hiddenDefaultsKey(orgId), JSON.stringify(next))
    }
  } catch {}
}

export function getLocalSavedOrderColors(orgId?: string | null): string[] {
  if (typeof window === 'undefined' || typeof localStorage === 'undefined') return []
  try {
    const raw = localStorage.getItem(storageKey(orgId))
    const parsed = raw ? JSON.parse(raw) : []
    return Array.isArray(parsed)
      ? parsed.map((c) => String(c || '').trim()).filter(Boolean)
      : []
  } catch {
    return []
  }
}

export function addLocalSavedOrderColor(orgId: string | null | undefined, colorName: string): void {
  const clean = colorName.trim()
  if (!clean) return
  unhideDefaultOrderColor(orgId, clean)
  if (typeof window === 'undefined' || typeof localStorage === 'undefined') return
  try {
    const existing = getLocalSavedOrderColors(orgId)
    if (existing.some((c) => c.toLowerCase() === clean.toLowerCase())) return
    localStorage.setItem(storageKey(orgId), JSON.stringify([...existing, clean]))
  } catch {}
}

export function removeLocalSavedOrderColor(orgId: string | null | undefined, colorName: string): void {
  const clean = colorName.trim()
  if (!clean) return
  hideDefaultOrderColor(orgId, clean)
  if (typeof window === 'undefined' || typeof localStorage === 'undefined') return
  try {
    const existing = getLocalSavedOrderColors(orgId)
    const next = existing.filter((c) => c.toLowerCase() !== clean.toLowerCase())
    if (next.length !== existing.length) {
      localStorage.setItem(storageKey(orgId), JSON.stringify(next))
    }
  } catch {}
}

export function mergeOrderColorOptions(
  vendors?: OrderVendor[] | null,
  orgId?: string | null,
): string[] {
  const seen = new Set<string>()
  const hiddenDefaults = new Set(getHiddenDefaultOrderColors(orgId).map((c) => c.toLowerCase()))
  const out: string[] = []
  const push = (val: string) => {
    const clean = val.trim()
    if (!clean) return
    const key = clean.toLowerCase()
    if (seen.has(key)) return
    seen.add(key)
    out.push(clean)
  }

  for (const c of DEFAULT_ORDER_COLORS) {
    if (!hiddenDefaults.has(c.toLowerCase())) push(c)
  }
  for (const v of vendors || []) {
    if (v?.kind === 'color' && v.name) push(v.name)
  }
  for (const c of getLocalSavedOrderColors(orgId)) push(c)
  return out
}

export function isKnownOrderColor(
  colorName: string,
  colorOptions: string[],
): boolean {
  const low = colorName.trim().toLowerCase()
  if (!low) return true
  return colorOptions.some((c) => c.toLowerCase() === low)
}

export async function saveOrgOrderColorIfNew(
  token: string,
  orgId: string,
  colorName: string,
  existingOptions: string[],
  onSaved?: (vendor: OrderVendor) => void,
): Promise<void> {
  const clean = colorName.trim()
  if (!clean) return
  addLocalSavedOrderColor(orgId, clean)
  if (isKnownOrderColor(clean, existingOptions)) return
  try {
    const created = await api.orderVendorUpsert(token, orgId, 'color', clean, '')
    if (created && onSaved) onSaved(created)
  } catch {
    // Local cache already saved if network or role fallback occurs
  }
}

export async function deleteOrgOrderColor(
  token: string,
  orgId: string,
  colorName: string,
  vendors?: OrderVendor[] | null,
  onDeleted?: (vendorId: string) => void,
): Promise<void> {
  const clean = colorName.trim()
  if (!clean) return
  removeLocalSavedOrderColor(orgId, clean)
  const matching = (vendors || []).filter(
    (v) => v?.kind === 'color' && v.name && v.name.trim().toLowerCase() === clean.toLowerCase(),
  )
  for (const v of matching) {
    try {
      await api.orderVendorDelete(token, orgId, v.id)
    } catch {
      // Proceed to remove local UI state if server deletion is blocked or offline
    }
    onDeleted?.(v.id)
  }
}
