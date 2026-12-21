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
  if (typeof window === 'undefined' || typeof localStorage === 'undefined') return
  try {
    const existing = getLocalSavedOrderColors(orgId)
    if (existing.some((c) => c.toLowerCase() === clean.toLowerCase())) return
    localStorage.setItem(storageKey(orgId), JSON.stringify([...existing, clean]))
  } catch {}
}

export function mergeOrderColorOptions(
  vendors?: OrderVendor[] | null,
  orgId?: string | null,
): string[] {
  const seen = new Set<string>()
  const out: string[] = []
  const push = (val: string) => {
    const clean = val.trim()
    if (!clean) return
    const key = clean.toLowerCase()
    if (seen.has(key)) return
    seen.add(key)
    out.push(clean)
  }

  for (const c of DEFAULT_ORDER_COLORS) push(c)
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
