/**
 * Gemini Vision AI Floor-Plan Extractor for Myriad CAD Studio
 * Reads an uploaded floor-plan image (PNG/JPG/WebP) or PDF using the user's
 * Gemini API key and returns structured room dimensions (mm), doors, and pillars.
 */

import { normalizeRoomPolygon, type DoorSwing, type DoorWall, type PillarSpec, type RoomVertex } from './cadLayoutEngine'

export const CAD_GEMINI_KEY_PREFIX = 'examcalc_cad_gemini_key:'

export function loadCadGeminiKey(orgKey: string): string {
  if (typeof window === 'undefined') return ''
  try {
    return (localStorage.getItem(`${CAD_GEMINI_KEY_PREFIX}${orgKey}`) || '').trim()
  } catch {
    return ''
  }
}

export function saveCadGeminiKey(orgKey: string, apiKey: string): void {
  if (typeof window === 'undefined') return
  try {
    const clean = apiKey.trim()
    if (!clean) localStorage.removeItem(`${CAD_GEMINI_KEY_PREFIX}${orgKey}`)
    else localStorage.setItem(`${CAD_GEMINI_KEY_PREFIX}${orgKey}`, clean)
  } catch {
    /* ignore quota errors */
  }
}

export interface AiExtractedDoor {
  wall: DoorWall
  offset: number
  width: number
  swing: DoorSwing
  gap: number
}

export interface AiExtractedTargetArea {
  x: number
  y: number
  w: number
  h: number
}

export interface AiExtractedPlan {
  planName?: string
  roomX: number
  roomY: number
  roomH: number
  roomPolygon?: RoomVertex[]
  doors: AiExtractedDoor[]
  pillars: PillarSpec[]
  targetArea?: AiExtractedTargetArea
  notes?: string
}

export interface AiExtractedCadRoom {
  roomX: number
  roomY: number
  roomH: number
  roomPolygon?: RoomVertex[]
  doors: AiExtractedDoor[]
  pillars: PillarSpec[]
  targetArea?: AiExtractedTargetArea
  plans?: AiExtractedPlan[]
  clientName?: string
  drawingName?: string
  notes?: string
}

function fileToBase64(file: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader()
    reader.onload = () => {
      const res = String(reader.result || '')
      const comma = res.indexOf(',')
      resolve(comma >= 0 ? res.slice(comma + 1) : res)
    }
    reader.onerror = () => reject(new Error('Failed to read uploaded file'))
    reader.readAsDataURL(file)
  })
}

export function parseAiRoomJson(rawText: string): AiExtractedCadRoom {
  let clean = String(rawText || '').trim()
  const fence = clean.match(/```(?:json)?\s*([\s\S]*?)```/i)
  if (fence && fence[1]) clean = fence[1].trim()
  const parsed = JSON.parse(clean)
  if (!parsed || typeof parsed !== 'object') {
    throw new Error('AI returned unexpected format')
  }

  const toPosInt = (v: unknown, def = 0): number => {
    const n = Number(v)
    return Number.isFinite(n) && n >= 0 ? Math.round(n) : def
  }

  const normalizePlan = (src: any, fallbackName?: string): AiExtractedPlan => {
    let roomX = Math.max(0, toPosInt(src?.roomX, 0))
    let roomY = Math.max(0, toPosInt(src?.roomY, 0))
    const roomH = Math.max(0, toPosInt(src?.roomH, 0))

    let roomPolygon: RoomVertex[] | undefined
    if (Array.isArray(src?.roomPolygon) && src.roomPolygon.length >= 3) {
      const rawVerts: RoomVertex[] = src.roomPolygon
        .map((v: any) => ({ x: toPosInt(v?.x, 0), y: toPosInt(v?.y, 0) }))
        .filter((v: RoomVertex) => Number.isFinite(v.x) && Number.isFinite(v.y))
      const minVx = rawVerts.length ? Math.min(...rawVerts.map((v) => v.x)) : 0
      const minVy = rawVerts.length ? Math.min(...rawVerts.map((v) => v.y)) : 0
      const shifted = rawVerts.map((v) => ({ x: v.x - minVx, y: v.y - minVy }))
      const ccw = normalizeRoomPolygon(shifted)
      if (ccw && ccw.length >= 3) {
        const pMaxX = Math.max(...ccw.map((v) => v.x))
        const pMaxY = Math.max(...ccw.map((v) => v.y))
        const isPlainRect =
          ccw.length === 4 &&
          ccw.every((v) => (Math.abs(v.x) <= 10 || Math.abs(v.x - pMaxX) <= 10) && (Math.abs(v.y) <= 10 || Math.abs(v.y - pMaxY) <= 10))
        if (!isPlainRect) {
          roomPolygon = ccw
          if (roomX <= 0) roomX = pMaxX
          if (roomY <= 0) roomY = pMaxY
        }
      }
    }

    const rawDoors = Array.isArray(src?.doors) ? src.doors : []
    const doors: AiExtractedDoor[] = rawDoors.map((d: any) => {
      const wallRaw = String(d?.wall || 'left').toLowerCase()
      const wall: DoorWall =
        wallRaw === 'right' || wallRaw === 'top' || wallRaw === 'bottom' ? wallRaw : 'left'
      const swingRaw = String(d?.swing || 'inward').toLowerCase()
      const swing: DoorSwing =
        swingRaw === 'outward' || swingRaw === 'double_inward' || swingRaw === 'double_outward' ? swingRaw : 'inward'
      return {
        wall,
        offset: toPosInt(d?.offset, 0),
        width: Math.max(450, Math.min(4000, toPosInt(d?.width, swing.startsWith('double') ? 1600 : 900))),
        swing,
        gap: Math.min(1000, toPosInt(d?.gap, swing.includes('outward') ? 0 : 150)),
      }
    })
    const rawPillars = Array.isArray(src?.pillars) ? src.pillars : []
    const pillars: PillarSpec[] = rawPillars
      .map((p: any, idx: number) => ({
        x: toPosInt(p?.x, 0),
        y: toPosInt(p?.y, 0),
        w: Math.max(100, Math.min(12000, toPosInt(p?.w, 300))),
        h: Math.max(100, Math.min(12000, toPosInt(p?.h, 300))),
        label: String(p?.label || `P${idx + 1}`).trim().slice(0, 24),
      }))
      .filter((p: PillarSpec) => p.w > 0 && p.h > 0)

    const rawTa = src?.targetArea
    const targetArea: AiExtractedTargetArea | undefined =
      rawTa && typeof rawTa === 'object' && toPosInt(rawTa.w, 0) > 0 && toPosInt(rawTa.h, 0) > 0
        ? {
            x: toPosInt(rawTa.x, 0),
            y: toPosInt(rawTa.y, 0),
            w: toPosInt(rawTa.w, 0),
            h: toPosInt(rawTa.h, 0),
          }
        : undefined

    return {
      planName: typeof src?.planName === 'string' && src.planName.trim() ? src.planName.trim() : fallbackName,
      roomX,
      roomY,
      roomH,
      ...(roomPolygon ? { roomPolygon } : {}),
      doors,
      pillars,
      targetArea,
      notes: typeof src?.notes === 'string' ? src.notes.trim() : undefined,
    }
  }

  const rawPlans = Array.isArray(parsed.plans) ? parsed.plans : []
  const normalizedPlans = rawPlans
    .map((pl: any, idx: number) => normalizePlan(pl, `Plan ${String.fromCharCode(65 + idx)}`))
    .filter((pl: AiExtractedPlan) => pl.roomX > 0 && pl.roomY > 0)

  const primary =
    normalizedPlans.length > 0 && (!parsed.roomX || !parsed.roomY)
      ? normalizedPlans[0]
      : normalizePlan(parsed, normalizedPlans[0]?.planName)

  const plans = normalizedPlans.length > 0 ? normalizedPlans : [primary]

  return {
    roomX: primary.roomX,
    roomY: primary.roomY,
    roomH: primary.roomH,
    ...(primary.roomPolygon ? { roomPolygon: primary.roomPolygon } : {}),
    doors: primary.doors,
    pillars: primary.pillars,
    targetArea: primary.targetArea,
    plans,
    clientName: typeof parsed.clientName === 'string' ? parsed.clientName.trim() : undefined,
    drawingName: typeof parsed.drawingName === 'string' ? parsed.drawingName.trim() : undefined,
    notes: typeof parsed.notes === 'string' ? parsed.notes.trim() : primary.notes,
  }
}

const FLOOR_PLAN_EXTRACTION_PROMPT = `You are a senior architectural CAD drafting engineer specializing in mobile compactor storage rooms.
Inspect this uploaded floor plan image or PDF (which may be a hand-drawn sketch on paper, an AutoCAD screenshot, rotated 90° or 180°, or a multi-page PDF containing multiple options).
First mentally orient each page upright so dimensions read naturally. Convert ALL measurements strictly into MILLIMETERS (mm):
- 1 ft = 304.8 mm (round to nearest integer mm).
- 1 inch = 25.4 mm, 1 cm = 10 mm, 1 m = 1000 mm. If an architectural CAD plan shows decimal numbers like 10.75, 9.30, 8.50, 6.59, 6.32, 6.19, 3.96, 1.45, treat them as METERS (9.30 -> 9300 mm, 6.59 -> 6590 mm, 1.45 -> 1450 mm).

Coordinate system per plan (in the oriented upright PLAN view, INNER CLEAR WALLS):
- IMPORTANT — IMAGE Y vs CAD Y AXIS MAPPING:
  • In an image, the TOP edge is at low pixel Y — in CAD coordinates (+Y UP), TOP OF IMAGE = HIGH Y (near roomY), and BOTTOM OF IMAGE = LOW Y (y = 0).
  • LEFT OF IMAGE = LOW X (x = 0), RIGHT OF IMAGE = HIGH X (near roomX).
  • Check EVERY cutout/shaft quadrant carefully! If a shaft/notch is in the TOP-LEFT of the image (e.g. "CHW S&R & TFA SHAFT", width 1.45m, height 3.96m hanging down from the top wall), its cutout is at LOW X (x = 0..1450), HIGH Y (y = topY - 3960 .. topY), leaving the alcove below it (x = 0..1450, y = 0..topY - 3960) OPEN inside the room! NEVER mirror a top-left shaft to bottom-right!
- roomX = overall clear bounding width left inner wall (0) -> right inner wall (roomX).
- roomY = overall clear bounding height bottom inner wall (0) -> max top inner wall (roomY).
- DIMENSION EXTENSION-TICK SUMMATION CHECK:
  • Inspect the exact red/grey extension ticks of every dimension line! Do NOT confuse a shaft-to-column-face span (e.g. 8.50 m stopping at a right corner column's left face) with the full room width.
  • Sum the top/middle horizontal chain (e.g. 1.45 shaft width + 9.30 clear right of shaft = 10.75 m -> 10750 mm) AND verify it equals the bottom wall chain (e.g. 5.95 + 2.00 door + 2.00 wall + 0.80 corner column projection = 10.75 m -> 10750 mm)!
- SLANTED / TAPERED / L-SHAPED / SHAFT-CUTOUT ROOMS: If ANY perimeter wall is angled/slanted (e.g. height tapers 6.59 -> 6.32 -> 6.19) OR there is an indented corner shaft (like CHW shaft at top-left), return "roomPolygon": [{"x": <mm>, "y": <mm>}, ...] tracing ONLY the outer structural inner perimeter corners counter-clockwise from bottom-left (0, 0).
  • STRAIGHT SLOPED EDGE RULE: If a top/side wall looks like ONE straight diagonal line, output ONLY its two endpoints and extrapolate linearly to the corners — do NOT add fake bends at internal gridlines!
  • CORNER COLUMNS ARE NOT WALL CUTOUTS: Where square/rectangular columns (like C12 at top-right or C26 at bottom-right) sit at corners and the room wall visibly continues behind/into them (e.g. column projects 0.80 m into room from the right wall), trace roomPolygon all the way to the outer corner (roomX = 10750) and put C12/C26 inside "pillars"! Only trace a cutout in roomPolygon for real enclosed shafts/outside rooms (like CHW shaft). Omit roomPolygon ONLY if the room is a plain 90° rectangle.
- Walls & Doors: "left" (x=0), "right" (x=roomX), "bottom" (y=0), "top" (y=roomY). Offset is measured in mm from 0 along that axis (bottom->top for left/right, left->right for top/bottom).
  • Inspect exact offsets & swings! Example: if a 1.00 m column sits at bottom-left (y=0..1000) and door D4 (1.20 m) sits right above it swinging inside -> wall="left", offset=1000, width=1200, swing="inward". If bottom wall has 5.95 m wall -> FRD2 (2.00 m) -> 2.00 m wall -> 0.80 m column, then offset=5950, width=2000, wall="bottom". If door leaves/arcs go BELOW the bottom wall (even partially near image edge), swing="double_outward" with gap=0!
- Pillars / Columns / Obstructions:
  • Measure each column's INTERIOR projection inside the clear room (e.g. if a 1.00x1.20 column sits 0.20 m inside the right wall and sticks out 0.80 m into the room, with 1.06 m drop from top ceiling or 1.00 m up from bottom floor, set w=800, h=1060 / 1000 flush against x = roomX - 800!).
  • Place C12 flush underneath the sloped top-right edge (x = roomX - colW, y = topRightY - colH) and C26 flush at bottom-right (x = roomX - colW, y = 0). Do NOT place columns inside excluded shaft cutouts outside roomPolygon.
- Sub-Area / Partial Compactor Zone: If the drawing marks a specific hatched/shaded compactor zone OR the user prompt specifies a partial area (e.g. "room 9ft x 12ft, compactor only in 5ft x 12ft left"), ALSO output "targetArea": { "x": <mm>, "y": <mm>, "w": <mm>, "h": <mm> }. Otherwise null.

If there are multiple pages or separate rooms/options (e.g. Plan A on page 1, Plan B on page 2), include ALL of them inside "plans" AND mirror Plan A at the top level.
Return STRICT JSON ONLY:
{
  "roomX": <integer mm>,
  "roomY": <integer mm>,
  "roomH": <integer mm or 0>,
  "roomPolygon": [{ "x": 0, "y": 0 }, ... ] or null,
  "doors": [{ "wall": "left"|"right"|"top"|"bottom", "offset": <mm>, "width": <mm>, "swing": "inward"|"double_inward"|"outward"|"double_outward", "gap": 150 }],
  "pillars": [{ "x": <mm>, "y": <mm>, "w": <mm>, "h": <mm>, "label": "P1" }],
  "targetArea": null,
  "plans": [
    {
      "planName": "Plan A",
      "roomX": <mm>,
      "roomY": <mm>,
      "roomH": <mm>,
      "roomPolygon": [...] or null,
      "doors": [...],
      "pillars": [...],
      "notes": "<summary>"
    }
  ],
  "clientName": "<if shown else empty>",
  "drawingName": "<title if shown else empty>",
  "notes": "<short summary of detected width checks, cutouts, doors & pillars>"
}`

export const DEFAULT_GEMINI_MODELS = [
  'gemini-2.5-pro',
  'gemini-2.5-flash',
  'gemini-3-flash-preview',
  'gemini-flash-latest',
]

export async function extractRoomLayoutWithGemini(
  file: File,
  apiKey: string,
  preferredModel?: string,
  userInstruction?: string,
): Promise<AiExtractedCadRoom> {
  const cleanKey = apiKey.trim()
  if (!cleanKey) {
    throw new Error('Please enter your Gemini API key first.')
  }
  const extraPrompt = userInstruction && userInstruction.trim()
    ? `\n\nUSER REQUIREMENT / TARGET AREA:\n${userInstruction.trim()}`
    : ''

  const mimeType =
    file.type && (file.type.startsWith('image/') || file.type === 'application/pdf')
      ? file.type
      : file.name.toLowerCase().endsWith('.pdf')
        ? 'application/pdf'
        : 'image/png'

  const base64Data = await fileToBase64(file)
  const modelsToTry = preferredModel
    ? [preferredModel, ...DEFAULT_GEMINI_MODELS.filter((m) => m !== preferredModel)]
    : DEFAULT_GEMINI_MODELS

  let lastErr = ''
  for (const model of modelsToTry) {
    const endpoint = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:generateContent?key=${encodeURIComponent(cleanKey)}`
    let resp: Response
    try {
      resp = await fetch(endpoint, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          contents: [
            {
              role: 'user',
              parts: [
                { text: FLOOR_PLAN_EXTRACTION_PROMPT + extraPrompt },
                { inlineData: { mimeType, data: base64Data } },
              ],
            },
          ],
          generationConfig: {
            temperature: 0.1,
            responseMimeType: 'application/json',
          },
        }),
      })
    } catch (netErr) {
      throw new Error(
        `Network/CORS error calling Gemini API (${(netErr as Error)?.message || 'Failed to fetch'}). Refresh the app (Ctrl+Shift+R) and check internet access.`,
      )
    }

    if (resp.ok) {
      const json = await resp.json()
      const rawText =
        json?.candidates?.[0]?.content?.parts
          ?.map((p: any) => p?.text || '')
          .join('\n') || ''
      if (!rawText) {
        lastErr = `Model ${model} returned an empty response.`
        continue
      }
      return parseAiRoomJson(rawText)
    }

    let errMsg = `Gemini API error (${resp.status})`
    try {
      const errJson = await resp.json()
      errMsg = errJson?.error?.message || errMsg
    } catch {
      /* ignore parse failure */
    }
    lastErr = errMsg
    // Retry next model automatically if model unavailable / 404 / deprecated / rate-limited / overloaded
    if (
      resp.status === 404 ||
      resp.status === 429 ||
      resp.status === 503 ||
      /no longer available|not found|not supported|quota|RESOURCE_EXHAUSTED|overloaded/i.test(errMsg)
    ) {
      continue
    }
    throw new Error(errMsg)
  }

  throw new Error(lastErr || 'No compatible Gemini vision model responded cleanly.')
}
