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
Inspect this uploaded floor plan image or PDF (which may be a hand-drawn sketch on paper, rotated 90° or 180°, or a multi-page PDF containing multiple options like Plan A and Plan B).
First mentally orient each page upright so handwritten/printed dimensions read naturally. Convert ALL measurements strictly into MILLIMETERS (mm):
- 1 ft = 304.8 mm (round cleanly to nearest integer mm, e.g. 22 ft = 6706 mm, 48 ft = 14630 mm, 15 ft = 4572 mm, 36 ft = 10973 mm, 10 ft = 3048 mm, 9 ft = 2743 mm)
- 1 inch = 25.4 mm, 1 cm = 10 mm, 1 m = 1000 mm. If an architectural CAD plan shows decimal numbers without units like 10.75, 8.48, 6.59, 6.38, 6.18, 4.01, treat them as METERS (10.75 m = 10750 mm, 6.59 m = 6590 mm, 4.01 m = 4010 mm).

Coordinate system per plan (in the oriented upright PLAN view, inner clear walls):
- Keep "width" (e.g. 22 ft width written across top/bottom) as roomX, and "length" (e.g. 48 ft length written along left/right) as roomY whenever the sketch shows width horizontally and length vertically! Do NOT flip width and length unless the sketch itself is horizontal landscape. For slanted/tapered rooms, roomX and roomY are the overall bounding width & max height.
- Origin (0, 0) is the BOTTOM-LEFT inner corner of the room bounding box.
- X runs horizontally Left (0) -> Right (roomX). Y runs vertically Bottom (0) -> Top (roomY).
- SLANTED / TAPERED / L-SHAPED / CUTOUT ROOMS: If ANY perimeter wall is angled/slanted (e.g., height tapers across grid lines 6.59, 6.38, 6.18) OR there is an indented corner/shaft cutout (e.g. top width 8.48 m vs bottom width 10.75 m), YOU MUST ALSO return "roomPolygon": [{"x": <mm>, "y": <mm>}, ...] tracing the clear inner room perimeter corners counter-clockwise starting from bottom-left!
  • CRITICAL — STRAIGHT SLOPED EDGE RULE: If the top/side wall looks visually like ONE straight diagonal line between two room corners, output ONLY its two endpoints — do NOT add artificial bend vertices halfway across at internal dimension gridlines!
  • CRITICAL — FULL-WALL SPAN vs COLUMN-GAP SPAN: Always inspect WHERE a vertical dimension line's extension ticks start and end! Only dimensions spanning all the way from the bottom wall (y=0) to the top wall give the true ceiling/wall height (e.g. 6.59, 6.38, 6.18). If the rightmost vertical dimension (e.g. 4.01) stops at the INNER FACES OF TOP-RIGHT & BOTTOM-RIGHT CORNER COLUMNS (not reaching y=0 and top wall!), compute the sloped top-wall right Y by linearly continuing the straight slope (e.g. 6.59 -> 6.38 -> 6.18 -> ~5.77 m = 5770 mm), NOT by bending down to 4010 mm! Omit roomPolygon ONLY if the room is a plain 90-degree rectangle.
- Walls: "left" (x=0), "right" (x=roomX), "bottom" (y=0), "top" (y=roomY). Offset is measured in mm from 0 along that wall.
- Doors: any angled door leaf triangle, swing arc, or door gap on a perimeter wall -> swing "inward", "double_inward" (2 arcs inside), "outward" (1 arc outside), or "double_outward" (2 symmetrical arcs outside, ~1500-1800 mm wide if unlabelled; single doors ~900 mm). Set gap=0 on outward doors unless inside clearance is explicitly marked.
- Pillars / Columns / Obstructions: CRITICAL — verify WHICH wall corner the column sits against and scale its width/height accurately against the room dimensions (e.g. ~850-900 mm square columns when two corner columns leave 4010 mm clear inside a ~5770 mm right edge!). Top-right corner column must sit flush underneath the actual sloped top-right corner edge (roomX - colW, topWallAtRight - colH). Do NOT place columns inside empty exterior/void areas already excluded outside roomPolygon (such as inside a top-left shaft notch outside the inner room boundary).
- Sub-Area / Partial Compactor Zone: If the drawing marks a specific hatched/shaded sub-zone OR the user prompt specifies a partial area inside the room (e.g. "room 9ft x 12ft, compactor only in 5ft x 12ft left"), ALSO output "targetArea": { "x": <mm>, "y": <mm>, "w": <mm>, "h": <mm> }. Otherwise omit targetArea or set null.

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
      "doors": [...],
      "pillars": [...],
      "notes": "<summary>"
    }
  ],
  "clientName": "<if shown else empty>",
  "drawingName": "<title if shown else empty>",
  "notes": "<short summary of detected pages, units, doors & pillars>"
}`

export const DEFAULT_GEMINI_MODELS = [
  'gemini-3-flash-preview',
  'gemini-3.5-flash-lite',
  'gemini-flash-latest',
  'gemini-2.5-flash',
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
    // Retry next model automatically if model unavailable / 404 / deprecated
    if (resp.status === 404 || /no longer available|not found|not supported/i.test(errMsg)) {
      continue
    }
    throw new Error(errMsg)
  }

  throw new Error(lastErr || 'No compatible Gemini vision model responded cleanly.')
}
