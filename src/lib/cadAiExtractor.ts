/**
 * Gemini Vision AI Floor-Plan Extractor for Myriad CAD Studio
 * Reads an uploaded floor-plan image (PNG/JPG/WebP) or PDF using the user's
 * Gemini API key and returns structured room dimensions (mm), doors, and pillars.
 */

import type { DoorSwing, DoorWall, PillarSpec } from './cadLayoutEngine'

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

export interface AiExtractedCadRoom {
  roomX: number
  roomY: number
  roomH: number
  doors: AiExtractedDoor[]
  pillars: PillarSpec[]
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

  const roomX = Math.max(0, toPosInt(parsed.roomX, 0))
  const roomY = Math.max(0, toPosInt(parsed.roomY, 0))
  const roomH = Math.max(0, toPosInt(parsed.roomH, 0))

  const rawDoors = Array.isArray(parsed.doors) ? parsed.doors : []
  const doors: AiExtractedDoor[] = rawDoors.map((d: any) => {
    const wallRaw = String(d?.wall || 'left').toLowerCase()
    const wall: DoorWall =
      wallRaw === 'right' || wallRaw === 'top' || wallRaw === 'bottom' ? wallRaw : 'left'
    const swingRaw = String(d?.swing || 'inward').toLowerCase()
    const swing: DoorSwing =
      swingRaw === 'outward' || swingRaw === 'double_inward' ? swingRaw : 'inward'
    return {
      wall,
      offset: toPosInt(d?.offset, 0),
      width: Math.max(450, Math.min(3000, toPosInt(d?.width, 900))),
      swing,
      gap: Math.min(1000, toPosInt(d?.gap, 150)),
    }
  })

  const rawPillars = Array.isArray(parsed.pillars) ? parsed.pillars : []
  const pillars: PillarSpec[] = rawPillars
    .map((p: any, idx: number) => ({
      x: toPosInt(p?.x, 0),
      y: toPosInt(p?.y, 0),
      w: Math.max(100, Math.min(3000, toPosInt(p?.w, 300))),
      h: Math.max(100, Math.min(3000, toPosInt(p?.h, 300))),
      label: String(p?.label || `P${idx + 1}`).trim().slice(0, 16),
    }))
    .filter((p: PillarSpec) => p.w > 0 && p.h > 0)

  return {
    roomX,
    roomY,
    roomH,
    doors,
    pillars,
    clientName: typeof parsed.clientName === 'string' ? parsed.clientName.trim() : undefined,
    drawingName: typeof parsed.drawingName === 'string' ? parsed.drawingName.trim() : undefined,
    notes: typeof parsed.notes === 'string' ? parsed.notes.trim() : undefined,
  }
}

const FLOOR_PLAN_EXTRACTION_PROMPT = `You are a senior architectural CAD drafting engineer specializing in mobile compactor storage rooms.
Inspect this uploaded floor plan image or PDF carefully and convert ALL measurements strictly into MILLIMETERS (mm).
(Conversions: 1 ft = 304.8 mm, 1 inch = 25.4 mm, 1 cm = 10 mm, 1 m = 1000 mm.)

Coordinate system (looking straight down at the room PLAN, inner clear walls):
- Origin (0, 0) is the BOTTOM-LEFT inner corner of the room.
- X runs horizontally Left (0) -> Right (roomX).
- Y runs vertically Bottom (0) -> Top (roomY).
- Walls: "left" (x=0, offset measured upward from y=0), "right" (x=roomX, offset measured upward from y=0), "bottom" (y=0, offset measured rightward from x=0), "top" (y=roomY, offset measured rightward from x=0).
- Doors: swing is "inward", "double_inward", or "outward". Estimate opening width (e.g. 900 mm standard) and offset along its wall.
- Pillars / Columns / Ducts / Obstructions inside or projecting into the room: output each as { x, y, w, h, label } where (x, y) is the bottom-left corner of the pillar inside the room (mm from origin 0,0), w is width along X, h is depth along Y.

Return STRICT JSON ONLY matching this schema (no extra commentary):
{
  "roomX": <integer mm inner width>,
  "roomY": <integer mm inner length>,
  "roomH": <integer mm clear ceiling height, or 0 if not shown>,
  "doors": [
    { "wall": "left"|"right"|"top"|"bottom", "offset": <mm>, "width": <mm>, "swing": "inward"|"double_inward"|"outward", "gap": <recommended clear gap mm, e.g. 150> }
  ],
  "pillars": [
    { "x": <mm>, "y": <mm>, "w": <mm>, "h": <mm>, "label": "P1" }
  ],
  "clientName": "<string if written on plan else empty>",
  "drawingName": "<room name / title if written else empty>",
  "notes": "<short summary of detected scale, doors, and pillars>"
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
): Promise<AiExtractedCadRoom> {
  const cleanKey = apiKey.trim()
  if (!cleanKey) {
    throw new Error('Please enter your Gemini API key first.')
  }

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
                { text: FLOOR_PLAN_EXTRACTION_PROMPT },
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
