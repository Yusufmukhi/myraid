import { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import { Project } from '../../lib/api'
import {
  ACI_DARK,
  ACI_LIGHT,
  buildCompactorDxfString,
  CompactorCadParams,
  CompactorCadResult,
  DoorSpec,
  DoorSwing,
  DoorWall,
  EndUnitPref,
  getDoorClearDepth,
  OrientationPref,
  parseDxfEntities,
  SidePref,
  solveCompactorCadLayouts,
} from '../../lib/cadLayoutEngine'
import { useUI } from '../ui'

interface Props {
  projects: Project[]
  currentProject: Project | null
  sidebarHidden?: boolean
  onToggleSidebar?: () => void
}

type CamMode = 'full' | 'plan' | 'elev' | 'table'

export function CadLayoutPage({ projects, currentProject, sidebarHidden = false, onToggleSidebar }: Props) {
  const { toast } = useUI()
  const [controlsHidden, setControlsHidden] = useState(false)

  const [roomX, setRoomX] = useState(3993)
  const [roomY, setRoomY] = useState(4920)
  const [roomH, setRoomH] = useState(3040)
  const [clientName, setClientName] = useState('Kalamiti EPC Pvt Ltd')
  const [dwgNo, setDwgNo] = useState('MSSLP/26-27/MT-SL/1928')

  const [doors, setDoors] = useState<DoorSpec[]>([
    { wall: 'left', offset: 0, width: 900, swing: 'inward', gap: 0 },
    { wall: 'right', offset: 3872, width: 1048, swing: 'inward', gap: 0 },
  ])

  const [autoBays, setAutoBays] = useState(true)
  const [allowedBays, setAllowedBays] = useState<number[]>([915, 1170, 750])
  const [manualBayWidths, setManualBayWidths] = useState<number[]>([915, 915, 915])

  const [autoUnits, setAutoUnits] = useState(true)
  const [orientationPref, setOrientationPref] = useState<OrientationPref>('horizontal')
  const [aisleSidePref, setAisleSidePref] = useState<SidePref>('start')
  const [handleSidePref, setHandleSidePref] = useState<SidePref>('end')
  const [handleGapMm, setHandleGapMm] = useState(1148)
  const [backGapMm, setBackGapMm] = useState(100)
  const [sffuDepth, setSffuDepth] = useState(330)
  const [dfmuDepth, setDfmuDepth] = useState(610)
  const [endUnitPref, setEndUnitPref] = useState<EndUnitPref>('dfmu_door')
  const [manualDfmuQty, setManualDfmuQty] = useState(5)
  const [compartmentsPref, setCompartmentsPref] = useState<'auto' | number>(7)
  const [walkingMm, setWalkingMm] = useState(900)
  const [trackCount, setTrackCount] = useState(2)
  const [trackSideOffset, setTrackSideOffset] = useState(400)

  const [selectedRankIdx, setSelectedRankIdx] = useState(0)
  const [darkCad, setDarkCad] = useState(true)
  const [activeCamMode, setActiveCamMode] = useState<CamMode>('plan')
  const [hiddenLayers, setHiddenLayers] = useState<Set<string>>(new Set())
  const [importedDxfStr, setImportedDxfStr] = useState<string | null>(null)
  const [importedFileName, setImportedFileName] = useState<string | null>(null)
  const [importQtnId, setImportQtnId] = useState<string>(currentProject?.id || '')

  const canvasRef = useRef<HTMLCanvasElement | null>(null)
  const fileInputRef = useRef<HTMLInputElement | null>(null)
  const camRef = useRef<{ scale: number; ox: number; oy: number }>({ scale: 0.08, ox: 40, oy: 590 })
  const dragRef = useRef<{ active: boolean; lastX: number; lastY: number }>({ active: false, lastX: 0, lastY: 0 })

  const params = useMemo<CompactorCadParams>(
    () => ({
      roomX: Math.max(1200, roomX || 3993),
      roomY: Math.max(1200, roomY || 4920),
      roomH: Math.max(1500, roomH || 3040),
      doors,
      allowedBays: allowedBays.length > 0 ? allowedBays : [915],
      autoBays,
      manualBayWidths,
      autoUnits,
      orientationPref,
      aisleSidePref,
      handleSidePref,
      handleGapMm: Math.max(150, handleGapMm || 500),
      backGapMm: Math.max(100, backGapMm || 100),
      sffuDepth,
      dfmuDepth,
      endUnitPref,
      manualDfmuQty: Math.max(0, manualDfmuQty || 0),
      compartmentsPref,
      walkingMm: Math.max(600, walkingMm || 750),
      trackCount,
      trackSideOffset: Math.max(150, trackSideOffset || 400),
      clientName: clientName || 'CLIENT',
      dwgNo: dwgNo || 'MSSLP/26-27/CAD',
    }),
    [
      roomX,
      roomY,
      roomH,
      doors,
      allowedBays,
      autoBays,
      manualBayWidths,
      autoUnits,
      orientationPref,
      aisleSidePref,
      handleSidePref,
      handleGapMm,
      backGapMm,
      sffuDepth,
      dfmuDepth,
      endUnitPref,
      manualDfmuQty,
      compartmentsPref,
      walkingMm,
      trackCount,
      trackSideOffset,
      clientName,
      dwgNo,
    ],
  )

  const rankedLayouts = useMemo<CompactorCadResult[]>(() => solveCompactorCadLayouts(params), [params])
  const chosen = rankedLayouts[Math.min(selectedRankIdx, Math.max(0, rankedLayouts.length - 1))] || rankedLayouts[0]

  const generatedDxfStr = useMemo(() => (chosen ? buildCompactorDxfString(chosen) : ''), [chosen])
  const activeDxfStr = importedDxfStr ?? generatedDxfStr
  const parsed = useMemo(() => parseDxfEntities(activeDxfStr), [activeDxfStr])

  const drawCanvas = useCallback(() => {
    const canvas = canvasRef.current
    if (!canvas) return
    const ctx = canvas.getContext('2d')
    if (!ctx) return
    const cw = canvas.clientWidth
    const ch = canvas.clientHeight
    if (cw <= 0 || ch <= 0) return

    const dpr = window.devicePixelRatio || 1
    if (canvas.width !== Math.round(cw * dpr) || canvas.height !== Math.round(ch * dpr)) {
      canvas.width = Math.round(cw * dpr)
      canvas.height = Math.round(ch * dpr)
    }
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0)
    ctx.fillStyle = darkCad ? '#0b1017' : '#ffffff'
    ctx.fillRect(0, 0, cw, ch)

    const pal = darkCad ? ACI_DARK : ACI_LIGHT
    const cam = camRef.current
    const tx = (x: number) => x * cam.scale + cam.ox
    const ty = (y: number) => cam.oy - y * cam.scale
    ctx.lineWidth = 1.35

    for (const e of parsed.entities) {
      if (hiddenLayers.has(e.layer)) continue
      const col = pal[e.color] || pal[7]
      ctx.strokeStyle = col
      ctx.fillStyle = col
      if (e.type === 'LINE' && e.x1 !== undefined && e.y1 !== undefined && e.x2 !== undefined && e.y2 !== undefined) {
        ctx.beginPath()
        ctx.moveTo(tx(e.x1), ty(e.y1))
        ctx.lineTo(tx(e.x2), ty(e.y2))
        ctx.stroke()
      } else if (e.type === 'POLYLINE' && e.pts.length >= 2) {
        ctx.beginPath()
        ctx.moveTo(tx(e.pts[0][0]), ty(e.pts[0][1]))
        for (let k = 1; k < e.pts.length; k++) ctx.lineTo(tx(e.pts[k][0]), ty(e.pts[k][1]))
        if (e.closed) ctx.closePath()
        ctx.stroke()
      } else if (e.type === 'CIRCLE' && e.x1 !== undefined && e.y1 !== undefined && e.h !== undefined) {
        ctx.beginPath()
        ctx.arc(tx(e.x1), ty(e.y1), Math.max(1.5, e.h * cam.scale), 0, Math.PI * 2)
        ctx.stroke()
      } else if (e.type === 'ARC' && e.x1 !== undefined && e.y1 !== undefined && e.h !== undefined && e.a1 !== undefined && e.a2 !== undefined) {
        ctx.beginPath()
        ctx.arc(tx(e.x1), ty(e.y1), Math.max(1, e.h * cam.scale), -(e.a2 * Math.PI) / 180, -(e.a1 * Math.PI) / 180)
        ctx.stroke()
      } else if (
        e.type === 'SOLID' &&
        e.x1 !== undefined &&
        e.y1 !== undefined &&
        e.x2 !== undefined &&
        e.y2 !== undefined &&
        e.x3 !== undefined &&
        e.y3 !== undefined
      ) {
        ctx.beginPath()
        ctx.moveTo(tx(e.x1), ty(e.y1))
        ctx.lineTo(tx(e.x2), ty(e.y2))
        ctx.lineTo(tx(e.x3), ty(e.y3))
        ctx.closePath()
        ctx.fill()
      } else if (e.type === 'TEXT' && e.str && e.h !== undefined) {
        const pxSize = Math.max(6, e.h * cam.scale)
        if (pxSize < 4.5) continue
        ctx.save()
        const rawX = e.hAlign ? (e.x2 ?? e.x1 ?? 0) : (e.x1 ?? 0)
        const rawY = e.hAlign ? (e.y2 ?? e.y1 ?? 0) : (e.y1 ?? 0)
        ctx.translate(tx(rawX), ty(rawY))
        if (e.a1) ctx.rotate((-e.a1 * Math.PI) / 180)
        ctx.font = `bold ${pxSize}px monospace`
        ctx.textAlign = e.hAlign === 1 ? 'center' : e.hAlign === 2 ? 'right' : 'left'
        ctx.textBaseline = 'middle'
        ctx.fillText(e.str, 0, 0)
        ctx.restore()
      }
    }
  }, [darkCad, hiddenLayers, parsed.entities])

  const applyCameraPreset = useCallback(
    (mode: CamMode) => {
      setActiveCamMode(mode)
      const canvas = canvasRef.current
      if (!canvas) return
      const cw = canvas.clientWidth
      const ch = canvas.clientHeight
      if (cw <= 0 || ch <= 0) return

      let minX = 0
      let minY = 0
      let maxX = 18500
      let maxY = 12800
      if (mode === 'plan' && chosen) {
        minX = 550
        minY = 1450
        maxX = 2450 + chosen.roomWidthX
        maxY = 3550 + chosen.roomLengthY
      } else if (mode === 'elev' && chosen) {
        minX = 6800
        minY = 7150
        maxX = 8550 + chosen.systemSpan
        maxY = Math.max(11850, 8250 + chosen.roomHeightH)
      } else if (mode === 'table') {
        minX = 13300
        minY = 300
        maxX = 18350
        maxY = 12550
      }

      const scale = Math.min((cw - 32) / Math.max(1, maxX - minX), (ch - 32) / Math.max(1, maxY - minY))
      camRef.current = {
        scale,
        ox: (cw - (maxX - minX) * scale) / 2 - minX * scale,
        oy: ch - (ch - (maxY - minY) * scale) / 2 + minY * scale,
      }
      drawCanvas()
    },
    [chosen, drawCanvas],
  )

  useEffect(() => {
    setImportedDxfStr(null)
    setImportedFileName(null)
    applyCameraPreset(activeCamMode)
  }, [generatedDxfStr]) // eslint-disable-line react-hooks/exhaustive-deps

  useEffect(() => {
    drawCanvas()
  }, [drawCanvas])

  useEffect(() => {
    const t = setTimeout(() => applyCameraPreset(activeCamMode), 180)
    return () => clearTimeout(t)
  }, [controlsHidden, sidebarHidden]) // eslint-disable-line react-hooks/exhaustive-deps

  useEffect(() => {
    const onResize = () => applyCameraPreset(activeCamMode)
    window.addEventListener('resize', onResize)
    return () => window.removeEventListener('resize', onResize)
  }, [activeCamMode, applyCameraPreset])

  const loadPreset = (preset: 'kalamiti' | 'vikram' | 'abba9ft') => {
    setSelectedRankIdx(0)
    if (preset === 'kalamiti') {
      setRoomX(3993)
      setRoomY(4920)
      setRoomH(3040)
      setClientName('Kalamiti EPC Pvt Ltd')
      setDwgNo('MSSLP/26-27/MT-SL/1928')
      setDoors([
        { wall: 'left', offset: 0, width: 900, swing: 'inward', gap: 0 },
        { wall: 'right', offset: 3872, width: 1048, swing: 'inward', gap: 0 },
      ])
      setOrientationPref('horizontal')
      setAisleSidePref('start')
      setHandleSidePref('end')
      setHandleGapMm(1148)
      setBackGapMm(100)
      setCompartmentsPref(7)
      setAutoBays(true)
      setAutoUnits(true)
      setSffuDepth(330)
      setDfmuDepth(610)
      setEndUnitPref('dfmu_door')
      setWalkingMm(900)
      setTrackCount(2)
      setTrackSideOffset(400)
    } else if (preset === 'vikram') {
      setRoomX(4612)
      setRoomY(5734)
      setRoomH(3040)
      setClientName('VIKRAM SOLAR.')
      setDwgNo('MSSLP/26-27/MT-SL/1935')
      setDoors([{ wall: 'top', offset: 200, width: 1160, swing: 'double_inward', gap: 0 }])
      setOrientationPref('vertical')
      setAisleSidePref('start')
      setHandleSidePref('end')
      setHandleGapMm(1059)
      setBackGapMm(100)
      setCompartmentsPref(7)
      setAutoBays(true)
      setAutoUnits(true)
      setSffuDepth(330)
      setDfmuDepth(610)
      setEndUnitPref('sfmu')
      setWalkingMm(757)
      setTrackCount(2)
      setTrackSideOffset(400)
    } else {
      setRoomX(4572)
      setRoomY(6096)
      setRoomH(2743)
      setClientName('15x20x9 FT ROOM')
      setDwgNo('MSSLP/26-27/15X20-9FT')
      setDoors([{ wall: 'left', offset: 200, width: 900, swing: 'outward', gap: 150 }])
      setOrientationPref('auto')
      setAisleSidePref('auto')
      setHandleSidePref('auto')
      setHandleGapMm(550)
      setBackGapMm(100)
      setCompartmentsPref('auto')
      setAutoBays(true)
      setAutoUnits(true)
      setSffuDepth(330)
      setDfmuDepth(610)
      setEndUnitPref('auto')
      setWalkingMm(750)
      setTrackCount(3)
      setTrackSideOffset(400)
    }
  }

  const handleImportFromQtn = (projId: string) => {
    const p = projects.find((x) => x.id === projId)
    if (!p) {
      toast('Select a quotation first.', 'err')
      return
    }
    const sysInputs = Array.isArray(p.summary?.systems) && p.summary.systems.length > 0
      ? p.summary.systems[0]?.overrides || p.inputs || {}
      : p.inputs || {}
    const bayCount = Math.max(1, Number(sysInputs['Total cal!B3']) || 3)
    const bayW = Math.max(500, Number(sysInputs['Total cal!D3']) || 915)
    const sysHt = Number(sysInputs['Total cal!C3']) || 0
    const dfmuD = Number(sysInputs['Total cal!E3']) || 610
    const sffuD = Number(sysInputs['Total cal!E11']) || 330
    const dfmuQ = Number(sysInputs['Total cal!G4']) || 0
    const sfmuQ = Number(sysInputs['Total cal!G8']) || 0
    const sffuQ = Number(sysInputs['Total cal!G12']) || 0
    const dfmudQ = Number(sysInputs['Total cal!G20']) || 0

    const cName = p.summary?.client_info?.buyer_name || p.summary?.client_name || 'CLIENT'
    const qNo = p.summary?.client_info?.qtn_no || p.name || 'QTN'
    const ordNo = p.summary?.order_details?.order_no

    setClientName(String(cName))
    setDwgNo(String(ordNo ? `${ordNo} / ${qNo}` : qNo))
    if (sysHt >= 1500) setRoomH(Math.round(sysHt + 40))

    const nextBays = Array.from({ length: bayCount }, () => bayW)
    setAutoBays(false)
    setManualBayWidths(nextBays)

    const resolvedDfmuD = dfmuD >= 850 ? 900 : dfmuD >= 700 ? 762 : 610
    const resolvedSffuD = sffuD >= 440 ? 475 : sffuD >= 370 ? 406 : 330
    setDfmuDepth(resolvedDfmuD)
    setSffuDepth(resolvedSffuD)

    const inferredDfmu = Math.max(0, dfmuQ)
    const inferredEnd: EndUnitPref = dfmudQ > 0 ? 'dfmu_door' : sfmuQ > 0 ? 'sfmu' : sffuQ >= 2 ? 'dual_sffu' : 'dfmu_door'
    setAutoUnits(false)
    setEndUnitPref(inferredEnd)
    setManualDfmuQty(inferredDfmu)

    // Ensure Room envelope comfortably accommodates imported units + bays so initial view has 0 overlap
    const estDepth = resolvedSffuD + inferredDfmu * resolvedDfmuD + (inferredEnd === 'sfmu' ? 475 : inferredEnd === 'dfmu_door' ? resolvedDfmuD + 30 : resolvedSffuD) + walkingMm
    const estSpan = nextBays.reduce((a, b) => a + b, 0) + Math.max(handleGapMm, 550) + Math.max(backGapMm, 100)
    if (orientationPref === 'horizontal') {
      setRoomX(Math.max(2500, estSpan))
      setRoomY(Math.max(2500, estDepth))
    } else {
      setRoomX(Math.max(2500, estDepth))
      setRoomY(Math.max(2500, estSpan))
    }
    setSelectedRankIdx(0)
    toast(`Loaded specs from ${qNo} (${bayCount}×${bayW} mm bays, DFMU=${inferredDfmu})`)
  }

  const handleDownloadDxf = () => {
    const content = activeDxfStr
    if (!content) return
    const blob = new Blob([content], { type: 'application/dxf' })
    const a = document.createElement('a')
    a.href = URL.createObjectURL(blob)
    a.download = `${(dwgNo || 'Myriad_Layout').replace(/[^a-zA-Z0-9_-]/g, '_')}.dxf`
    a.click()
    URL.revokeObjectURL(a.href)
  }

  const toggleAllowedBay = (val: number, checked: boolean) => {
    setSelectedRankIdx(0)
    setAllowedBays((prev) => {
      if (checked) return prev.includes(val) ? prev : [...prev, val]
      const next = prev.filter((x) => x !== val)
      return next.length > 0 ? next : [val]
    })
  }

  const trackGaps: number[] = []
  if (chosen) {
    for (let t = 0; t < chosen.trackOffsets.length - 1; t++) {
      trackGaps.push(chosen.trackOffsets[t + 1] - chosen.trackOffsets[t])
    }
  }

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
      {/* Top Action Bar */}
      <div
        className="card"
        style={{
          display: 'flex',
          flexWrap: 'wrap',
          alignItems: 'center',
          justifyContent: 'space-between',
          gap: 10,
          padding: '10px 14px',
        }}
      >
        <div>
          <div style={{ fontWeight: 700, fontSize: 15, color: '#0f172a' }}>
            Compactor CAD (.DXF) &amp; Engineering Layout Studio
          </div>
          <div style={{ fontSize: 12, color: '#64748b' }}>
            Admin Only · Door Non-Interference · 400 mm Track Spacing · 3-Arm Handles · Height (−40 Top / −60 Trolley+Track)
          </div>
        </div>

        <div style={{ display: 'flex', flexWrap: 'wrap', alignItems: 'center', gap: 8 }}>
          {onToggleSidebar && (
            <button
              type="button"
              className="btn ghost sm"
              onClick={onToggleSidebar}
              title={sidebarHidden ? 'Show Left Website Menu' : 'Hide Left Website Menu'}
            >
              {sidebarHidden ? '☰ Open Menu' : '◀ Hide Menu'}
            </button>
          )}
          <button
            type="button"
            className="btn ghost sm"
            onClick={() => setControlsHidden((v) => !v)}
            title={controlsHidden ? 'Show CAD Input Controls' : 'Hide Inputs for Full-Screen Drawing'}
          >
            {controlsHidden ? '⚙ Show Inputs' : '◀ Hide Inputs'}
          </button>
          {projects.length > 0 && (
            <div style={{ display: 'flex', alignItems: 'center', gap: 4 }}>
              <select
                className="select-input compact"
                value={importQtnId}
                onChange={(e) => setImportQtnId(e.target.value)}
                style={{ maxWidth: 210, fontSize: 12 }}
                aria-label="Choose quotation to import dimensions"
              >
                <option value="">Import QTN Specs...</option>
                {projects.slice(0, 60).map((p) => (
                  <option key={p.id} value={p.id}>
                    {p.summary?.client_info?.qtn_no || p.name} ({p.summary?.client_info?.buyer_name || p.summary?.client_name || 'Client'})
                  </option>
                ))}
              </select>
              <button
                type="button"
                className="btn ghost sm"
                disabled={!importQtnId}
                onClick={() => handleImportFromQtn(importQtnId)}
              >
                Load QTN
              </button>
            </div>
          )}

          <button type="button" className="btn ghost sm" onClick={() => fileInputRef.current?.click()}>
            Open .DXF
          </button>
          <input
            ref={fileInputRef}
            type="file"
            accept=".dxf"
            style={{ display: 'none' }}
            onChange={async (e) => {
              const f = e.target.files?.[0]
              if (!f) return
              const txt = await f.text()
              setImportedDxfStr(txt)
              setImportedFileName(f.name)
              setHiddenLayers(new Set())
              applyCameraPreset('full')
            }}
          />
          <button type="button" className="btn ghost sm" onClick={() => setDarkCad((v) => !v)}>
            {darkCad ? 'Theme: AutoCAD Dark' : 'Theme: Paper White'}
          </button>
          <button type="button" className="btn primary sm" onClick={handleDownloadDxf}>
            ⬇ Download Editable .DXF
          </button>
        </div>
      </div>

      {/* Main Split Workspace: Controls Left, CAD Canvas Right */}
      <div
        style={{
          display: 'grid',
          gridTemplateColumns: controlsHidden ? '1fr' : 'minmax(310px, 370px) minmax(0, 1fr)',
          gap: 12,
          alignItems: 'start',
        }}
      >
        {/* Left Parameter Column */}
        {!controlsHidden && (
        <div style={{ display: 'flex', flexDirection: 'column', gap: 10, maxHeight: 'calc(100vh - 150px)', overflowY: 'auto', paddingRight: 4 }}>
          {/* 1. Room & Height Formula */}
          <div className="card" style={{ padding: 12, display: 'flex', flexDirection: 'column', gap: 8 }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderBottom: '1px solid #e2e8f0', paddingBottom: 6 }}>
              <strong style={{ fontSize: 12 }}>1. ROOM &amp; PRESETS (MM)</strong>
              <div style={{ display: 'flex', gap: 8, fontSize: 11.5 }}>
                <button type="button" className="proj-title-btn" onClick={() => loadPreset('kalamiti')} style={{ padding: 0 }}>
                  Kalamiti 1928
                </button>
                <button type="button" className="proj-title-btn" onClick={() => loadPreset('vikram')} style={{ padding: 0 }}>
                  Vikram 1935
                </button>
                <button type="button" className="proj-title-btn" onClick={() => loadPreset('abba9ft')} style={{ padding: 0 }}>
                  15×20×9 ft
                </button>
              </div>
            </div>

            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr 1fr', gap: 6 }}>
              <label style={{ fontSize: 11 }}>
                <span style={{ color: '#64748b', display: 'block', marginBottom: 2 }}>Width X</span>
                <input className="inp" type="number" min={1200} step={10} value={roomX} onChange={(e) => setRoomX(Number(e.target.value) || 1200)} />
              </label>
              <label style={{ fontSize: 11 }}>
                <span style={{ color: '#64748b', display: 'block', marginBottom: 2 }}>Length Y</span>
                <input className="inp" type="number" min={1200} step={10} value={roomY} onChange={(e) => setRoomY(Number(e.target.value) || 1200)} />
              </label>
              <label style={{ fontSize: 11 }}>
                <span style={{ color: '#64748b', display: 'block', marginBottom: 2 }}>Room Ht H</span>
                <input className="inp" type="number" min={1500} step={10} value={roomH} onChange={(e) => setRoomH(Number(e.target.value) || 1500)} />
              </label>
            </div>

            {chosen && (
              <div className="font-mono" style={{ padding: '4px 8px', borderRadius: 5, background: '#f8fafc', border: '1px solid #cbd5e1', fontSize: 11, color: '#334155' }}>
                Total: <strong>{chosen.heightMm}</strong> (−40 Top) · Body: <strong>{chosen.bodyHeightMm}</strong> (−60 TR/TK) · {chosen.compartments} × {Math.round(chosen.compartmentPitchMm)} mm
              </div>
            )}

            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 6 }}>
              <label style={{ fontSize: 11 }}>
                <span style={{ color: '#64748b', display: 'block', marginBottom: 2 }}>Client Name</span>
                <input className="inp" type="text" value={clientName} onChange={(e) => setClientName(e.target.value)} />
              </label>
              <label style={{ fontSize: 11 }}>
                <span style={{ color: '#64748b', display: 'block', marginBottom: 2 }}>Drawing No</span>
                <input className="inp font-mono" type="text" value={dwgNo} onChange={(e) => setDwgNo(e.target.value)} />
              </label>
            </div>
          </div>

          {/* 2. Doors & Gap */}
          <div className="card" style={{ padding: 12, display: 'flex', flexDirection: 'column', gap: 8 }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderBottom: '1px solid #e2e8f0', paddingBottom: 6 }}>
              <strong style={{ fontSize: 12 }}>2. DOOR LOCATION &amp; GAP</strong>
              <button
                type="button"
                className="btn ghost xs"
                onClick={() => setDoors((d) => [...d, { wall: 'bottom', offset: 200, width: 900, swing: 'inward', gap: 150 }])}
              >
                + Add Door
              </button>
            </div>

            {doors.map((d, idx) => (
              <div key={idx} style={{ padding: 8, borderRadius: 6, background: '#f8fafc', border: '1px solid #e2e8f0', display: 'flex', flexDirection: 'column', gap: 6 }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: 11.5 }}>
                  <span>
                    <strong>Door {idx + 1}</strong>{' '}
                    <span className="font-mono" style={{ color: '#64748b' }}>(Clear: {getDoorClearDepth(d)} mm)</span>
                  </span>
                  <button
                    type="button"
                    className="btn ghost xs"
                    style={{ color: '#dc2626', padding: '0 6px' }}
                    onClick={() => setDoors((prev) => prev.filter((_, i) => i !== idx))}
                  >
                    ✕
                  </button>
                </div>
                <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 6 }}>
                  <label style={{ fontSize: 11 }}>
                    <span style={{ color: '#64748b', display: 'block', marginBottom: 2 }}>Wall</span>
                    <select
                      className="select-input compact"
                      value={d.wall}
                      onChange={(e) => setDoors((prev) => prev.map((x, i) => (i === idx ? { ...x, wall: e.target.value as DoorWall } : x)))}
                    >
                      <option value="left">Left Wall</option>
                      <option value="right">Right Wall</option>
                      <option value="top">Top Wall</option>
                      <option value="bottom">Bottom Wall</option>
                    </select>
                  </label>
                  <label style={{ fontSize: 11 }}>
                    <span style={{ color: '#64748b', display: 'block', marginBottom: 2 }}>Swing</span>
                    <select
                      className="select-input compact"
                      value={d.swing}
                      onChange={(e) => setDoors((prev) => prev.map((x, i) => (i === idx ? { ...x, swing: e.target.value as DoorSwing } : x)))}
                    >
                      <option value="inward">Inward</option>
                      <option value="double_inward">In (Double)</option>
                      <option value="outward">Outward</option>
                    </select>
                  </label>
                </div>
                <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr 1fr', gap: 6 }}>
                  <label style={{ fontSize: 11 }}>
                    <span style={{ color: '#64748b', display: 'block', marginBottom: 2 }}>Offset</span>
                    <input
                      className="inp font-mono"
                      type="number"
                      min={0}
                      step={50}
                      value={d.offset}
                      onChange={(e) => setDoors((prev) => prev.map((x, i) => (i === idx ? { ...x, offset: Math.max(0, Number(e.target.value) || 0) } : x)))}
                    />
                  </label>
                  <label style={{ fontSize: 11 }}>
                    <span style={{ color: '#64748b', display: 'block', marginBottom: 2 }}>Width</span>
                    <input
                      className="inp font-mono"
                      type="number"
                      min={500}
                      step={50}
                      value={d.width}
                      onChange={(e) => setDoors((prev) => prev.map((x, i) => (i === idx ? { ...x, width: Math.max(500, Number(e.target.value) || 900) } : x)))}
                    />
                  </label>
                  <label style={{ fontSize: 11 }}>
                    <span style={{ color: '#1d4ed8', fontWeight: 700, display: 'block', marginBottom: 2 }}>Gap (mm)</span>
                    <input
                      className="inp font-mono"
                      type="number"
                      min={0}
                      step={50}
                      value={d.gap}
                      style={{ borderColor: '#2563eb' }}
                      onChange={(e) => setDoors((prev) => prev.map((x, i) => (i === idx ? { ...x, gap: Math.max(0, Number(e.target.value) || 0) } : x)))}
                    />
                  </label>
                </div>
              </div>
            ))}

            {chosen && (
              <div
                style={{
                  padding: '6px 8px',
                  borderRadius: 6,
                  fontSize: 11.5,
                  fontWeight: 700,
                  background: chosen.clashes.length === 0 ? '#f0fdf4' : '#fef2f2',
                  color: chosen.clashes.length === 0 ? '#166534' : '#b91c1c',
                  border: `1px solid ${chosen.clashes.length === 0 ? '#86efac' : '#fecaca'}`,
                }}
              >
                {chosen.clashes.length === 0 ? '✓ All Doors Clear — Zero Interference with Units or Swing' : `⚠ ${chosen.clashes[0]}`}
              </div>
            )}
          </div>

          {/* 3. Bays & Individual Widths */}
          <div className="card" style={{ padding: 12, display: 'flex', flexDirection: 'column', gap: 8 }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderBottom: '1px solid #e2e8f0', paddingBottom: 6 }}>
              <strong style={{ fontSize: 12 }}>3. BAYS &amp; PER-BAY WIDTH (MM)</strong>
              <label style={{ fontSize: 11.5, display: 'inline-flex', alignItems: 'center', gap: 4, cursor: 'pointer' }}>
                <input type="checkbox" checked={autoBays} onChange={(e) => { setSelectedRankIdx(0); setAutoBays(e.target.checked) }} />
                Auto Optimize
              </label>
            </div>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: 11.5 }}>
              <div style={{ display: 'flex', gap: 8 }}>
                {[915, 1170, 750].map((v) => (
                  <label key={v} className="font-mono" style={{ display: 'inline-flex', alignItems: 'center', gap: 3, cursor: 'pointer' }}>
                    <input type="checkbox" checked={allowedBays.includes(v)} onChange={(e) => toggleAllowedBay(v, e.target.checked)} />
                    {v}
                  </label>
                ))}
              </div>
              <label style={{ display: 'inline-flex', alignItems: 'center', gap: 4 }}>
                <span style={{ color: '#64748b' }}>Count:</span>
                <input
                  className="inp font-mono"
                  type="number"
                  min={1}
                  max={10}
                  style={{ width: 48, textAlign: 'center', padding: '2px 4px' }}
                  value={chosen ? chosen.bayWidths.length : manualBayWidths.length}
                  onChange={(e) => {
                    setAutoBays(false)
                    const cnt = Math.max(1, Math.min(10, Number(e.target.value) || 3))
                    const cur = chosen ? chosen.bayWidths : manualBayWidths
                    setManualBayWidths(Array.from({ length: cnt }, (_, i) => cur[i] || 915))
                  }}
                />
              </label>
            </div>
            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr 1fr', gap: 6 }}>
              {(chosen ? chosen.bayWidths : manualBayWidths).map((bw, idx) => (
                <label key={idx} style={{ display: 'flex', alignItems: 'center', gap: 4, padding: '3px 6px', borderRadius: 5, background: '#f8fafc', border: '1px solid #cbd5e1', fontSize: 11 }}>
                  <span className="font-mono" style={{ color: '#64748b' }}>B{idx + 1}:</span>
                  <input
                    className="font-mono"
                    type="number"
                    min={500}
                    max={1500}
                    step={5}
                    value={bw}
                    style={{ width: '100%', border: 'none', background: 'transparent', fontWeight: 700, textAlign: 'right', outline: 'none', fontSize: 11.5 }}
                    onChange={(e) => {
                      const base = [...(chosen ? chosen.bayWidths : manualBayWidths)]
                      base[idx] = Math.max(500, Number(e.target.value) || 915)
                      setAutoBays(false)
                      setManualBayWidths(base)
                    }}
                  />
                </label>
              ))}
            </div>
          </div>

          {/* 4. Direction, Handle Side, Depths, Tracks */}
          <div className="card" style={{ padding: 12, display: 'flex', flexDirection: 'column', gap: 8 }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderBottom: '1px solid #e2e8f0', paddingBottom: 6 }}>
              <strong style={{ fontSize: 12 }}>4. DIRECTION, FACES &amp; TRACKS</strong>
              <label style={{ fontSize: 11.5, display: 'inline-flex', alignItems: 'center', gap: 4, cursor: 'pointer' }}>
                <input type="checkbox" checked={autoUnits} onChange={(e) => { setSelectedRankIdx(0); setAutoUnits(e.target.checked) }} />
                Auto Pack
              </label>
            </div>

            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr 1fr', gap: 6 }}>
              <label style={{ fontSize: 11 }}>
                <span style={{ color: '#64748b', display: 'block', marginBottom: 2 }}>Bay Direction</span>
                <select className="select-input compact" value={orientationPref} onChange={(e) => { setSelectedRankIdx(0); setOrientationPref(e.target.value as OrientationPref) }}>
                  <option value="auto">Auto (Best)</option>
                  <option value="horizontal">Horiz (L↔R)</option>
                  <option value="vertical">Vert (B↕T)</option>
                </select>
              </label>
              <label style={{ fontSize: 11 }}>
                <span style={{ color: '#64748b', display: 'block', marginBottom: 2 }}>Aisle Flip</span>
                <select className="select-input compact" value={aisleSidePref} onChange={(e) => { setSelectedRankIdx(0); setAisleSidePref(e.target.value as SidePref) }}>
                  <option value="auto">Auto</option>
                  <option value="start">Left / Bot</option>
                  <option value="end">Right / Top 180°</option>
                </select>
              </label>
              <label style={{ fontSize: 11 }}>
                <span style={{ color: '#64748b', display: 'block', marginBottom: 2 }}>Handle Side</span>
                <select className="select-input compact" value={handleSidePref} onChange={(e) => { setSelectedRankIdx(0); setHandleSidePref(e.target.value as SidePref) }}>
                  <option value="auto">Auto</option>
                  <option value="start">Bot / Left</option>
                  <option value="end">Top / Right</option>
                </select>
              </label>
            </div>

            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 6 }}>
              <label style={{ fontSize: 11 }}>
                <span style={{ color: '#1d4ed8', fontWeight: 700, display: 'block', marginBottom: 2 }}>Handle Space (mm)</span>
                <input className="inp font-mono" style={{ borderColor: '#2563eb' }} type="number" min={150} max={2000} step={50} value={handleGapMm} onChange={(e) => setHandleGapMm(Math.max(150, Number(e.target.value) || 500))} />
              </label>
              <label style={{ fontSize: 11 }}>
                <span style={{ color: '#64748b', display: 'block', marginBottom: 2 }}>Back Space (mm)</span>
                <input className="inp font-mono" type="number" min={100} max={1500} step={50} value={backGapMm} onChange={(e) => setBackGapMm(Math.max(100, Number(e.target.value) || 100))} />
              </label>
            </div>

            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 6 }}>
              <label style={{ fontSize: 11 }}>
                <span style={{ color: '#64748b', display: 'block', marginBottom: 2 }}>SFFU Depth</span>
                <select className="select-input compact font-mono" value={sffuDepth} onChange={(e) => { setSelectedRankIdx(0); setSffuDepth(Number(e.target.value)) }}>
                  <option value={330}>330 mm</option>
                  <option value={406}>406 mm</option>
                  <option value={475}>475 mm</option>
                </select>
              </label>
              <label style={{ fontSize: 11 }}>
                <span style={{ color: '#64748b', display: 'block', marginBottom: 2 }}>DFMU Depth</span>
                <select className="select-input compact font-mono" value={dfmuDepth} onChange={(e) => { setSelectedRankIdx(0); setDfmuDepth(Number(e.target.value)) }}>
                  <option value={610}>610 mm</option>
                  <option value={762}>762 mm</option>
                  <option value={900}>900 mm</option>
                </select>
              </label>
            </div>

            <div style={{ display: 'grid', gridTemplateColumns: '1.2fr 0.8fr 1fr', gap: 6 }}>
              <label style={{ fontSize: 11 }}>
                <span style={{ color: '#64748b', display: 'block', marginBottom: 2 }}>Aisle End Type</span>
                <select className="select-input compact" value={endUnitPref} onChange={(e) => { setSelectedRankIdx(0); setEndUnitPref(e.target.value as EndUnitPref) }}>
                  <option value="auto">Auto</option>
                  <option value="sfmu">With SFMU</option>
                  <option value="dfmu_door">DFMU-D (+30)</option>
                  <option value="dual_sffu">Dual SFFU</option>
                </select>
              </label>
              <label style={{ fontSize: 11 }}>
                <span style={{ color: '#64748b', display: 'block', marginBottom: 2 }}>DFMU Qty</span>
                <input
                  className="inp font-mono"
                  type="number"
                  min={0}
                  max={15}
                  value={autoUnits && chosen ? chosen.dfmuCount : manualDfmuQty}
                  onChange={(e) => {
                    setAutoUnits(false)
                    setManualDfmuQty(Math.max(0, Number(e.target.value) || 0))
                  }}
                />
              </label>
              <label style={{ fontSize: 11 }}>
                <span style={{ color: '#64748b', display: 'block', marginBottom: 2 }}>Compartments</span>
                <select
                  className="select-input compact font-mono"
                  value={compartmentsPref}
                  onChange={(e) => setCompartmentsPref(e.target.value === 'auto' ? 'auto' : Number(e.target.value))}
                >
                  <option value="auto">Auto (~400)</option>
                  {[4, 5, 6, 7, 8, 9].map((n) => (
                    <option key={n} value={n}>{n} Comp</option>
                  ))}
                </select>
              </label>
            </div>

            <div>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: 11, marginBottom: 4 }}>
                <span style={{ color: '#64748b' }}>Walking Aisle: <strong style={{ color: '#0f172a' }}>{walkingMm} mm</strong></span>
                <div style={{ display: 'flex', gap: 4 }}>
                  <button type="button" className="btn ghost xs font-mono" onClick={() => setWalkingMm(750)}>750</button>
                  <button type="button" className="btn ghost xs font-mono" onClick={() => setWalkingMm(900)}>900</button>
                </div>
              </div>
              <input type="range" min={650} max={1600} step={10} value={walkingMm} onChange={(e) => setWalkingMm(Number(e.target.value))} style={{ width: '100%' }} />
            </div>

            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 6, borderTop: '1px solid #e2e8f0', paddingTop: 6 }}>
              <label style={{ fontSize: 11 }}>
                <span style={{ color: '#64748b', display: 'block', marginBottom: 2 }}>Tracks ({trackGaps.join(' / ') || '400'})</span>
                <select className="select-input compact font-mono" value={trackCount} onChange={(e) => { setSelectedRankIdx(0); setTrackCount(Number(e.target.value)) }}>
                  <option value={2}>2 Tracks</option>
                  <option value={3}>3 Tracks</option>
                  <option value={4}>4 Tracks</option>
                </select>
              </label>
              <label style={{ fontSize: 11 }}>
                <span style={{ color: '#64748b', display: 'block', marginBottom: 2 }}>Side Offset (mm)</span>
                <input className="inp font-mono" type="number" min={150} max={900} step={10} value={trackSideOffset} onChange={(e) => setTrackSideOffset(Math.max(150, Number(e.target.value) || 400))} />
              </label>
            </div>
          </div>

          {/* 5. Ranked Utilization Options */}
          <div className="card" style={{ padding: 12, display: 'flex', flexDirection: 'column', gap: 6 }}>
            <strong style={{ fontSize: 12, borderBottom: '1px solid #e2e8f0', paddingBottom: 4 }}>RANKED UTILIZATION OPTIONS</strong>
            {rankedLayouts.slice(0, 5).map((opt, idx) => (
              <button
                key={idx}
                type="button"
                onClick={() => setSelectedRankIdx(idx)}
                style={{
                  textAlign: 'left',
                  padding: '6px 8px',
                  borderRadius: 6,
                  cursor: 'pointer',
                  border: idx === selectedRankIdx ? '1.5px solid #2563eb' : '1px solid #e2e8f0',
                  background: idx === selectedRankIdx ? '#eff6ff' : '#f8fafc',
                }}
              >
                <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: 11.5, fontWeight: 700 }}>
                  <span>#{idx + 1} {opt.optionTitle}</span>
                  <span className="font-mono" style={{ color: opt.clashes.length > 0 ? '#dc2626' : '#16a34a' }}>
                    {opt.clashes.length > 0 ? 'CLASH' : `${opt.approxFiles} Files`}
                  </span>
                </div>
                <div className="font-mono" style={{ fontSize: 11, color: '#64748b', marginTop: 2 }}>
                  {opt.totalFaces} Faces × {opt.bayWidths.length}B = {opt.bodies} Body · Aisle {opt.aisleWidthMm} mm
                </div>
              </button>
            ))}
          </div>

          {/* 6. Layers */}
          <div className="card" style={{ padding: 12, display: 'flex', flexDirection: 'column', gap: 6 }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderBottom: '1px solid #e2e8f0', paddingBottom: 4 }}>
              <strong style={{ fontSize: 12 }}>CAD LAYERS</strong>
              <button type="button" className="proj-title-btn" style={{ padding: 0, fontSize: 11 }} onClick={() => setHiddenLayers(new Set())}>
                All On
              </button>
            </div>
            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 4 }}>
              {parsed.layers.map((layer) => (
                <label key={layer} className="font-mono" style={{ display: 'flex', alignItems: 'center', gap: 5, fontSize: 11, padding: '2px 5px', border: '1px solid #e2e8f0', borderRadius: 4, cursor: 'pointer' }}>
                  <input
                    type="checkbox"
                    checked={!hiddenLayers.has(layer)}
                    onChange={(e) =>
                      setHiddenLayers((prev) => {
                        const next = new Set(prev)
                        if (e.target.checked) next.delete(layer)
                        else next.add(layer)
                        return next
                      })
                    }
                  />
                  <span style={{ overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{layer}</span>
                </label>
              ))}
            </div>
          </div>
        </div>
        )}

        {/* Right CAD Viewport */}
        <div className="card" style={{ padding: 10, display: 'flex', flexDirection: 'column', gap: 8 }}>
          <div style={{ display: 'flex', flexWrap: 'wrap', justifyContent: 'space-between', alignItems: 'center', gap: 8 }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: 6, flexWrap: 'wrap' }}>
              <span style={{ fontSize: 12, color: '#64748b', fontWeight: 600 }}>Camera:</span>
              {(
                [
                  ['full', 'Full Sheet'],
                  ['plan', 'Zoom: Plan'],
                  ['elev', 'Zoom: Elevation'],
                  ['table', 'Zoom: Table & Specs'],
                ] as Array<[CamMode, string]>
              ).map(([mode, label]) => (
                <button
                  key={mode}
                  type="button"
                  className={activeCamMode === mode ? 'btn primary xs' : 'btn ghost xs'}
                  onClick={() => applyCameraPreset(mode)}
                >
                  {label}
                </button>
              ))}
            </div>
            <span className="font-mono" style={{ fontSize: 11.5, color: '#475569' }}>
              {importedFileName
                ? `${importedFileName}: ${parsed.entities.length} entities`
                : chosen
                  ? `${chosen.roomWidthX}×${chosen.roomLengthY} · Bays ${chosen.bayWidths.join('+')} (${chosen.systemSpan}) · ${chosen.trackCount} Tracks`
                  : ''}
            </span>
          </div>

          <div style={{ height: 'calc(100vh - 205px)', minHeight: 560, width: '100%', borderRadius: 8, overflow: 'hidden', border: '1px solid #cbd5e1' }}>
            <canvas
              ref={canvasRef}
              style={{ width: '100%', height: '100%', display: 'block', cursor: 'grab' }}
              onMouseDown={(e) => {
                dragRef.current = { active: true, lastX: e.clientX, lastY: e.clientY }
              }}
              onMouseUp={() => {
                dragRef.current.active = false
              }}
              onMouseLeave={() => {
                dragRef.current.active = false
              }}
              onMouseMove={(e) => {
                if (!dragRef.current.active) return
                camRef.current.ox += e.clientX - dragRef.current.lastX
                camRef.current.oy += e.clientY - dragRef.current.lastY
                dragRef.current.lastX = e.clientX
                dragRef.current.lastY = e.clientY
                drawCanvas()
              }}
              onWheel={(e) => {
                e.preventDefault()
                const canvas = canvasRef.current
                if (!canvas) return
                const rect = canvas.getBoundingClientRect()
                const mx = e.clientX - rect.left
                const my = e.clientY - rect.top
                const factor = e.deltaY < 0 ? 1.15 : 0.87
                camRef.current.ox = mx - (mx - camRef.current.ox) * factor
                camRef.current.oy = my - (my - camRef.current.oy) * factor
                camRef.current.scale *= factor
                drawCanvas()
              }}
            />
          </div>
        </div>
      </div>
    </div>
  )
}
