import { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import { api, Project, Session } from '../../lib/api'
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
  extractQtnSpecsForCad,
  getDoorClearDepth,
  OrientationPref,
  parseDxfEntities,
  SidePref,
  solveCompactorCadLayouts,
} from '../../lib/cadLayoutEngine'
import { Workbook } from '../../lib/engine'
import { useUI } from '../ui'

interface Props {
  session: Session
  wb?: Workbook | null
  projects: Project[]
  currentProject: Project | null
  sidebarHidden?: boolean
  onToggleSidebar?: () => void
}

type CamMode = 'full' | 'plan' | 'elev' | 'table'

export function CadLayoutPage({ session, wb, projects, currentProject, sidebarHidden = false, onToggleSidebar }: Props) {
  const { toast } = useUI()
  const [controlsHidden, setControlsHidden] = useState(false)

  // Clean production defaults (starts in 0x0 Open-Floor mode with standard 3x915 bays)
  const [roomX, setRoomX] = useState(0)
  const [roomY, setRoomY] = useState(0)
  const [roomH, setRoomH] = useState(2240)
  const [clientName, setClientName] = useState('')
  const [dwgNo, setDwgNo] = useState('')

  const [doors, setDoors] = useState<DoorSpec[]>([])

  const [autoBays, setAutoBays] = useState(false)
  const [allowedBays, setAllowedBays] = useState<number[]>([915, 1170, 750])
  const [manualBayWidths, setManualBayWidths] = useState<number[]>([915, 915, 915])

  const [autoUnits, setAutoUnits] = useState(false)
  const [orientationPref, setOrientationPref] = useState<OrientationPref>('horizontal')
  const [aisleSidePref, setAisleSidePref] = useState<SidePref>('start')
  const [handleSidePref, setHandleSidePref] = useState<SidePref>('end')
  const [handleGapMm, setHandleGapMm] = useState(550)
  const [backGapMm, setBackGapMm] = useState(100)
  const [sffuDepth, setSffuDepth] = useState(330)
  const [dfmuDepth, setDfmuDepth] = useState(610)
  const [endUnitPref, setEndUnitPref] = useState<EndUnitPref>('sfmu')
  const [manualDfmuQty, setManualDfmuQty] = useState(3)
  const [compartmentsPref, setCompartmentsPref] = useState<'auto' | number>(5)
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
  const [loadedFullProj, setLoadedFullProj] = useState<Project | null>(currentProject)
  const [importSysIdx, setImportSysIdx] = useState<number>(0)
  const [loadingQtn, setLoadingQtn] = useState(false)

  const canvasRef = useRef<HTMLCanvasElement | null>(null)
  const fileInputRef = useRef<HTMLInputElement | null>(null)
  const camRef = useRef<{ scale: number; ox: number; oy: number }>({ scale: 0.08, ox: 40, oy: 590 })
  const dragRef = useRef<{ active: boolean; lastX: number; lastY: number }>({ active: false, lastX: 0, lastY: 0 })

  const hasRoom = roomX > 0 && roomY > 0

  const params = useMemo<CompactorCadParams>(
    () => ({
      roomX: Math.max(0, Number(roomX) || 0),
      roomY: Math.max(0, Number(roomY) || 0),
      roomH: Math.max(0, Number(roomH) || 0),
      doors,
      allowedBays: allowedBays.length > 0 ? allowedBays : [915],
      autoBays,
      manualBayWidths,
      autoUnits,
      orientationPref,
      aisleSidePref,
      handleSidePref,
      handleGapMm: Math.max(150, handleGapMm || 550),
      backGapMm: Math.max(100, backGapMm || 100),
      sffuDepth,
      dfmuDepth,
      endUnitPref,
      manualDfmuQty: Math.max(0, manualDfmuQty || 0),
      compartmentsPref,
      walkingMm: Math.max(600, walkingMm || 750),
      trackCount,
      trackSideOffset: Math.max(150, trackSideOffset || 400),
      clientName: clientName.trim() || 'CLIENT',
      dwgNo: dwgNo.trim() || 'MSSLP/26-27/CAD',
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
    const t = setTimeout(() => applyCameraPreset(activeCamMode), 180)
    return () => clearTimeout(t)
  }, [controlsHidden, sidebarHidden]) // eslint-disable-line react-hooks/exhaustive-deps

  useEffect(() => {
    drawCanvas()
  }, [drawCanvas])

  useEffect(() => {
    const onResize = () => applyCameraPreset(activeCamMode)
    window.addEventListener('resize', onResize)
    return () => window.removeEventListener('resize', onResize)
  }, [activeCamMode, applyCameraPreset])

  const resetDefaults = (openFloorOnly = false) => {
    setSelectedRankIdx(0)
    setRoomX(0)
    setRoomY(0)
    setDoors([])
    setAutoBays(false)
    setAutoUnits(false)
    setOrientationPref('horizontal')
    setAisleSidePref('start')
    setHandleSidePref('end')
    setHandleGapMm(550)
    setBackGapMm(100)
    if (!openFloorOnly) {
      setRoomH(2240)
      setClientName('')
      setDwgNo('')
      setManualBayWidths([915, 915, 915])
      setSffuDepth(330)
      setDfmuDepth(610)
      setEndUnitPref('sfmu')
      setManualDfmuQty(3)
      setCompartmentsPref(5)
      setWalkingMm(900)
      setTrackCount(2)
      setTrackSideOffset(400)
    }
  }

  const applyExtractedSpecs = (proj: Project, sysIdx: number) => {
    const specs = extractQtnSpecsForCad(proj, wb || null, sysIdx)
    setClientName(specs.clientName)
    setDwgNo(specs.dwgNo)
    setRoomH(specs.roomH)
    setCompartmentsPref(specs.compartments)
    setAutoBays(false)
    setManualBayWidths(specs.bayWidths)
    setAutoUnits(false)
    setDfmuDepth(specs.dfmuDepth)
    setSffuDepth(specs.sffuDepth)
    setManualDfmuQty(specs.dfmuQty)
    setEndUnitPref(specs.endUnitPref)
    setTrackCount(specs.trackCount)
    setSelectedRankIdx(0)
    toast(
      `Loaded ${specs.dwgNo}: ${specs.bayWidths.length} × ${specs.bayWidths[0]} mm bays, ${specs.systemHeightMm} mm H, ${specs.compartments} comp, DFMU=${specs.dfmuQty}`,
    )
  }

  const handleImportFromQtn = async (projId: string, sysIdx = 0) => {
    if (!projId) {
      toast('Select a quotation first.', 'err')
      return
    }
    setLoadingQtn(true)
    try {
      const existing =
        (currentProject?.id === projId ? currentProject : null) ||
        (loadedFullProj?.id === projId ? loadedFullProj : null)
      const hasInputs = Boolean(existing?.inputs && Object.keys(existing.inputs).length > 0)
      const fullProj = hasInputs && existing ? existing : await api.projectGet(session.token, projId)
      setLoadedFullProj(fullProj)
      setImportSysIdx(sysIdx)
      applyExtractedSpecs(fullProj, sysIdx)
    } catch (e) {
      toast(`Failed to load quotation: ${(e as Error).message}`, 'err')
    } finally {
      setLoadingQtn(false)
    }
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

  const loadedSystemsList = useMemo(() => {
    if (!loadedFullProj || loadedFullProj.id !== importQtnId) return []
    const syss = loadedFullProj.summary?.systems
    return Array.isArray(syss) && syss.length > 1
      ? syss.map((s: any, i: number) => ({ index: i, name: String(s?.name || `System ${String.fromCharCode(65 + i)}`) }))
      : []
  }, [loadedFullProj, importQtnId])

  const fieldLabelStyle = { fontSize: 11, minWidth: 0, display: 'flex', flexDirection: 'column', gap: 3 } as const
  const captionStyle = { color: '#475569', fontWeight: 600, fontSize: 11, whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' } as const

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 10 }}>
      {/* Top Action Toolbar */}
      <div
        className="card"
        style={{
          display: 'flex',
          flexWrap: 'wrap',
          alignItems: 'center',
          justifyContent: 'space-between',
          gap: 10,
          padding: '10px 14px',
          background: '#ffffff',
          border: '1px solid #e2e8f0',
          boxShadow: '0 1px 3px rgba(15, 23, 42, 0.05)',
        }}
      >
        <div style={{ display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}>
          {onToggleSidebar && (
            <button type="button" className="btn ghost sm" onClick={onToggleSidebar}>
              {sidebarHidden ? '☰ Menu' : '◀ Hide Menu'}
            </button>
          )}
          <button type="button" className="btn ghost sm" onClick={() => setControlsHidden((v) => !v)}>
            {controlsHidden ? '⚙ Show Inputs' : '◀ Hide Inputs'}
          </button>
          <div style={{ borderLeft: '1px solid #cbd5e1', paddingLeft: 10 }}>
            <div style={{ fontWeight: 700, fontSize: 14.5, color: '#0f172a', display: 'flex', alignItems: 'center', gap: 7 }}>
              <span>AutoCAD (.DXF) Studio</span>
              <span
                className="font-mono"
                style={{
                  fontSize: 10.5,
                  padding: '2px 8px',
                  borderRadius: 999,
                  background: hasRoom ? '#eff6ff' : '#f0fdf4',
                  color: hasRoom ? '#1d4ed8' : '#166534',
                  border: `1px solid ${hasRoom ? '#bfdbfe' : '#bbf7d0'}`,
                  fontWeight: 700,
                }}
              >
                {hasRoom ? `ROOM ${roomX} × ${roomY} MM` : 'OPEN FLOOR (NO ROOM)'}
              </span>
            </div>
            <div style={{ fontSize: 11.5, color: '#64748b' }}>
              Admin Only · Parametric Compactor Layout · Editable 1:1 mm `.DXF` Export
            </div>
          </div>
        </div>

        <div style={{ display: 'flex', flexWrap: 'wrap', alignItems: 'center', gap: 6 }}>
          {projects.length > 0 && (
            <div style={{ display: 'flex', alignItems: 'center', gap: 5, background: '#f8fafc', padding: '4px 7px', borderRadius: 8, border: '1px solid #cbd5e1' }}>
              <select
                className="cad-select"
                value={importQtnId}
                onChange={(e) => {
                  setImportQtnId(e.target.value)
                  setImportSysIdx(0)
                }}
                style={{ width: 205, height: 28, fontSize: 11.5 }}
                aria-label="Choose quotation to import specs"
              >
                <option value="">Select Quotation...</option>
                {projects.slice(0, 75).map((p) => (
                  <option key={p.id} value={p.id}>
                    {p.summary?.client_info?.qtn_no || p.name} ({p.summary?.client_info?.buyer_name || p.summary?.client_name || 'Client'})
                  </option>
                ))}
              </select>
              {loadedSystemsList.length > 1 && (
                <select
                  className="cad-select"
                  value={importSysIdx}
                  onChange={(e) => {
                    const idx = Number(e.target.value) || 0
                    setImportSysIdx(idx)
                    if (loadedFullProj) applyExtractedSpecs(loadedFullProj, idx)
                  }}
                  style={{ width: 105, height: 28, fontSize: 11.5 }}
                  aria-label="Select system within quotation"
                >
                  {loadedSystemsList.map((s) => (
                    <option key={s.index} value={s.index}>
                      {s.name}
                    </option>
                  ))}
                </select>
              )}
              <button
                type="button"
                className="btn ghost xs"
                disabled={!importQtnId || loadingQtn}
                onClick={() => handleImportFromQtn(importQtnId, 0)}
                style={{ whiteSpace: 'nowrap', height: 28 }}
              >
                {loadingQtn ? 'Loading…' : '⬇ Load QTN'}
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
            {darkCad ? '☀ Paper White' : '☾ AutoCAD Dark'}
          </button>
          <button type="button" className="btn primary sm" onClick={handleDownloadDxf}>
            ⬇ Download .DXF
          </button>
        </div>
      </div>

      {/* Main Split Workspace */}
      <div
        style={{
          display: 'grid',
          gridTemplateColumns: controlsHidden ? '1fr' : 'minmax(330px, 385px) minmax(0, 1fr)',
          gap: 12,
          alignItems: 'start',
        }}
      >
        {!controlsHidden && (
          <div style={{ display: 'flex', flexDirection: 'column', gap: 10, maxHeight: 'calc(100vh - 150px)', overflowY: 'auto', paddingRight: 4 }}>
            {/* 1. Room / Floor Size & Height */}
            <div className="card" style={{ padding: 12, display: 'flex', flexDirection: 'column', gap: 9 }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderBottom: '1px solid #e2e8f0', paddingBottom: 6 }}>
                <strong style={{ fontSize: 12, letterSpacing: '0.02em', color: '#0f172a' }}>1. ROOM &amp; PROJECT DETAILS (MM)</strong>
                <div style={{ display: 'flex', gap: 5 }}>
                  <button
                    type="button"
                    className="btn ghost xs"
                    style={{
                      fontSize: 10.5,
                      padding: '2px 7px',
                      borderRadius: 6,
                      borderColor: !hasRoom ? '#16a34a' : '#cbd5e1',
                      background: !hasRoom ? '#f0fdf4' : '#fff',
                      color: !hasRoom ? '#166534' : '#475569',
                      fontWeight: 600,
                    }}
                    onClick={() => resetDefaults(true)}
                  >
                    Open Floor (0×0)
                  </button>
                  <button type="button" className="btn ghost xs" style={{ fontSize: 10.5, padding: '2px 7px', borderRadius: 6 }} onClick={() => resetDefaults(false)}>
                    Reset
                  </button>
                </div>
              </div>

              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(3, minmax(0, 1fr))', gap: 8 }}>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Room Width X</span>
                  <input className="cad-input font-mono" type="number" min={0} step={10} placeholder="0 = None" value={roomX} onChange={(e) => setRoomX(Math.max(0, Number(e.target.value) || 0))} />
                </label>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Room Length Y</span>
                  <input className="cad-input font-mono" type="number" min={0} step={10} placeholder="0 = None" value={roomY} onChange={(e) => setRoomY(Math.max(0, Number(e.target.value) || 0))} />
                </label>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Room Height H</span>
                  <input className="cad-input font-mono" type="number" min={0} step={10} value={roomH} onChange={(e) => setRoomH(Math.max(0, Number(e.target.value) || 0))} />
                </label>
              </div>

              {chosen && (
                <div className="font-mono" style={{ padding: '6px 9px', borderRadius: 6, background: '#f8fafc', border: '1px solid #e2e8f0', fontSize: 11, color: '#334155', lineHeight: 1.45 }}>
                  Total H: <strong>{chosen.heightMm}</strong> (−40 Top) · Body: <strong>{chosen.bodyHeightMm}</strong> (−60 TR/TK) ·{' '}
                  <strong>{chosen.compartments} × {Math.round(chosen.compartmentPitchMm)} mm</strong>
                  {!hasRoom && (
                    <div style={{ color: '#166534', marginTop: 2 }}>
                      Min Floor Required: <strong>{chosen.roomWidthX} × {chosen.roomLengthY} mm</strong>
                    </div>
                  )}
                </div>
              )}

              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(2, minmax(0, 1fr))', gap: 8 }}>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Client Name</span>
                  <input className="cad-input" type="text" placeholder="Enter client name" value={clientName} onChange={(e) => setClientName(e.target.value)} />
                </label>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Drawing / QTN No</span>
                  <input className="cad-input font-mono" type="text" placeholder="e.g. QTN-101" value={dwgNo} onChange={(e) => setDwgNo(e.target.value)} />
                </label>
              </div>
            </div>

            {/* 2. Doors & Gap (Active when Room > 0) */}
            {hasRoom ? (
              <div className="card" style={{ padding: 12, display: 'flex', flexDirection: 'column', gap: 8 }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderBottom: '1px solid #e2e8f0', paddingBottom: 6 }}>
                  <strong style={{ fontSize: 12, color: '#0f172a' }}>2. DOOR LOCATION &amp; GAP</strong>
                  <button
                    type="button"
                    className="btn ghost xs"
                    onClick={() => setDoors((d) => [...d, { wall: 'left', offset: 0, width: 900, swing: 'inward', gap: 150 }])}
                  >
                    + Add Door
                  </button>
                </div>

                {doors.length === 0 ? (
                  <div className="tiny muted" style={{ padding: '4px 0' }}>
                    No doors added yet. Click <strong>+ Add Door</strong> to define door position &amp; clearance gap.
                  </div>
                ) : (
                  doors.map((d, idx) => (
                    <div key={idx} style={{ padding: 8, borderRadius: 7, background: '#f8fafc', border: '1px solid #e2e8f0', display: 'flex', flexDirection: 'column', gap: 7 }}>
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
                      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(2, minmax(0, 1fr))', gap: 8 }}>
                        <label style={fieldLabelStyle}>
                          <span style={captionStyle}>Wall</span>
                          <select
                            className="cad-select"
                            value={d.wall}
                            onChange={(e) => setDoors((prev) => prev.map((x, i) => (i === idx ? { ...x, wall: e.target.value as DoorWall } : x)))}
                          >
                            <option value="left">Left Wall</option>
                            <option value="right">Right Wall</option>
                            <option value="top">Top Wall</option>
                            <option value="bottom">Bottom Wall</option>
                          </select>
                        </label>
                        <label style={fieldLabelStyle}>
                          <span style={captionStyle}>Swing</span>
                          <select
                            className="cad-select"
                            value={d.swing}
                            onChange={(e) => setDoors((prev) => prev.map((x, i) => (i === idx ? { ...x, swing: e.target.value as DoorSwing } : x)))}
                          >
                            <option value="inward">Inward</option>
                            <option value="double_inward">In (Double)</option>
                            <option value="outward">Outward</option>
                          </select>
                        </label>
                      </div>
                      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(3, minmax(0, 1fr))', gap: 8 }}>
                        <label style={fieldLabelStyle}>
                          <span style={captionStyle}>Offset</span>
                          <input
                            className="cad-input font-mono"
                            type="number"
                            min={0}
                            step={50}
                            value={d.offset}
                            onChange={(e) => setDoors((prev) => prev.map((x, i) => (i === idx ? { ...x, offset: Math.max(0, Number(e.target.value) || 0) } : x)))}
                          />
                        </label>
                        <label style={fieldLabelStyle}>
                          <span style={captionStyle}>Width</span>
                          <input
                            className="cad-input font-mono"
                            type="number"
                            min={500}
                            step={50}
                            value={d.width}
                            onChange={(e) => setDoors((prev) => prev.map((x, i) => (i === idx ? { ...x, width: Math.max(500, Number(e.target.value) || 900) } : x)))}
                          />
                        </label>
                        <label style={fieldLabelStyle}>
                          <span style={{ ...captionStyle, color: '#1d4ed8' }}>Gap (mm)</span>
                          <input
                            className="cad-input font-mono"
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
                  ))
                )}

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
                    {chosen.clashes.length === 0 ? '✓ All Doors Clear — Zero Interference' : `⚠ ${chosen.clashes[0]}`}
                  </div>
                )}
              </div>
            ) : (
              <div className="card" style={{ padding: '9px 12px', background: '#f0fdf4', borderColor: '#bbf7d0', fontSize: 11.5, color: '#166534', lineHeight: 1.4 }}>
                <strong>Open-Floor Mode (0×0 Room):</strong> No room walls or doors drawn. Enter <strong>Room Width X &amp; Length Y</strong> above whenever room dimensions are available.
              </div>
            )}

            {/* 3. Bays & Individual Widths */}
            <div className="card" style={{ padding: 12, display: 'flex', flexDirection: 'column', gap: 9 }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderBottom: '1px solid #e2e8f0', paddingBottom: 6 }}>
                <strong style={{ fontSize: 12, color: '#0f172a' }}>3. BAYS &amp; PER-BAY WIDTH (MM)</strong>
                <label style={{ fontSize: 11.5, display: 'inline-flex', alignItems: 'center', gap: 4, cursor: 'pointer', color: hasRoom ? '#0f172a' : '#94a3b8' }}>
                  <input type="checkbox" checked={autoBays && hasRoom} disabled={!hasRoom} onChange={(e) => { setSelectedRankIdx(0); setAutoBays(e.target.checked) }} />
                  Auto Optimize
                </label>
              </div>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: 11.5, gap: 8 }}>
                <div style={{ display: 'flex', gap: 8 }}>
                  {[915, 1170, 750].map((v) => (
                    <label key={v} className="font-mono" style={{ display: 'inline-flex', alignItems: 'center', gap: 3, cursor: 'pointer' }}>
                      <input type="checkbox" checked={allowedBays.includes(v)} onChange={(e) => toggleAllowedBay(v, e.target.checked)} />
                      {v}
                    </label>
                  ))}
                </div>
                <label style={{ display: 'inline-flex', alignItems: 'center', gap: 6 }}>
                  <span style={{ color: '#475569', fontWeight: 600 }}>Bays:</span>
                  <input
                    className="cad-input font-mono"
                    type="number"
                    min={1}
                    max={10}
                    style={{ width: 58, textAlign: 'center' }}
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
              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(3, minmax(0, 1fr))', gap: 8 }}>
                {(chosen ? chosen.bayWidths : manualBayWidths).map((bw, idx) => (
                  <label key={idx} style={fieldLabelStyle}>
                    <span style={{ ...captionStyle, fontFamily: 'monospace' }}>Bay {idx + 1}</span>
                    <input
                      className="cad-input font-mono"
                      type="number"
                      min={500}
                      max={1500}
                      step={5}
                      value={bw}
                      style={{ fontWeight: 700, textAlign: 'center' }}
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
            <div className="card" style={{ padding: 12, display: 'flex', flexDirection: 'column', gap: 9 }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderBottom: '1px solid #e2e8f0', paddingBottom: 6 }}>
                <strong style={{ fontSize: 12, color: '#0f172a' }}>4. DIRECTION, FACES &amp; TRACKS</strong>
                <label style={{ fontSize: 11.5, display: 'inline-flex', alignItems: 'center', gap: 4, cursor: 'pointer', color: hasRoom ? '#0f172a' : '#94a3b8' }}>
                  <input type="checkbox" checked={autoUnits && hasRoom} disabled={!hasRoom} onChange={(e) => { setSelectedRankIdx(0); setAutoUnits(e.target.checked) }} />
                  Auto Pack
                </label>
              </div>

              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(3, minmax(0, 1fr))', gap: 8 }}>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Bay Direction</span>
                  <select className="cad-select" value={orientationPref} onChange={(e) => { setSelectedRankIdx(0); setOrientationPref(e.target.value as OrientationPref) }}>
                    <option value="auto">Auto</option>
                    <option value="horizontal">Horiz (L↔R)</option>
                    <option value="vertical">Vert (B↕T)</option>
                  </select>
                </label>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Aisle Flip</span>
                  <select className="cad-select" value={aisleSidePref} onChange={(e) => { setSelectedRankIdx(0); setAisleSidePref(e.target.value as SidePref) }}>
                    <option value="auto">Auto</option>
                    <option value="start">Left / Bot</option>
                    <option value="end">Right / Top 180°</option>
                  </select>
                </label>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Handle Side</span>
                  <select className="cad-select" value={handleSidePref} onChange={(e) => { setSelectedRankIdx(0); setHandleSidePref(e.target.value as SidePref) }}>
                    <option value="auto">Auto</option>
                    <option value="start">Bot / Left</option>
                    <option value="end">Top / Right</option>
                  </select>
                </label>
              </div>

              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(2, minmax(0, 1fr))', gap: 8 }}>
                <label style={fieldLabelStyle}>
                  <span style={{ ...captionStyle, color: '#1d4ed8' }}>Handle Space (mm)</span>
                  <input className="cad-input font-mono" style={{ borderColor: '#2563eb' }} type="number" min={150} max={2000} step={50} value={handleGapMm} onChange={(e) => setHandleGapMm(Math.max(150, Number(e.target.value) || 550))} />
                </label>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Back Space (mm)</span>
                  <input className="cad-input font-mono" type="number" min={100} max={1500} step={50} value={backGapMm} onChange={(e) => setBackGapMm(Math.max(100, Number(e.target.value) || 100))} />
                </label>
              </div>

              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(2, minmax(0, 1fr))', gap: 8 }}>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>SFFU Depth</span>
                  <select className="cad-select font-mono" value={sffuDepth} onChange={(e) => { setSelectedRankIdx(0); setSffuDepth(Number(e.target.value)) }}>
                    <option value={330}>330 mm</option>
                    <option value={406}>406 mm</option>
                    <option value={475}>475 mm</option>
                  </select>
                </label>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>DFMU Depth</span>
                  <select className="cad-select font-mono" value={dfmuDepth} onChange={(e) => { setSelectedRankIdx(0); setDfmuDepth(Number(e.target.value)) }}>
                    <option value={610}>610 mm</option>
                    <option value={762}>762 mm</option>
                    <option value={900}>900 mm</option>
                  </select>
                </label>
              </div>

              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(3, minmax(0, 1fr))', gap: 8 }}>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Aisle End</span>
                  <select className="cad-select" value={endUnitPref} onChange={(e) => { setSelectedRankIdx(0); setEndUnitPref(e.target.value as EndUnitPref) }}>
                    <option value="auto">Auto</option>
                    <option value="sfmu">SFMU</option>
                    <option value="dfmu_door">DFMU-D</option>
                    <option value="dual_sffu">Dual SFFU</option>
                  </select>
                </label>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>DFMU Qty</span>
                  <input
                    className="cad-input font-mono"
                    type="number"
                    min={0}
                    max={15}
                    value={autoUnits && hasRoom && chosen ? chosen.dfmuCount : manualDfmuQty}
                    onChange={(e) => {
                      setAutoUnits(false)
                      setManualDfmuQty(Math.max(0, Number(e.target.value) || 0))
                    }}
                  />
                </label>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Compartments</span>
                  <select
                    className="cad-select font-mono"
                    value={compartmentsPref}
                    onChange={(e) => setCompartmentsPref(e.target.value === 'auto' ? 'auto' : Number(e.target.value))}
                  >
                    <option value="auto">Auto</option>
                    {[4, 5, 6, 7, 8, 9].map((n) => (
                      <option key={n} value={n}>{n} Comp</option>
                    ))}
                  </select>
                </label>
              </div>

              <div>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', fontSize: 11, marginBottom: 4 }}>
                  <span style={{ color: '#475569', fontWeight: 600 }}>Walking Aisle: <strong style={{ color: '#0f172a' }}>{walkingMm} mm</strong></span>
                  <div style={{ display: 'flex', gap: 4 }}>
                    <button type="button" className="btn ghost xs font-mono" onClick={() => setWalkingMm(750)}>750</button>
                    <button type="button" className="btn ghost xs font-mono" onClick={() => setWalkingMm(900)}>900</button>
                  </div>
                </div>
                <input type="range" min={650} max={1600} step={10} value={walkingMm} onChange={(e) => setWalkingMm(Number(e.target.value))} style={{ width: '100%' }} />
              </div>

              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(2, minmax(0, 1fr))', gap: 8, borderTop: '1px solid #e2e8f0', paddingTop: 8 }}>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Tracks ({trackGaps.join(' / ') || '400'})</span>
                  <select className="cad-select font-mono" value={trackCount} onChange={(e) => { setSelectedRankIdx(0); setTrackCount(Number(e.target.value)) }}>
                    <option value={2}>2 Tracks</option>
                    <option value={3}>3 Tracks</option>
                    <option value={4}>4 Tracks</option>
                  </select>
                </label>
                <label style={fieldLabelStyle}>
                  <span style={captionStyle}>Side Offset (mm)</span>
                  <input className="cad-input font-mono" type="number" min={150} max={900} step={10} value={trackSideOffset} onChange={(e) => setTrackSideOffset(Math.max(150, Number(e.target.value) || 400))} />
                </label>
              </div>
            </div>

            {/* 5. Ranked Utilization Options */}
            <div className="card" style={{ padding: 12, display: 'flex', flexDirection: 'column', gap: 6 }}>
              <strong style={{ fontSize: 12, borderBottom: '1px solid #e2e8f0', paddingBottom: 4, color: '#0f172a' }}>LAYOUT VARIATIONS</strong>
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

            {/* 6. CAD Layers */}
            <div className="card" style={{ padding: 12, display: 'flex', flexDirection: 'column', gap: 6 }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', borderBottom: '1px solid #e2e8f0', paddingBottom: 4 }}>
                <strong style={{ fontSize: 12, color: '#0f172a' }}>CAD LAYERS</strong>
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

            {chosen && (
              <div style={{ display: 'flex', alignItems: 'center', gap: 6, flexWrap: 'wrap', fontSize: 11.5 }}>
                <span className="chip sm font-mono" style={{ background: '#eff6ff', color: '#1e40af', fontWeight: 700 }}>
                  {chosen.bayWidths.length}B ({chosen.systemSpan} mm)
                </span>
                <span className="chip sm font-mono" style={{ background: '#f0fdf4', color: '#166534', fontWeight: 700 }}>
                  {chosen.bodies} Body · {chosen.approxFiles} Files
                </span>
                <span className="chip sm font-mono" style={{ background: '#f8fafc', color: '#334155', border: '1px solid #cbd5e1' }}>
                  H {chosen.heightMm} ({chosen.compartments}×{Math.round(chosen.compartmentPitchMm)})
                </span>
                <span className="tiny muted">Scroll to Zoom · Drag to Pan</span>
              </div>
            )}
          </div>

          <div
            style={{
              height: 'calc(100vh - 195px)',
              minHeight: 560,
              width: '100%',
              borderRadius: 10,
              overflow: 'hidden',
              border: `1px solid ${darkCad ? '#1e293b' : '#cbd5e1'}`,
              boxShadow: 'inset 0 0 0 1px rgba(255,255,255,0.04)',
            }}
          >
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
          {importedFileName && (
            <div className="tiny muted font-mono">
              Viewing imported file: {importedFileName} ({parsed.entities.length} entities)
            </div>
          )}
        </div>
      </div>
    </div>
  )
}
