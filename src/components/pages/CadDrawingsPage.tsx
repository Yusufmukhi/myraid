import { useMemo, useState } from 'react'
import { Project, Session } from '../../lib/api'
import { SavedClient } from '../../lib/clientDirectory'
import {
  extractQtnSpecsForCad,
} from '../../lib/cadLayoutEngine'
import {
  CadSystemState,
  getMergedCadDrawings,
  loadLocalSavedCad,
  saveLocalSavedCad,
  SavedCadSnapshot,
} from '../../lib/cadStorage'
import { Workbook } from '../../lib/engine'
import { timeAgo } from '../../lib/format'
import { Icon, useUI } from '../ui'

interface Props {
  session: Session
  orgId: string
  wb?: Workbook | null
  projects: Project[]
  savedClients?: SavedClient[]
  refreshSeq?: number
  onOpenDrawing: (cadId: string, qtnId?: string) => void
  onOpenProject: (projectId: string) => void
  onOpenNewBlankEditor: () => void
  onDrawingsChanged?: () => void
}

function makeFreshCadSystem(index = 0, name?: string): CadSystemState {
  return {
    systemName: name || `System ${String.fromCharCode(65 + index)}`,
    roomX: '',
    roomY: '',
    roomH: '',
    systemHeightMm: '2200',
    topClearMm: '40',
    baseTrackMm: '160',
    totalWidthInput: '2745',
    doors: [],
    autoBays: false,
    allowedBays: [1170, 915, 750],
    manualBayWidths: ['915', '915', '915'],
    autoUnits: false,
    includeStartSffu: true,
    orientationPref: 'horizontal',
    aisleSidePref: 'start',
    handleSidePref: 'end',
    handleDepthMm: '200',
    handleGapMm: '600',
    backGapMm: '100',
    sffuDepth: '330',
    dfmuDepth: '610',
    sfmuDepth: '475',
    endUnitPref: 'sfmu',
    manualDfmuQty: '3',
    compartmentsPref: '5',
    walkingMm: '900',
    trackCount: '2',
    trackSideOffset: '400',
    selectedRankIdx: 0,
  }
}

export function CadDrawingsPage({
  session,
  orgId,
  wb,
  projects,
  savedClients = [],
  refreshSeq = 0,
  onOpenDrawing,
  onOpenProject,
  onOpenNewBlankEditor,
  onDrawingsChanged,
}: Props) {
  const { toast, confirm } = useUI()
  const [search, setSearch] = useState('')
  const [statusFilter, setStatusFilter] = useState<'all' | 'final' | 'draft'>('all')
  const [localVersion, setLocalVersion] = useState(0)

  const [showCreateModal, setShowCreateModal] = useState(false)
  const [newDrawingName, setNewDrawingName] = useState('')
  const [newDrawingNo, setNewDrawingNo] = useState('')
  const [clientSearch, setClientSearch] = useState('')
  const [selectedClientId, setSelectedClientId] = useState('')
  const [selectedClientName, setSelectedClientName] = useState('')
  const [clientDropdownOpen, setClientDropdownOpen] = useState(false)
  const [sourceQtnId, setSourceQtnId] = useState('')

  const drawings = useMemo(() => {
    void localVersion
    void refreshSeq
    return getMergedCadDrawings(orgId, projects, savedClients)
  }, [orgId, projects, savedClients, localVersion, refreshSeq])

  const filteredClients = useMemo(() => {
    const q = clientSearch.trim().toLowerCase()
    if (!q) return savedClients.slice(0, 25)
    return savedClients
      .filter((c) => c.name.toLowerCase().includes(q) || (c.gst || '').toLowerCase().includes(q))
      .slice(0, 25)
  }, [savedClients, clientSearch])

  const filteredDrawings = useMemo(() => {
    const q = search.trim().toLowerCase()
    return drawings.filter((d) => {
      if (statusFilter === 'final' && !d.isFinal) return false
      if (statusFilter === 'draft' && d.isFinal) return false
      if (!q) return true
      return (
        (d.drawingName || d.title || '').toLowerCase().includes(q) ||
        (d.dwgNo || '').toLowerCase().includes(q) ||
        (d.clientName || '').toLowerCase().includes(q) ||
        (d.qtnNo || '').toLowerCase().includes(q)
      )
    })
  }, [drawings, search, statusFilter])

  const finalCount = useMemo(() => drawings.filter((d) => d.isFinal).length, [drawings])
  const draftCount = useMemo(() => drawings.filter((d) => !d.isFinal).length, [drawings])

  const openNewDrawingModal = () => {
    setNewDrawingName('')
    setNewDrawingNo('')
    setClientSearch('')
    setSelectedClientId('')
    setSelectedClientName('')
    setSourceQtnId('')
    setClientDropdownOpen(false)
    setShowCreateModal(true)
  }

  const handleCreateDrawing = () => {
    const dName = newDrawingName.trim()
    const cName = (selectedClientName || clientSearch).trim()
    const dNo = newDrawingNo.trim()
    if (!dName) {
      toast('Please enter a Drawing Name.', 'err')
      return
    }

    let systems: CadSystemState[] = [makeFreshCadSystem(0, 'System A')]
    let resolvedClient = cName
    let resolvedDwgNo = dNo
    let linkedQtnId: string | undefined
    let linkedQtnNo: string | undefined

    if (sourceQtnId) {
      const srcProj = projects.find((p) => p.id === sourceQtnId)
      if (srcProj) {
        const rawSysList: any[] = Array.isArray(srcProj.summary?.systems) ? srcProj.summary.systems : []
        const count = Math.max(1, rawSysList.length)
        systems = []
        for (let i = 0; i < count; i++) {
          const specs = extractQtnSpecsForCad(srcProj, wb || null, i, cName)
          if (i === 0 && !resolvedClient && specs.clientName) resolvedClient = specs.clientName
          if (i === 0 && !resolvedDwgNo && specs.dwgNo) resolvedDwgNo = specs.dwgNo
          systems.push({
            ...makeFreshCadSystem(i, String(rawSysList[i]?.name || `System ${String.fromCharCode(65 + i)}`)),
            systemHeightMm: specs.hasExplicitHeight ? String(specs.systemHeightMm) : '',
            totalWidthInput: specs.hasExplicitBays && specs.totalWidthMm > 0 ? String(specs.totalWidthMm) : '',
            manualBayWidths: specs.hasExplicitBays ? specs.bayWidths.map(String) : ['915', '915', '915'],
            includeStartSffu: specs.includeStartSffu,
            sffuDepth: specs.hasExplicitSffuDepth ? String(specs.sffuDepth) : '',
            dfmuDepth: specs.hasExplicitDfmuDepth ? String(specs.dfmuDepth) : '',
            sfmuDepth: specs.hasExplicitSfmuDepth ? String(specs.sfmuDepth) : '',
            endUnitPref: specs.endUnitPref,
            manualDfmuQty: specs.hasExplicitDfmuQty ? String(specs.dfmuQty) : '',
            compartmentsPref: specs.hasExplicitCompartments ? String(specs.compartments) : '',
            trackCount: specs.hasExplicitTracks ? String(specs.trackCount) : '',
          })
        }
        linkedQtnId = srcProj.id
        linkedQtnNo = srcProj.summary?.client_info?.qtn_no || srcProj.name
      }
    }

    const nowIso = new Date().toISOString()
    const snapId = linkedQtnId ? `qtn_${linkedQtnId}` : `cad_${Date.now()}`
    const snap: SavedCadSnapshot = {
      id: snapId,
      title: dName,
      drawingName: dName,
      qtnId: linkedQtnId,
      qtnNo: linkedQtnNo,
      clientId: selectedClientId || undefined,
      clientName: resolvedClient,
      dwgNo: resolvedDwgNo || dName,
      systemCount: systems.length,
      totalBodies: 0,
      systems,
      isFinal: false,
      savedAt: nowIso,
      savedBy: session.username,
    }

    const cur = loadLocalSavedCad(orgId).filter((s) => s.id !== snapId)
    saveLocalSavedCad(orgId, [snap, ...cur])
    setLocalVersion((v) => v + 1)
    onDrawingsChanged?.()
    setShowCreateModal(false)
    onOpenDrawing(snapId, linkedQtnId)
  }

  const handleDeleteDraft = async (snap: SavedCadSnapshot) => {
    if (snap.isFinal) {
      toast('Final Saved drawings are permanently locked and cannot be deleted.', 'err')
      return
    }
    const ok = await confirm({
      title: `Delete CAD Drawing "${snap.drawingName || snap.title}"?`,
      body: 'This removes the saved draft drawing from this device.',
      confirmLabel: 'Delete Draft',
      danger: true,
    })
    if (!ok) return
    const next = loadLocalSavedCad(orgId).filter((s) => s.id !== snap.id)
    saveLocalSavedCad(orgId, next)
    setLocalVersion((v) => v + 1)
    onDrawingsChanged?.()
    toast('CAD draft deleted.')
  }

  return (
    <div className="projects-page minimal-projects-page">
      {/* Header */}
      <div className="row between" style={{ flexWrap: 'wrap', gap: 10, alignItems: 'center' }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: 10, flexWrap: 'wrap' }}>
          <h2 style={{ fontSize: '16px', fontWeight: 700, margin: 0, color: '#0f172a' }}>
            CAD Drawings
          </h2>
          <span
            className="font-mono"
            style={{
              fontSize: 11,
              fontWeight: 700,
              padding: '3px 9px',
              borderRadius: 999,
              background: '#f8fafc',
              color: '#334155',
              border: '1px solid #e2e8f0',
            }}
          >
            {drawings.length} Total · {finalCount} Final · {draftCount} Draft
          </span>
        </div>

        <div style={{ display: 'flex', gap: 8, alignItems: 'center' }}>
          <button
            type="button"
            className="btn ghost sm"
            onClick={onOpenNewBlankEditor}
            style={{ height: 32, padding: '0 10px', fontSize: 12 }}
          >
            Open Blank CAD Studio
          </button>
          <button
            type="button"
            className="btn primary sm"
            onClick={openNewDrawingModal}
            style={{ height: 32, padding: '0 12px', fontSize: 12.5 }}
          >
            {Icon.plus} New CAD Drawing
          </button>
        </div>
      </div>

      {/* Slim Toolbar matching Projects & Estimates */}
      <div className="card minimal-toolbar-card">
        <div className="minimal-toolbar-row" style={{ justifyContent: 'space-between' }}>
          <div className="search-wrap minimal-search-wrap" style={{ maxWidth: 440 }}>
            <span className="search-icon">{Icon.search}</span>
            <input
              type="text"
              className="search-input"
              placeholder="Search drawing name, QTN, client, or ref..."
              value={search}
              onChange={(e) => setSearch(e.target.value)}
            />
            {search && (
              <button
                type="button"
                className="icon-btn xs"
                onClick={() => setSearch('')}
                title="Clear search"
                style={{ fontSize: 12, color: '#64748b' }}
              >
                ✕
              </button>
            )}
          </div>

          <div className="status-tabs">
            {(
              [
                ['all', `All (${drawings.length})`],
                ['final', `🔒 Final (${finalCount})`],
                ['draft', `📝 Drafts (${draftCount})`],
              ] as const
            ).map(([id, label]) => (
              <button
                key={id}
                type="button"
                className={`status-tab ${statusFilter === id ? 'active' : ''}`}
                onClick={() => setStatusFilter(id)}
              >
                {label}
              </button>
            ))}
          </div>
        </div>
      </div>

      {/* Drawings Table */}
      <div className="card table-card">
        {filteredDrawings.length === 0 ? (
          <div style={{ padding: '44px 20px', textAlign: 'center', color: '#64748b' }}>
            <div style={{ fontSize: 14, fontWeight: 700, color: '#0f172a', marginBottom: 4 }}>
              No CAD Drawings Found
            </div>
            <div className="tiny muted" style={{ marginBottom: 14 }}>
              {search || statusFilter !== 'all'
                ? 'Try clearing your search or switching status filter.'
                : 'Create a new CAD drawing with a Client & Drawing Name first, then Final Save and generate a Quotation from it.'}
            </div>
            <button type="button" className="btn primary sm" onClick={openNewDrawingModal}>
              {Icon.plus} New CAD Drawing
            </button>
          </div>
        ) : (
          <div className="table-scroll-wrap">
            <table className="tbl full-table">
              <thead>
                <tr>
                  <th>Drawing Name &amp; Ref</th>
                  <th>Client Name</th>
                  <th>Systems / Specs</th>
                  <th>Status</th>
                  <th>Updated</th>
                  <th className="r">Actions</th>
                </tr>
              </thead>
              <tbody>
                {filteredDrawings.map((d) => {
                  const mainName = d.drawingName || d.title || 'Untitled Drawing'
                  const sysNames = d.systems.map((s) => s.systemName).filter(Boolean).join(', ')
                  const showSeparateRef =
                    Boolean(d.dwgNo) && d.dwgNo !== mainName && d.dwgNo !== d.qtnNo
                  return (
                    <tr key={d.id}>
                      <td>
                        <div style={{ display: 'flex', flexDirection: 'column', gap: 3 }}>
                          <button
                            type="button"
                            className="proj-title-btn"
                            onClick={() => onOpenDrawing(d.id, d.qtnId)}
                            style={{ fontSize: 13.5, fontWeight: 700 }}
                          >
                            {mainName}
                          </button>
                          {(d.qtnId || showSeparateRef) && (
                            <div style={{ display: 'flex', alignItems: 'center', gap: 6, flexWrap: 'wrap' }}>
                              {d.qtnId && (
                                <button
                                  type="button"
                                  className="font-mono"
                                  onClick={() => onOpenProject(d.qtnId!)}
                                  title="Open Quotation in Calculator"
                                  style={{
                                    border: '1px solid #99f6e4',
                                    background: '#f0fdfa',
                                    color: '#0f766e',
                                    borderRadius: 5,
                                    padding: '1px 7px',
                                    fontSize: 11,
                                    fontWeight: 700,
                                    cursor: 'pointer',
                                  }}
                                >
                                  QTN: {d.qtnNo || 'Open'} ↗
                                </button>
                              )}
                              {showSeparateRef && (
                                <span className="tiny font-mono muted">
                                  Ref: {d.dwgNo}
                                </span>
                              )}
                            </div>
                          )}
                        </div>
                      </td>
                      <td>
                        <strong style={{ fontSize: 12.5, color: '#0f172a' }}>
                          {d.clientName || '—'}
                        </strong>
                      </td>
                      <td>
                        <div style={{ display: 'flex', alignItems: 'center', gap: 6, flexWrap: 'wrap' }}>
                          <span
                            className="font-mono"
                            style={{
                              fontSize: 11,
                              fontWeight: 700,
                              padding: '1px 7px',
                              borderRadius: 5,
                              background: '#eff6ff',
                              color: '#1e40af',
                              border: '1px solid #dbeafe',
                            }}
                          >
                            {d.systemCount} {d.systemCount === 1 ? 'Sys' : 'Sys'}
                            {d.totalBodies > 0 ? ` · ${d.totalBodies} Body` : ''}
                          </span>
                          {sysNames && (
                            <span
                              className="tiny muted"
                              style={{ maxWidth: 200, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}
                              title={sysNames}
                            >
                              {sysNames}
                            </span>
                          )}
                        </div>
                      </td>
                      <td>
                        {d.isFinal ? (
                          <span className="status-pill status-lost">
                            🔒 Final
                          </span>
                        ) : (
                          <span className="status-pill status-negotiating">
                            📝 Draft
                          </span>
                        )}
                      </td>
                      <td className="tiny muted">
                        <div style={{ fontWeight: 600, color: '#475569' }}>@{d.savedBy}</div>
                        <div>{timeAgo(d.savedAt)}</div>
                      </td>
                      <td className="r">
                        <div className="row-actions" style={{ justifyContent: 'flex-end', gap: 6 }}>
                          <button
                            type="button"
                            className={d.isFinal ? 'btn ghost sm' : 'btn primary sm'}
                            onClick={() => onOpenDrawing(d.id, d.qtnId)}
                          >
                            {d.isFinal ? 'View CAD' : 'Open CAD'}
                          </button>
                          {!d.isFinal && (
                            <button
                              type="button"
                              className="icon-btn sm del"
                              title="Delete Draft Drawing"
                              onClick={() => void handleDeleteDraft(d)}
                            >
                              {Icon.trash}
                            </button>
                          )}
                        </div>
                      </td>
                    </tr>
                  )
                })}
              </tbody>
            </table>
          </div>
        )}
      </div>

      {/* Create New CAD Drawing Modal (with Client Name Picker) */}
      {showCreateModal && (
        <div className="overlay" onMouseDown={() => setShowCreateModal(false)}>
          <div className="dialog" role="dialog" aria-label="New CAD Drawing" onMouseDown={(e) => e.stopPropagation()} style={{ maxWidth: 500, width: '94vw' }}>
            <div className="dialog-header" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <div>
                <h3 style={{ margin: 0, fontSize: 16 }}>Create New CAD Drawing</h3>
                <span className="tiny muted">Design your layout first, then Final Save &amp; create a Quotation from it</span>
              </div>
              <button type="button" className="btn ghost sm" onClick={() => setShowCreateModal(false)}>✕</button>
            </div>
            <div className="dialog-body" style={{ display: 'flex', flexDirection: 'column', gap: 10, padding: '10px 16px' }}>
              <label style={{ display: 'flex', flexDirection: 'column', gap: 4, fontSize: 12 }}>
                <span style={{ fontWeight: 600, color: '#334155' }}>Drawing Name *</span>
                <input
                  type="text"
                  className="cad-input"
                  placeholder="e.g. Acme Warehouse Basement Compactor"
                  value={newDrawingName}
                  onChange={(e) => setNewDrawingName(e.target.value)}
                  autoFocus
                />
              </label>

              <div style={{ position: 'relative', display: 'flex', flexDirection: 'column', gap: 4, fontSize: 12 }}>
                <span style={{ fontWeight: 600, color: '#334155' }}>Client Name (Directory or New)</span>
                <input
                  type="text"
                  className="cad-input"
                  placeholder="Search saved client or type client name..."
                  value={clientSearch}
                  onFocus={() => setClientDropdownOpen(true)}
                  onChange={(e) => {
                    setClientSearch(e.target.value)
                    setSelectedClientName(e.target.value)
                    setSelectedClientId('')
                    setClientDropdownOpen(true)
                  }}
                />
                {clientDropdownOpen && filteredClients.length > 0 && (
                  <div
                    style={{
                      position: 'absolute',
                      top: '100%',
                      left: 0,
                      right: 0,
                      zIndex: 30,
                      maxHeight: 180,
                      overflowY: 'auto',
                      background: '#ffffff',
                      border: '1px solid #cbd5e1',
                      borderRadius: 8,
                      boxShadow: '0 8px 20px rgba(15, 23, 42, 0.12)',
                      marginTop: 3,
                    }}
                  >
                    {filteredClients.map((c) => (
                      <button
                        key={c.id}
                        type="button"
                        onClick={() => {
                          setSelectedClientId(c.id)
                          setSelectedClientName(c.name)
                          setClientSearch(c.name)
                          setClientDropdownOpen(false)
                        }}
                        style={{
                          width: '100%',
                          textAlign: 'left',
                          padding: '7px 10px',
                          border: 'none',
                          borderBottom: '1px solid #f1f5f9',
                          background: selectedClientId === c.id ? '#eff6ff' : '#ffffff',
                          cursor: 'pointer',
                          fontSize: 12,
                        }}
                      >
                        <strong>{c.name}</strong>
                        {c.gst ? <span className="tiny muted font-mono" style={{ marginLeft: 8 }}>{c.gst}</span> : null}
                      </button>
                    ))}
                  </div>
                )}
              </div>

              <label style={{ display: 'flex', flexDirection: 'column', gap: 4, fontSize: 12 }}>
                <span style={{ fontWeight: 600, color: '#334155' }}>Drawing No / Reference (Optional)</span>
                <input
                  type="text"
                  className="cad-input font-mono"
                  placeholder="e.g. MSSLP/26-27/DWG-001"
                  value={newDrawingNo}
                  onChange={(e) => setNewDrawingNo(e.target.value)}
                />
              </label>

              {projects.length > 0 && (
                <label style={{ display: 'flex', flexDirection: 'column', gap: 4, fontSize: 12 }}>
                  <span style={{ fontWeight: 600, color: '#334155' }}>Start From Existing Quotation (Optional)</span>
                  <select
                    className="cad-select"
                    value={sourceQtnId}
                    onChange={(e) => setSourceQtnId(e.target.value)}
                  >
                    <option value="">Blank Editable CAD Drawing</option>
                    {projects.slice(0, 60).map((p) => (
                      <option key={p.id} value={p.id}>
                        {p.summary?.client_info?.qtn_no || p.name}
                        {p.summary?.client_info?.buyer_name ? ` (${p.summary.client_info.buyer_name})` : ''}
                      </option>
                    ))}
                  </select>
                </label>
              )}
            </div>
            <div className="dialog-actions" style={{ padding: '8px 16px 14px', display: 'flex', justifyContent: 'flex-end', gap: 8 }}>
              <button type="button" className="btn ghost" onClick={() => setShowCreateModal(false)}>Cancel</button>
              <button type="button" className="btn primary" onClick={handleCreateDrawing}>
                Create &amp; Open CAD Studio
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  )
}
