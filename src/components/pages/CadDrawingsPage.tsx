import { Fragment, useEffect, useMemo, useState } from 'react'
import { api, Project, Session } from '../../lib/api'
import { SavedClient } from '../../lib/clientDirectory'
import {
  buildCopiedCadSnapshot,
  buildRevisedCadSnapshot,
  CadSystemState,
  getMergedCadDrawings,
  groupCadDrawingsIntoFolders,
  removeLocalSavedCad,
  SavedCadSnapshot,
  subscribeCadLocalChanges,
  upsertLocalSavedCad,
} from '../../lib/cadStorage'
import { Workbook } from '../../lib/engine'
import { timeAgo } from '../../lib/format'
import { useOrgSync } from '../../lib/orgSync'
import { buildOfficialQtnNo, parseRevision } from '../../lib/revision'
import { Icon, useUI } from '../ui'

interface Props {
  session: Session
  orgId: string
  wb?: Workbook | null
  projects: Project[]
  savedClients?: SavedClient[]
  remoteDrawings?: SavedCadSnapshot[]
  refreshSeq?: number
  onOpenDrawing: (cadId: string, qtnId?: string) => void
  onOpenProject: (projectId: string) => void
  onOpenNewBlankEditor: () => void
  onDrawingsChanged?: () => void
  onRefreshRemoteDrawings?: () => void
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
    aisleGapMode: 'auto',
    handleSidePref: 'auto',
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
  projects,
  savedClients = [],
  remoteDrawings = [],
  refreshSeq = 0,
  onOpenDrawing,
  onOpenProject,
  onOpenNewBlankEditor,
  onDrawingsChanged,
  onRefreshRemoteDrawings,
}: Props) {
  const { toast, confirm } = useUI()
  const [search, setSearch] = useState('')
  const [statusFilter, setStatusFilter] = useState<'all' | 'final' | 'draft'>('all')
  const [viewMode, setViewMode] = useState<'folders' | 'flat'>('folders')
  const [openFolders, setOpenFolders] = useState<Record<string, boolean>>({})
  const [localVersion, setLocalVersion] = useState(0)
  const [serverDrawings, setServerDrawings] = useState<SavedCadSnapshot[]>(() => remoteDrawings)

  useEffect(() => {
    setServerDrawings(remoteDrawings)
  }, [remoteDrawings])

  const refreshServerDrawings = () => {
    if (!session?.token || !orgId || orgId === 'default') return
    api.cadDrawingList(session.token, orgId, true)
      .then((rows) => {
        if (Array.isArray(rows) && rows.length > 0) {
          setServerDrawings(rows as SavedCadSnapshot[])
        }
      })
      .catch(() => {})
    onRefreshRemoteDrawings?.()
  }

  useEffect(() => {
    refreshServerDrawings()
  }, [orgId, session?.token]) // eslint-disable-line react-hooks/exhaustive-deps

  useEffect(() => {
    return subscribeCadLocalChanges(orgId, () => setLocalVersion((v) => v + 1))
  }, [orgId])

  useOrgSync(orgId, ['cad_drawings', 'projects', 'clients'], (changed) => {
    if (changed.includes('cad_drawings')) {
      refreshServerDrawings()
    }
    setLocalVersion((v) => v + 1)
  })

  // Create New CAD Drawing modal
  const [showCreateModal, setShowCreateModal] = useState(false)
  const [newDrawingName, setNewDrawingName] = useState('')
  const [newDrawingNo, setNewDrawingNo] = useState('')
  const [newDrawingNoTouched, setNewDrawingNoTouched] = useState(false)
  const [clientSearch, setClientSearch] = useState('')
  const [selectedClientId, setSelectedClientId] = useState('')
  const [selectedClientName, setSelectedClientName] = useState('')
  const [clientDropdownOpen, setClientDropdownOpen] = useState(false)

  // Revise Drawing modal
  const [reviseSnap, setReviseSnap] = useState<SavedCadSnapshot | null>(null)
  const [revDrawingName, setRevDrawingName] = useState('')
  const [revDwgNo, setRevDwgNo] = useState('')

  // Copy / Duplicate Drawing modal
  const [copySnap, setCopySnap] = useState<SavedCadSnapshot | null>(null)
  const [copyDrawingName, setCopyDrawingName] = useState('')
  const [copyDwgNo, setCopyDwgNo] = useState('')
  const [copyClientSearch, setCopyClientSearch] = useState('')
  const [copyClientId, setCopyClientId] = useState('')
  const [copyClientDropdownOpen, setCopyClientDropdownOpen] = useState(false)

  // Rename Draft modal
  const [renameSnap, setRenameSnap] = useState<SavedCadSnapshot | null>(null)
  const [renameInput, setRenameInput] = useState('')

  const drawings = useMemo(() => {
    void localVersion
    void refreshSeq
    return getMergedCadDrawings(orgId, projects, savedClients, serverDrawings)
  }, [orgId, projects, savedClients, serverDrawings, localVersion, refreshSeq])

  const filteredClients = useMemo(() => {
    const q = clientSearch.trim().toLowerCase()
    const list = q
      ? savedClients.filter((c) => c.name.toLowerCase().includes(q) || (c.gst || '').toLowerCase().includes(q) || (c.address || '').toLowerCase().includes(q))
      : savedClients
    return list.slice(0, 25)
  }, [savedClients, clientSearch])

  const filteredCopyClients = useMemo(() => {
    const q = copyClientSearch.trim().toLowerCase()
    const list = q
      ? savedClients.filter((c) => c.name.toLowerCase().includes(q) || (c.gst || '').toLowerCase().includes(q))
      : savedClients
    return list.slice(0, 25)
  }, [savedClients, copyClientSearch])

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

  const folders = useMemo(() => groupCadDrawingsIntoFolders(filteredDrawings), [filteredDrawings])

  const finalCount = useMemo(() => drawings.filter((d) => d.isFinal).length, [drawings])
  const draftCount = useMemo(() => drawings.filter((d) => !d.isFinal).length, [drawings])

  const persistSnapshotEverywhere = async (snap: SavedCadSnapshot) => {
    upsertLocalSavedCad(orgId, snap)
    setLocalVersion((v) => v + 1)
    onDrawingsChanged?.()
    if (session?.token && orgId && orgId !== 'default') {
      const saved = await api.cadDrawingUpsert(session.token, orgId, snap).catch(() => null)
      if (saved) {
        setServerDrawings((prev) => [saved as SavedCadSnapshot, ...prev.filter((x) => x.id !== snap.id)])
      }
    }
  }

  const openNewDrawingModal = () => {
    setNewDrawingName('')
    setNewDrawingNo('')
    setNewDrawingNoTouched(false)
    setClientSearch('')
    setSelectedClientId('')
    setSelectedClientName('')
    setClientDropdownOpen(false)
    setShowCreateModal(true)
  }

  const handleCreateDrawing = async () => {
    const dName = newDrawingName.trim()
    const cName = (selectedClientName || clientSearch).trim()
    const dNo = newDrawingNo.trim()
    if (!dName) {
      toast('Please enter a Drawing Name.', 'err')
      return
    }

    const systems: CadSystemState[] = [makeFreshCadSystem(0, 'System A')]
    const nowIso = new Date().toISOString()
    const snapId = `cad_${Date.now()}`
    const snap: SavedCadSnapshot = {
      id: snapId,
      orgId,
      title: dName,
      drawingName: dName,
      revision: parseRevision(dName).currentRev,
      clientId: selectedClientId || undefined,
      clientName: cName,
      dwgNo: dNo || buildOfficialQtnNo(dName),
      systemCount: systems.length,
      totalBodies: 0,
      systems,
      isFinal: false,
      savedAt: nowIso,
      savedBy: session.username,
    }

    await persistSnapshotEverywhere(snap)
    setShowCreateModal(false)
    toast(`Created CAD Drawing "${dName}"`)
    onOpenDrawing(snapId)
  }

  const openReviseModal = (d: SavedCadSnapshot) => {
    const baseLabel = d.drawingName || d.title || d.dwgNo || 'CAD Drawing'
    const info = parseRevision(baseLabel)
    const nextDwg = d.dwgNo && d.dwgNo.trim() ? parseRevision(d.dwgNo.trim()).nextName : buildOfficialQtnNo(info.nextName)
    setReviseSnap(d)
    setRevDrawingName(info.nextName)
    setRevDwgNo(nextDwg)
  }

  const handleConfirmRevise = async () => {
    if (!reviseSnap) return
    const nm = revDrawingName.trim()
    if (!nm) {
      toast('Revision Drawing Name cannot be empty.', 'err')
      return
    }
    const revised = buildRevisedCadSnapshot(reviseSnap, nm, session.username, revDwgNo)
    revised.orgId = orgId
    await persistSnapshotEverywhere(revised)
    setReviseSnap(null)
    toast(`Created Revision "${revised.drawingName}" (unlocked editable Draft)`)
    onOpenDrawing(revised.id)
  }

  const openCopyModal = (d: SavedCadSnapshot) => {
    const baseLabel = d.drawingName || d.title || d.dwgNo || 'CAD Drawing'
    setCopySnap(d)
    setCopyDrawingName(`${baseLabel} (Copy)`)
    setCopyDwgNo(d.dwgNo ? `${d.dwgNo}-COPY` : '')
    setCopyClientSearch(d.clientName || '')
    setCopyClientId(d.clientId || '')
    setCopyClientDropdownOpen(false)
  }

  const handleConfirmCopy = async () => {
    if (!copySnap) return
    const nm = copyDrawingName.trim()
    if (!nm) {
      toast('Copy Drawing Name cannot be empty.', 'err')
      return
    }
    const copied = buildCopiedCadSnapshot(copySnap, nm, session.username, {
      clientId: copyClientId || undefined,
      clientName: copyClientSearch.trim(),
      dwgNo: copyDwgNo.trim() || nm,
    })
    copied.orgId = orgId
    await persistSnapshotEverywhere(copied)
    setCopySnap(null)
    toast(`Created independent copy "${copied.drawingName}"`)
    onOpenDrawing(copied.id)
  }

  const handleConfirmRename = async () => {
    if (!renameSnap) return
    if (renameSnap.isFinal) {
      toast('Final Saved drawings cannot be renamed.', 'err')
      return
    }
    const nm = renameInput.trim()
    if (!nm) {
      toast('Drawing Name cannot be empty.', 'err')
      return
    }
    const updated: SavedCadSnapshot = {
      ...renameSnap,
      title: nm,
      drawingName: nm,
      revision: parseRevision(nm).currentRev,
      savedAt: new Date().toISOString(),
      savedBy: session.username,
    }
    await persistSnapshotEverywhere(updated)
    setRenameSnap(null)
    toast(`Renamed CAD Drawing to "${nm}"`)
  }

  const handleDeleteDraft = async (snap: SavedCadSnapshot) => {
    if (snap.isFinal) {
      toast('Final Saved drawings are permanently locked and cannot be deleted.', 'err')
      return
    }
    const ok = await confirm({
      title: `Delete CAD Drawing "${snap.drawingName || snap.title}"?`,
      body: 'This removes the saved draft drawing from your organisation CAD Drawings list.',
      confirmLabel: 'Delete Draft',
      danger: true,
    })
    if (!ok) return
    removeLocalSavedCad(orgId, snap.id)
    setServerDrawings((prev) => prev.filter((x) => x.id !== snap.id))
    setLocalVersion((v) => v + 1)
    onDrawingsChanged?.()
    if (session?.token && orgId && orgId !== 'default') {
      void api.cadDrawingDelete(session.token, orgId, snap.id).catch(() => {})
    }
    toast('CAD draft deleted.')
  }

  const toggleFolder = (folderId: string) => {
    setOpenFolders((prev) => ({ ...prev, [folderId]: !prev[folderId] }))
  }

  const renderDrawingRow = (d: SavedCadSnapshot, isChild = false) => {
    const mainName = d.drawingName || d.title || 'Untitled Drawing'
    const sysList = Array.isArray(d.systems) ? d.systems : []
    const sysNames = sysList.map((s) => s.systemName).filter(Boolean).join(', ')
    const showSeparateRef = Boolean(d.dwgNo) && d.dwgNo !== mainName && d.dwgNo !== d.qtnNo
    const revInfo = parseRevision(mainName)
    return (
      <tr key={d.id} className={isChild ? 'child-revision-row' : undefined}>
        <td style={isChild ? { paddingLeft: 32 } : undefined}>
          <div style={{ display: 'flex', flexDirection: 'column', gap: 3 }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: 6, flexWrap: 'wrap' }}>
              {isChild && <span className="tiny muted">↳</span>}
              <button
                type="button"
                className="proj-title-btn"
                onClick={() => onOpenDrawing(d.id, d.qtnId)}
                style={{ fontSize: isChild ? 13 : 13.5, fontWeight: 700 }}
              >
                {mainName}
              </button>
              <span className="chip xs font-mono" style={{ fontSize: 10, padding: '1px 5px', background: '#f1f5f9', color: '#475569' }}>
                Rev {revInfo.currentRev}
              </span>
            </div>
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
              {d.systemCount} Sys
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
          <div className="row-actions" style={{ justifyContent: 'flex-end', gap: 5, flexWrap: 'wrap' }}>
            <button
              type="button"
              className={d.isFinal ? 'btn ghost sm' : 'btn primary sm'}
              onClick={() => onOpenDrawing(d.id, d.qtnId)}
            >
              {d.isFinal ? 'View CAD' : 'Open CAD'}
            </button>
            <button
              type="button"
              className="btn ghost sm"
              title={`Create Revision ${revInfo.nextRev}`}
              onClick={() => openReviseModal(d)}
            >
              {Icon.refresh} Revise
            </button>
            <button
              type="button"
              className="icon-btn sm"
              title="Copy / Duplicate CAD Drawing"
              onClick={() => openCopyModal(d)}
            >
              {Icon.copy}
            </button>
            {!d.isFinal && (
              <button
                type="button"
                className="icon-btn sm"
                title="Rename Draft Drawing"
                onClick={() => {
                  setRenameSnap(d)
                  setRenameInput(d.drawingName || d.title || '')
                }}
              >
                {Icon.edit}
              </button>
            )}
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

        <div style={{ display: 'flex', gap: 8, alignItems: 'center', flexWrap: 'wrap' }}>
          <div className="view-toggle-pills" style={{ display: 'inline-flex', background: '#f1f5f9', borderRadius: 8, padding: 2 }}>
            <button
              type="button"
              className={`btn xs ${viewMode === 'folders' ? 'primary' : 'ghost'}`}
              style={{ fontSize: 11.5, padding: '4px 10px' }}
              onClick={() => setViewMode('folders')}
            >
              📁 Folders
            </button>
            <button
              type="button"
              className={`btn xs ${viewMode === 'flat' ? 'primary' : 'ghost'}`}
              style={{ fontSize: 11.5, padding: '4px 10px' }}
              onClick={() => setViewMode('flat')}
            >
              ☰ List
            </button>
          </div>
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
                : 'Create a new CAD drawing with a Client & Drawing Name first, revise revisions cleanly, and Final Save or generate a Quotation from it.'}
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
                {viewMode === 'folders'
                  ? folders.map((folder) => {
                      if (folder.totalCount === 1) {
                        return renderDrawingRow(folder.latestRevision, false)
                      }
                      const isOpen = Boolean(openFolders[folder.id])
                      const latest = folder.latestRevision
                      return (
                        <Fragment key={folder.id}>
                          <tr
                            className="folder-header-row"
                            onClick={() => toggleFolder(folder.id)}
                            style={{ cursor: 'pointer' }}
                          >
                            <td>
                              <div className="row gap" style={{ flexWrap: 'wrap' }}>
                                <button
                                  type="button"
                                  className="folder-toggle-btn"
                                  onClick={(e) => {
                                    e.stopPropagation()
                                    toggleFolder(folder.id)
                                  }}
                                >
                                  <span className="folder-icon">{Icon.folder}</span>
                                  <strong>{folder.folderName}</strong>
                                  <span style={{ color: 'var(--muted)', display: 'inline-flex' }}>
                                    {isOpen ? Icon.chevronDown : Icon.chevronRight}
                                  </span>
                                </button>
                                <span className="folder-count-badge">
                                  {folder.totalCount} Files ({folder.revisions.map((r) => parseRevision(r.drawingName || r.title || '').currentRev).join(', ')})
                                </span>
                              </div>
                            </td>
                            <td>
                              <strong style={{ fontSize: 12.5, color: '#0f172a' }}>
                                {latest.clientName || '—'}
                              </strong>
                            </td>
                            <td>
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
                                {latest.systemCount} Sys
                                {latest.totalBodies > 0 ? ` · ${latest.totalBodies} Body` : ''}
                              </span>
                            </td>
                            <td>
                              {latest.isFinal ? (
                                <span className="status-pill status-lost">🔒 Final</span>
                              ) : (
                                <span className="status-pill status-negotiating">📝 Draft</span>
                              )}
                            </td>
                            <td className="tiny muted">
                              <div style={{ fontWeight: 600, color: '#475569' }}>@{latest.savedBy}</div>
                              <div>{timeAgo(latest.savedAt)}</div>
                            </td>
                            <td className="r" onClick={(e) => e.stopPropagation()}>
                              <div className="row-actions" style={{ justifyContent: 'flex-end', gap: 5 }}>
                                <button
                                  type="button"
                                  className="btn primary sm"
                                  onClick={() => onOpenDrawing(latest.id, latest.qtnId)}
                                >
                                  Open Latest ({folder.latestRevChar})
                                </button>
                                <button
                                  type="button"
                                  className="btn ghost sm"
                                  title={`Revise to Rev ${folder.nextRevChar}`}
                                  onClick={() => openReviseModal(latest)}
                                >
                                  {Icon.refresh} Revise ({folder.nextRevChar})
                                </button>
                                <button
                                  type="button"
                                  className="icon-btn sm"
                                  title="Copy Latest CAD Drawing"
                                  onClick={() => openCopyModal(latest)}
                                >
                                  {Icon.copy}
                                </button>
                              </div>
                            </td>
                          </tr>
                          {isOpen && folder.revisions.map((rev) => renderDrawingRow(rev, true))}
                        </Fragment>
                      )
                    })
                  : filteredDrawings.map((d) => renderDrawingRow(d, false))}
              </tbody>
            </table>
          </div>
        )}
      </div>

      {/* Create New CAD Drawing Modal (matching Create Project flow) */}
      {showCreateModal && (
        <div className="overlay" onMouseDown={() => setShowCreateModal(false)}>
          <div className="dialog" role="dialog" aria-label="New CAD Drawing" onMouseDown={(e) => e.stopPropagation()} style={{ maxWidth: 500, width: '94vw' }}>
            <div className="dialog-header" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <div>
                <h3 style={{ margin: 0, fontSize: 16 }}>Create New CAD Drawing</h3>
                <span className="tiny muted">Immediately appears in CAD Drawings for your team</span>
              </div>
              <button type="button" className="btn ghost sm" onClick={() => setShowCreateModal(false)}>✕</button>
            </div>
            <div className="dialog-body" style={{ display: 'flex', flexDirection: 'column', gap: 10, padding: '10px 16px' }}>
              <label style={{ display: 'flex', flexDirection: 'column', gap: 4, fontSize: 12 }}>
                <span style={{ fontWeight: 600, color: '#334155' }}>Drawing Name *</span>
                <input
                  type="text"
                  className="cad-input"
                  placeholder="e.g. QTN NO 4200 or Acme Warehouse"
                  value={newDrawingName}
                  onChange={(e) => {
                    const v = e.target.value
                    setNewDrawingName(v)
                    if (!newDrawingNoTouched && v.trim()) {
                      setNewDrawingNo(buildOfficialQtnNo(v))
                    } else if (!newDrawingNoTouched && !v.trim()) {
                      setNewDrawingNo('')
                    }
                  }}
                  onKeyDown={(e) => e.key === 'Enter' && void handleCreateDrawing()}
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
                  onFocus={() => {
                    if (clientSearch.trim().length > 0) setClientDropdownOpen(true)
                  }}
                  onBlur={() => setTimeout(() => setClientDropdownOpen(false), 160)}
                  onChange={(e) => {
                    const val = e.target.value
                    setClientSearch(val)
                    setSelectedClientName(val)
                    setSelectedClientId('')
                    setClientDropdownOpen(val.trim().length > 0)
                  }}
                />
                {clientDropdownOpen && clientSearch.trim().length > 0 && filteredClients.length > 0 && (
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
                        onMouseDown={(e) => {
                          e.preventDefault()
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
                <span style={{ fontWeight: 600, color: '#334155' }}>Drawing No / Reference (Auto or Custom)</span>
                <input
                  type="text"
                  className="cad-input font-mono"
                  placeholder="e.g. MSSLP/26-27/MT-SL/4200"
                  value={newDrawingNo}
                  onChange={(e) => {
                    setNewDrawingNoTouched(true)
                    setNewDrawingNo(e.target.value)
                  }}
                />
              </label>
            </div>
            <div className="dialog-actions" style={{ padding: '8px 16px 14px', display: 'flex', justifyContent: 'flex-end', gap: 8 }}>
              <button type="button" className="btn ghost" onClick={() => setShowCreateModal(false)}>Cancel</button>
              <button type="button" className="btn primary" disabled={!newDrawingName.trim()} onClick={() => void handleCreateDrawing()}>
                Create &amp; Open CAD Studio
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Revise CAD Drawing Modal */}
      {reviseSnap && (
        <div className="overlay" onMouseDown={() => setReviseSnap(null)}>
          <div className="dialog" role="dialog" onMouseDown={(e) => e.stopPropagation()} style={{ maxWidth: 460, width: '94vw' }}>
            <div className="dialog-header">
              {Icon.refresh}
              <div>
                <h3 style={{ margin: 0 }}>Create Drawing Revision {parseRevision(reviseSnap.drawingName || reviseSnap.title || '').nextRev}</h3>
                <span className="tiny text-muted">From “{reviseSnap.drawingName || reviseSnap.title}”</span>
              </div>
            </div>
            <p className="tiny muted mt-2" style={{ lineHeight: 1.5 }}>
              Creates a new editable revision with all room walls, doors, pillars, bays, units &amp; notes intact. The original drawing remains untouched{reviseSnap.isFinal ? ' (and still locked)' : ''}.
            </p>
            <div className="form mt-3">
              <label>
                <span>Revision Drawing Name *</span>
                <input
                  type="text"
                  autoFocus
                  className="modal-input"
                  value={revDrawingName}
                  onChange={(e) => setRevDrawingName(e.target.value)}
                  onKeyDown={(e) => e.key === 'Enter' && void handleConfirmRevise()}
                />
              </label>
              <label>
                <span>Drawing No / Reference</span>
                <input
                  type="text"
                  className="modal-input font-mono"
                  value={revDwgNo}
                  onChange={(e) => setRevDwgNo(e.target.value)}
                />
              </label>
            </div>
            <div className="dialog-actions mt-4">
              <button type="button" className="btn ghost" onClick={() => setReviseSnap(null)}>Cancel</button>
              <button type="button" className="btn primary" disabled={!revDrawingName.trim()} onClick={() => void handleConfirmRevise()}>
                {Icon.refresh} Create Rev {parseRevision(reviseSnap.drawingName || reviseSnap.title || '').nextRev}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Copy / Duplicate CAD Drawing Modal */}
      {copySnap && (
        <div className="overlay" onMouseDown={() => setCopySnap(null)}>
          <div className="dialog" role="dialog" onMouseDown={(e) => e.stopPropagation()} style={{ maxWidth: 480, width: '94vw' }}>
            <div className="dialog-header">
              {Icon.copy}
              <div>
                <h3 style={{ margin: 0 }}>Copy CAD Drawing</h3>
                <span className="tiny text-muted">From “{copySnap.drawingName || copySnap.title}”</span>
              </div>
            </div>
            <p className="tiny muted mt-2" style={{ lineHeight: 1.5 }}>
              Creates an independent editable copy of all systems &amp; room details. Edits to the copy will not affect the original drawing.
            </p>
            <div className="form mt-3">
              <label>
                <span>New Drawing Name *</span>
                <input
                  type="text"
                  autoFocus
                  className="modal-input"
                  value={copyDrawingName}
                  onChange={(e) => setCopyDrawingName(e.target.value)}
                  onKeyDown={(e) => e.key === 'Enter' && void handleConfirmCopy()}
                />
              </label>
              <div style={{ position: 'relative' }}>
                <label>
                  <span>Client Name (Optional)</span>
                  <input
                    type="text"
                    className="modal-input"
                    placeholder="Keep or assign another client..."
                    value={copyClientSearch}
                    onFocus={() => setCopyClientDropdownOpen(true)}
                    onBlur={() => setTimeout(() => setCopyClientDropdownOpen(false), 160)}
                    onChange={(e) => {
                      setCopyClientSearch(e.target.value)
                      setCopyClientId('')
                      setCopyClientDropdownOpen(true)
                    }}
                  />
                </label>
                {copyClientDropdownOpen && filteredCopyClients.length > 0 && (
                  <div
                    style={{
                      position: 'absolute',
                      top: '100%',
                      left: 0,
                      right: 0,
                      zIndex: 30,
                      maxHeight: 160,
                      overflowY: 'auto',
                      background: '#ffffff',
                      border: '1px solid #cbd5e1',
                      borderRadius: 8,
                      boxShadow: '0 8px 20px rgba(15, 23, 42, 0.12)',
                      marginTop: 2,
                    }}
                  >
                    {filteredCopyClients.map((c) => (
                      <button
                        key={c.id}
                        type="button"
                        onMouseDown={(e) => {
                          e.preventDefault()
                          setCopyClientId(c.id)
                          setCopyClientSearch(c.name)
                          setCopyClientDropdownOpen(false)
                        }}
                        style={{
                          width: '100%',
                          textAlign: 'left',
                          padding: '6px 10px',
                          border: 'none',
                          borderBottom: '1px solid #f1f5f9',
                          background: '#ffffff',
                          cursor: 'pointer',
                          fontSize: 12,
                        }}
                      >
                        <strong>{c.name}</strong>
                      </button>
                    ))}
                  </div>
                )}
              </div>
              <label>
                <span>Drawing No / Reference</span>
                <input
                  type="text"
                  className="modal-input font-mono"
                  value={copyDwgNo}
                  onChange={(e) => setCopyDwgNo(e.target.value)}
                />
              </label>
            </div>
            <div className="dialog-actions mt-4">
              <button type="button" className="btn ghost" onClick={() => setCopySnap(null)}>Cancel</button>
              <button type="button" className="btn primary" disabled={!copyDrawingName.trim()} onClick={() => void handleConfirmCopy()}>
                {Icon.copy} Create Copy
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Rename Draft Modal */}
      {renameSnap && (
        <div className="overlay" onMouseDown={() => setRenameSnap(null)}>
          <div className="dialog" role="dialog" onMouseDown={(e) => e.stopPropagation()} style={{ maxWidth: 420 }}>
            <h3>Rename CAD Drawing</h3>
            <p className="tiny muted">Enter a new drawing title</p>
            <input
              type="text"
              autoFocus
              className="modal-input"
              value={renameInput}
              onChange={(e) => setRenameInput(e.target.value)}
              onKeyDown={(e) => e.key === 'Enter' && void handleConfirmRename()}
            />
            <div className="dialog-actions mt-4">
              <button type="button" className="btn ghost" onClick={() => setRenameSnap(null)}>Cancel</button>
              <button type="button" className="btn primary" disabled={!renameInput.trim()} onClick={() => void handleConfirmRename()}>
                Save Name
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  )
}
