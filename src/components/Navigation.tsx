import { Org } from '../lib/api'
import { Icon } from './ui'

export type NavTab = 'dashboard' | 'projects' | 'shared_projects' | 'calendar' | 'clients' | 'client_relations' | 'calculator' | 'details' | 'approvals' | 'settings' | 'members' | 'activity' | 'business' | 'staff_analytics' | 'order_analytics' | 'order_pipeline' | 'cad_drawings' | 'cad_studio'

interface Props {
  currentTab: NavTab
  onSelectTab: (tab: NavTab) => void
  org: Org
  currentProjectName?: string | null
  currentCadName?: string | null
  cadDirty?: boolean
  projectCount?: number
  cadCount?: number
  sharedCount?: number
  clientCount?: number
  activeOrdersCount?: number
  hasUnsavedChanges?: boolean
  pendingApprovalsCount?: number
  onOpenCreateModal?: () => void
}

export function Navigation({
  currentTab,
  onSelectTab,
  org,
  currentProjectName,
  currentCadName,
  cadDirty,
  projectCount,
  cadCount,
  sharedCount,
  clientCount,
  activeOrdersCount,
  hasUnsavedChanges,
  pendingApprovalsCount,
  onOpenCreateModal,
}: Props) {
  const role = org?.role || 'member'
  const isAdminOrOwner = role === 'owner' || role === 'admin'
  const isOffice = role === 'office'
  const isFloorOperator = role === 'viewer' || role === 'floor_operator'
  const displayRole = isFloorOperator ? 'PRODUCTION' : role.toUpperCase()

  if (isFloorOperator) {
    return (
      <nav className="nav-sidebar">
        <div className="nav-org-pill">
          <strong className="nav-org-name">
            {!org?.name || /^apollo(\s+storage\s+systems?)?$/i.test(org.name.trim()) ? 'Myriad Storage Systems' : org.name}
          </strong>
          <span className="nav-org-role">{displayRole}</span>
        </div>

        <div className="nav-group">
          <span className="nav-heading">Floor Production</span>
          <button
            className={`nav-item ${currentTab === 'order_pipeline' ? 'active' : ''}`}
            onClick={() => onSelectTab('order_pipeline')}
            title="Manufacturing Production: Tasks, Shearing Size, Hold & Cancel"
          >
            <span className="nav-icon">{Icon.folder}</span>
            <span className="nav-text">Production</span>
            {typeof activeOrdersCount === 'number' && activeOrdersCount > 0 && (
              <span
                className="nav-badge"
                style={{
                  background: '#b45309',
                  color: '#fff',
                  borderRadius: '10px',
                  padding: '1px 6px',
                  fontSize: '11px',
                  fontWeight: 800,
                }}
              >
                {activeOrdersCount}
              </span>
            )}
          </button>
        </div>
      </nav>
    )
  }

  if (isOffice) {
    return (
      <nav className="nav-sidebar">
        <div className="nav-org-pill">
          <strong className="nav-org-name">
            {!org?.name || /^apollo(\s+storage\s+systems?)?$/i.test(org.name.trim()) ? 'Myriad Storage Systems' : org.name}
          </strong>
          <span className="nav-org-role">{displayRole}</span>
        </div>

        <div className="nav-group">
          <span className="nav-heading">Office Portal</span>
          <button
            className={`nav-item ${currentTab === 'order_pipeline' ? 'active' : ''}`}
            onClick={() => onSelectTab('order_pipeline')}
            title="Manage Order Pipeline: Manufacturing & Ready, Dispatched, PI/PO, Bill No & Payment Balance"
          >
            <span className="nav-icon">{Icon.folder}</span>
            <span className="nav-text">Order Pipeline</span>
            {typeof activeOrdersCount === 'number' && activeOrdersCount > 0 && (
              <span
                className="nav-badge"
                style={{
                  background: '#0f766e',
                  color: '#fff',
                  borderRadius: '10px',
                  padding: '1px 6px',
                  fontSize: '11px',
                  fontWeight: 800,
                }}
              >
                {activeOrdersCount}
              </span>
            )}
          </button>
        </div>
      </nav>
    )
  }

  return (
    <nav className="nav-sidebar">
      <div className="nav-org-pill">
        <strong className="nav-org-name">
          {!org?.name || /^apollo(\s+storage\s+systems?)?$/i.test(org.name.trim()) ? 'Myriad Storage Systems' : org.name}
        </strong>
        <span className="nav-org-role">{displayRole}</span>
      </div>

      <div className="nav-group">
        <span className="nav-heading">Workspace</span>
        <button
          className={`nav-item ${currentTab === 'dashboard' ? 'active' : ''}`}
          onClick={() => onSelectTab('dashboard')}
        >
          <span className="nav-icon">{Icon.dashboard}</span>
          <span className="nav-text">Dashboard</span>
        </button>

        <button
          className={`nav-item ${currentTab === 'projects' ? 'active' : ''}`}
          onClick={() => onSelectTab('projects')}
        >
          <span className="nav-icon">{Icon.folder}</span>
          <span className="nav-text">{isAdminOrOwner ? 'Projects & Estimates' : 'My Quotations'}</span>
          {typeof projectCount === 'number' && <span className="nav-badge">{projectCount}</span>}
        </button>

        {isAdminOrOwner ? (
          <button
            className={`nav-item ${currentTab === 'cad_drawings' ? 'active' : ''}`}
            onClick={() => onSelectTab('cad_drawings')}
            title="View, create, and manage AutoCAD (.DXF) compactor drawings by client"
          >
            <span className="nav-icon">{Icon.grid}</span>
            <span className="nav-text">CAD Drawings</span>
            {typeof cadCount === 'number' && <span className="nav-badge">{cadCount}</span>}
          </button>
        ) : null}

        {!isAdminOrOwner && (
          <button
            className={`nav-item ${currentTab === 'shared_projects' ? 'active' : ''}`}
            onClick={() => onSelectTab('shared_projects')}
          >
            <span className="nav-icon">{Icon.users}</span>
            <span className="nav-text">Shared Quotations</span>
            {typeof sharedCount === 'number' && (
              <span className="nav-badge">
                {sharedCount}
              </span>
            )}
          </button>
        )}

        <button
          className={`nav-item ${currentTab === 'clients' ? 'active' : ''}`}
          onClick={() => onSelectTab('clients')}
          title="Manage client directory, addresses, and GST numbers"
        >
          <span className="nav-icon">{Icon.building}</span>
          <span className="nav-text">Client Directory</span>
          {typeof clientCount === 'number' && <span className="nav-badge">{clientCount}</span>}
        </button>

        <button
          className={`nav-item ${currentTab === 'client_relations' ? 'active' : ''}`}
          onClick={() => onSelectTab('client_relations')}
          title="View client accounts, quotation assignments, and staff relationship matrix"
        >
          <span className="nav-icon">{Icon.users}</span>
          <span className="nav-text">Client &amp; Staff Relations</span>
        </button>

        <button
          className={`nav-item ${currentTab === 'calendar' ? 'active' : ''}`}
          onClick={() => onSelectTab('calendar')}
          title="View interactive calendar with follow-up reminders, quotations, and activity events"
        >
          <span className="nav-icon">{Icon.clock}</span>
          <span className="nav-text">Calendar</span>
        </button>

        <button
          className={`nav-item ${currentTab === 'order_pipeline' ? 'active' : ''}`}
          onClick={() => onSelectTab('order_pipeline')}
          title={isAdminOrOwner ? 'Manage Pending Orders, Manufacturing Floor Checklists, Ready status, Dispatch, Fitters & Transporters' : 'View and update Order Pipeline for your own or shared orders'}
        >
          <span className="nav-icon">{Icon.folder}</span>
          <span className="nav-text">Order Pipeline</span>
          {typeof activeOrdersCount === 'number' && activeOrdersCount > 0 && (
            <span
              className="nav-badge"
              style={{
                background: '#0f766e',
                color: '#fff',
                borderRadius: '10px',
                padding: '1px 6px',
                fontSize: '11px',
                fontWeight: 800,
              }}
            >
              {activeOrdersCount}
            </span>
          )}
        </button>
      </div>

      <div className="nav-group">
        <span className="nav-heading">Active Project</span>
        <button
          className={`nav-item ${currentTab === 'calculator' ? 'active' : ''}`}
          onClick={() => {
            onSelectTab('calculator')
            if (!currentProjectName && onOpenCreateModal) {
              onOpenCreateModal()
            }
          }}
        >
          <span className="nav-icon">{Icon.calc}</span>
          <div className="nav-stacked">
            <span className="nav-text">Calculator</span>
            <span className="nav-subtext">
              {currentProjectName || '+ Create Project'}
            </span>
          </div>
          {hasUnsavedChanges && <span className="dot amber-dot" title="Unsaved changes" />}
        </button>

        {isAdminOrOwner && (
          <button
            className={`nav-item ${currentTab === 'details' ? 'active' : ''}`}
            onClick={() => onSelectTab('details')}
          >
            <span className="nav-icon">{Icon.grid}</span>
            <span className="nav-text">Calculation Details</span>
            <span className="nav-badge-pill">15 sheets</span>
          </button>
        )}

        {isAdminOrOwner && (
          <button
            className={`nav-item ${currentTab === 'cad_studio' ? 'active' : ''}`}
            onClick={() => onSelectTab('cad_studio')}
            title="Admin Only: Open AutoCAD (.DXF) Studio Editor"
          >
            <span className="nav-icon">{Icon.layers}</span>
            <div className="nav-stacked">
              <span className="nav-text">CAD Studio</span>
              <span className="nav-subtext">
                {currentCadName || '+ New Drawing'}
              </span>
            </div>
            {cadDirty && <span className="dot amber-dot" title="Unsaved CAD changes" />}
          </button>
        )}
      </div>

      {isAdminOrOwner && (
        <div className="nav-group">
          <span className="nav-heading">Company &amp; Governance</span>
          <button
            className={`nav-item ${currentTab === 'business' ? 'active' : ''}`}
            onClick={() => onSelectTab('business')}
            title="Edit company profile, addresses, tax IDs, and PDF quotation header"
          >
            <span className="nav-icon">{Icon.building}</span>
            <span className="nav-text">Business Profile</span>
          </button>

          <button
            className={`nav-item ${currentTab === 'staff_analytics' ? 'active' : ''}`}
            onClick={() => onSelectTab('staff_analytics')}
            title="View each staff member's quotations, values, and won/lost analytics"
          >
            <span className="nav-icon">{Icon.users}</span>
            <span className="nav-text">Staff Analytics</span>
          </button>

          <button
            className={`nav-item ${currentTab === 'order_analytics' ? 'active' : ''}`}
            onClick={() => onSelectTab('order_analytics')}
            title="Analyze Won/Lost order profit, C2C profit, steel requirement, transport, and accommodation"
          >
            <span className="nav-icon">{Icon.dashboard}</span>
            <span className="nav-text">Profit &amp; Steel Analytics</span>
          </button>

          <button
            className={`nav-item ${currentTab === 'approvals' ? 'active' : ''}`}
            onClick={() => onSelectTab('approvals')}
          >
            <span className="nav-icon">{Icon.check}</span>
            <span className="nav-text">Approvals</span>
            {typeof pendingApprovalsCount === 'number' && pendingApprovalsCount > 0 && (
              <span
                className="nav-badge"
                style={{
                  background: '#f59e0b',
                  color: '#fff',
                  borderRadius: '10px',
                  padding: '1px 6px',
                  fontSize: '11px',
                  fontWeight: 800,
                }}
              >
                {pendingApprovalsCount}
              </span>
            )}
          </button>

          <button
            className={`nav-item ${currentTab === 'settings' ? 'active' : ''}`}
            onClick={() => onSelectTab('settings')}
          >
            <span className="nav-icon">{Icon.layers}</span>
            <span className="nav-text">Template Versioning</span>
            <span className="nav-version-tag">v{org.current_template_version || 1}</span>
          </button>

          <button
            className={`nav-item ${currentTab === 'members' ? 'active' : ''}`}
            onClick={() => onSelectTab('members')}
          >
            <span className="nav-icon">{Icon.users}</span>
            <span className="nav-text">Members &amp; Access</span>
          </button>

          <button
            className={`nav-item ${currentTab === 'activity' ? 'active' : ''}`}
            onClick={() => onSelectTab('activity')}
          >
            <span className="nav-icon">{Icon.history}</span>
            <span className="nav-text">Activity &amp; Audit Log</span>
          </button>
        </div>
      )}
    </nav>
  )
}
