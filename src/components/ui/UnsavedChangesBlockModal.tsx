import { useState } from 'react'
import { ValueChange } from '../../lib/revision'
import { Spinner } from '../ui'

interface UnsavedChangesBlockModalProps {
  open: boolean
  actionLabel: string
  diffs: ValueChange[]
  onClose: () => void
  onSave?: () => Promise<boolean | void> | void
  saveButtonText?: string
  note?: string
}

export function UnsavedChangesBlockModal({
  open,
  actionLabel,
  diffs,
  onClose,
  onSave,
  saveButtonText = 'Save Changes Now',
  note,
}: UnsavedChangesBlockModalProps) {
  const [savingNow, setSavingNow] = useState(false)

  if (!open) return null

  const handleSaveClick = async () => {
    if (!onSave || savingNow) return
    setSavingNow(true)
    try {
      const res = await onSave()
      if (res !== false) {
        onClose()
      }
    } finally {
      setSavingNow(false)
    }
  }

  return (
    <div className="overlay" style={{ zIndex: 1100 }} onMouseDown={onClose}>
      <div
        className="dialog"
        role="dialog"
        aria-modal="true"
        onMouseDown={(e) => e.stopPropagation()}
        style={{ maxWidth: 620, width: '94vw', overflow: 'hidden' }}
      >
        <div
          className="dialog-header"
          style={{
            background: '#ffffff',
            borderBottom: '1px solid #e2e8f0',
            padding: '14px 18px',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'space-between',
            gap: '12px',
          }}
        >
          <div>
            <h3 style={{ margin: 0, fontSize: '15px', color: '#0f172a', fontWeight: 700 }}>
              Unsaved Changes
            </h3>
            <p className="tiny muted" style={{ margin: '2px 0 0 0' }}>
              Please save before {actionLabel.toLowerCase()}.
            </p>
          </div>
          <button type="button" className="btn ghost xs" onClick={onClose} disabled={savingNow} title="Close">
            ✕
          </button>
        </div>

        <div className="dialog-body" style={{ padding: '16px 18px', maxHeight: '62vh', overflowY: 'auto' }}>
          {note && (
            <div style={{ fontSize: '12px', color: '#475569', marginBottom: '10px' }}>
              {note}
            </div>
          )}

          <div
            style={{
              fontSize: '11px',
              fontWeight: 600,
              color: '#64748b',
              textTransform: 'uppercase',
              letterSpacing: '0.04em',
              marginBottom: '8px',
            }}
          >
            Saved vs Unsaved Differences ({diffs.length})
          </div>

          {diffs.length > 0 ? (
            <div style={{ border: '1px solid #e2e8f0', borderRadius: '6px', overflow: 'hidden' }}>
              <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '12.5px' }}>
                <thead>
                  <tr style={{ background: '#f8fafc', borderBottom: '1px solid #e2e8f0' }}>
                    <th style={{ textAlign: 'left', padding: '8px 10px', color: '#475569', fontWeight: 600, width: '38%' }}>
                      Field
                    </th>
                    <th style={{ textAlign: 'left', padding: '8px 10px', color: '#64748b', fontWeight: 600, width: '31%' }}>
                      Saved
                    </th>
                    <th style={{ textAlign: 'left', padding: '8px 10px', color: '#0f172a', fontWeight: 700, width: '31%' }}>
                      Unsaved (Current)
                    </th>
                  </tr>
                </thead>
                <tbody>
                  {diffs.map((d, idx) => {
                    const cleanLabel = String(d.label || d.key || '').replace(/^\[Edit PDF\]\s*/i, '').trim()
                    return (
                      <tr
                        key={`${d.key}-${idx}`}
                        style={{
                          borderBottom: idx < diffs.length - 1 ? '1px solid #f1f5f9' : 'none',
                          background: idx % 2 === 0 ? '#ffffff' : '#f8fafc',
                        }}
                      >
                        <td style={{ padding: '8px 10px', fontWeight: 500, color: '#334155', wordBreak: 'break-word' }}>
                          {cleanLabel}
                        </td>
                        <td style={{ padding: '8px 10px', fontFamily: 'monospace', color: '#64748b', wordBreak: 'break-word' }}>
                          {String(d.oldVal ?? '—')}
                        </td>
                        <td style={{ padding: '8px 10px', fontFamily: 'monospace', color: '#0f172a', fontWeight: 700, wordBreak: 'break-word' }}>
                          {String(d.newVal ?? '—')}
                        </td>
                      </tr>
                    )
                  })}
                </tbody>
              </table>
            </div>
          ) : (
            <div
              style={{
                border: '1px solid #e2e8f0',
                borderRadius: '6px',
                padding: '12px 14px',
                background: '#f8fafc',
                color: '#475569',
                fontSize: '12.5px',
              }}
            >
              Some changes have not been saved yet. Click <strong>{saveButtonText}</strong>, then retry {actionLabel.toLowerCase()}.
            </div>
          )}
        </div>

        <div
          className="dialog-footer"
          style={{
            display: 'flex',
            justifyContent: 'flex-end',
            gap: '8px',
            padding: '12px 18px',
            background: '#ffffff',
            borderTop: '1px solid #e2e8f0',
          }}
        >
          <button type="button" className="btn ghost sm" onClick={onClose} disabled={savingNow}>
            Close
          </button>
          {onSave && (
            <button
              type="button"
              className="btn primary sm"
              onClick={handleSaveClick}
              disabled={savingNow}
              style={{ display: 'inline-flex', alignItems: 'center', gap: '6px' }}
            >
              {savingNow ? <Spinner size={12} /> : null}
              {savingNow ? 'Saving…' : saveButtonText}
            </button>
          )}
        </div>
      </div>
    </div>
  )
}
