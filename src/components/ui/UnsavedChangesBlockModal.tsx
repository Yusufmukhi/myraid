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
            background: '#fffbeb',
            borderBottom: '1px solid #fde68a',
            padding: '16px 20px',
            display: 'flex',
            alignItems: 'center',
            gap: '12px',
          }}
        >
          <div
            className="avatar md"
            style={{
              background: '#fef3c7',
              color: '#b45309',
              fontWeight: 800,
              border: '1px solid #fcd34d',
              flexShrink: 0,
            }}
          >
            ⚠️
          </div>
          <div>
            <h3 style={{ margin: 0, fontSize: '16px', color: '#92400e', fontWeight: 700 }}>
              Quotation Is Unsaved — {actionLabel} Blocked
            </h3>
            <p className="tiny" style={{ margin: '2px 0 0 0', color: '#b45309' }}>
              Save your changes before downloading or sharing on WhatsApp.
            </p>
          </div>
        </div>

        <div className="dialog-body" style={{ padding: '16px 20px', maxHeight: '62vh', overflowY: 'auto' }}>
          <div
            style={{
              background: '#fef2f2',
              border: '1px solid #fecaca',
              borderRadius: '8px',
              padding: '10px 12px',
              fontSize: '12.5px',
              color: '#991b1b',
              marginBottom: '14px',
              lineHeight: 1.5,
            }}
          >
            <strong>{actionLabel} stopped:</strong> Your workspace currently has unsaved edits. To prevent sending or downloading mismatched numbers, please save your quotation first.
          </div>

          {note && (
            <div style={{ fontSize: '12px', color: '#475569', marginBottom: '10px' }}>
              {note}
            </div>
          )}

          <div
            style={{
              fontSize: '11.5px',
              fontWeight: 700,
              color: '#334155',
              textTransform: 'uppercase',
              letterSpacing: '0.04em',
              marginBottom: '8px',
            }}
          >
            Saved vs Unsaved Differences ({diffs.length})
          </div>

          {diffs.length > 0 ? (
            <div style={{ border: '1px solid #e2e8f0', borderRadius: '8px', overflow: 'hidden' }}>
              <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '12.5px' }}>
                <thead>
                  <tr style={{ background: '#f8fafc', borderBottom: '1px solid #e2e8f0' }}>
                    <th style={{ textAlign: 'left', padding: '8px 10px', color: '#475569', fontWeight: 700, width: '38%' }}>
                      Field
                    </th>
                    <th style={{ textAlign: 'left', padding: '8px 10px', color: '#15803d', fontWeight: 700, width: '31%' }}>
                      Saved
                    </th>
                    <th style={{ textAlign: 'left', padding: '8px 10px', color: '#b45309', fontWeight: 700, width: '31%' }}>
                      Unsaved (Current)
                    </th>
                  </tr>
                </thead>
                <tbody>
                  {diffs.map((d, idx) => (
                    <tr
                      key={`${d.key}-${idx}`}
                      style={{
                        borderBottom: idx < diffs.length - 1 ? '1px solid #f1f5f9' : 'none',
                        background: idx % 2 === 0 ? '#ffffff' : '#fafafa',
                      }}
                    >
                      <td style={{ padding: '8px 10px', fontWeight: 600, color: '#0f172a', wordBreak: 'break-word' }}>
                        {d.label}
                      </td>
                      <td style={{ padding: '8px 10px', fontFamily: 'monospace', color: '#166534' }}>
                        <span
                          style={{
                            display: 'inline-block',
                            background: '#dcfce7',
                            border: '1px solid #bbf7d0',
                            borderRadius: '4px',
                            padding: '2px 6px',
                            fontWeight: 600,
                            wordBreak: 'break-word',
                          }}
                        >
                          {String(d.oldVal ?? '—')}
                        </span>
                      </td>
                      <td style={{ padding: '8px 10px', fontFamily: 'monospace', color: '#92400e' }}>
                        <span
                          style={{
                            display: 'inline-block',
                            background: '#fef3c7',
                            border: '1px solid #fde68a',
                            borderRadius: '4px',
                            padding: '2px 6px',
                            fontWeight: 700,
                            wordBreak: 'break-word',
                          }}
                        >
                          {String(d.newVal ?? '—')}
                        </span>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          ) : (
            <div
              style={{
                border: '1px solid #e2e8f0',
                borderRadius: '8px',
                padding: '12px 14px',
                background: '#f8fafc',
                color: '#475569',
                fontSize: '12.5px',
              }}
            >
              Pending calculation or worksheet modifications have not been saved to the server yet. Click <strong>{saveButtonText}</strong> below, then retry {actionLabel}.
            </div>
          )}
        </div>

        <div
          className="dialog-footer"
          style={{
            display: 'flex',
            justifyContent: 'flex-end',
            gap: '8px',
            padding: '12px 20px',
            background: '#f8fafc',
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
              {savingNow ? <Spinner size={12} /> : '💾'}
              {savingNow ? 'Saving…' : saveButtonText}
            </button>
          )}
        </div>
      </div>
    </div>
  )
}
