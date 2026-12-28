import React, { useEffect, useRef, useState } from 'react'
import { isKnownOrderColor } from '../../lib/orderColors'

interface Props {
  label: string
  value: string
  placeholder?: string
  colorOptions: string[]
  disabled?: boolean
  onChange: (nextVal: string) => void
  onSaveColor?: (colorName: string) => Promise<void> | void
  onDeleteColor?: (colorName: string) => Promise<void> | void
}

export function ColorComboField({
  label,
  value,
  placeholder = 'Write or choose color...',
  colorOptions,
  disabled = false,
  onChange,
  onSaveColor,
  onDeleteColor,
}: Props) {
  const containerRef = useRef<HTMLDivElement>(null)
  const [dropdownOpen, setDropdownOpen] = useState(false)
  const [alignRight, setAlignRight] = useState(false)
  const [openUpward, setOpenUpward] = useState(false)
  const [showAllColors, setShowAllColors] = useState(true)
  const [newColorText, setNewColorText] = useState('')
  const [savingColor, setSavingColor] = useState(false)
  const [deletingColor, setDeletingColor] = useState<string | null>(null)

  const trimmed = value.trim()
  const isExactKnown = Boolean(trimmed) && isKnownOrderColor(trimmed, colorOptions)
  const canSaveMain = Boolean(trimmed) && !isExactKnown && Boolean(onSaveColor)
  const shouldFilter = Boolean(trimmed) && !isExactKnown && !showAllColors
  const visibleColorOptions = shouldFilter
    ? colorOptions.filter((c) => c.toLowerCase().includes(trimmed.toLowerCase()))
    : colorOptions

  useEffect(() => {
    if (!dropdownOpen) return
    const handleOutside = (e: MouseEvent | TouchEvent) => {
      if (containerRef.current && !containerRef.current.contains(e.target as Node)) {
        setDropdownOpen(false)
      }
    }
    const handleKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setDropdownOpen(false)
    }
    document.addEventListener('mousedown', handleOutside)
    document.addEventListener('touchstart', handleOutside)
    document.addEventListener('keydown', handleKey)
    return () => {
      document.removeEventListener('mousedown', handleOutside)
      document.removeEventListener('touchstart', handleOutside)
      document.removeEventListener('keydown', handleKey)
    }
  }, [dropdownOpen])

  const updateDropdownPlacement = () => {
    if (containerRef.current && typeof window !== 'undefined') {
      const rect = containerRef.current.getBoundingClientRect()
      setAlignRight(rect.left + 240 > window.innerWidth - 16)
      setOpenUpward(rect.bottom + 240 > window.innerHeight - 16 && rect.top > 240)
    }
  }

  const ensureDropdownOpen = (showAll = false) => {
    if (disabled) return
    updateDropdownPlacement()
    if (showAll) setShowAllColors(true)
    setDropdownOpen(true)
  }

  const openDropdown = () => {
    if (disabled) return
    updateDropdownPlacement()
    setShowAllColors(true)
    setDropdownOpen((prev) => !prev)
  }

  const handleSave = async (rawName: string, clearNewInput = false) => {
    const clean = rawName.trim()
    if (!clean || !onSaveColor || savingColor) return
    setSavingColor(true)
    try {
      await onSaveColor(clean)
      onChange(clean)
      if (clearNewInput) setNewColorText('')
    } finally {
      setSavingColor(false)
    }
  }

  const handleDelete = async (opt: string) => {
    if (!onDeleteColor || deletingColor) return
    setDeletingColor(opt)
    try {
      await onDeleteColor(opt)
    } finally {
      setDeletingColor(null)
    }
  }

  return (
    <div
      ref={containerRef}
      style={{ display: 'flex', flexDirection: 'column', gap: 4, position: 'relative' }}
      onBlur={(e) => {
        const nextTarget = e.relatedTarget as Node | null
        if (nextTarget && containerRef.current && !containerRef.current.contains(nextTarget)) {
          setDropdownOpen(false)
        }
      }}
    >
      <span className="tiny font-bold">{label}</span>

      {/* Single unified line: type manually OR click ▾ to choose, add, or delete colors */}
      <div
        style={{
          display: 'flex',
          alignItems: 'center',
          border: dropdownOpen ? '1px solid #2563eb' : '1px solid #cbd5e1',
          borderRadius: 6,
          background: disabled ? '#f8fafc' : '#fff',
          minHeight: 34,
          overflow: 'hidden',
        }}
      >
        <input
          type="text"
          value={value}
          placeholder={placeholder}
          disabled={disabled}
          onFocus={() => ensureDropdownOpen(!trimmed || isExactKnown)}
          onClick={() => ensureDropdownOpen(!trimmed || isExactKnown)}
          onChange={(e) => {
            onChange(e.target.value)
            setShowAllColors(false)
            ensureDropdownOpen(false)
          }}
          onKeyDown={(e) => {
            if (e.key === 'ArrowDown' && !dropdownOpen) {
              e.preventDefault()
              ensureDropdownOpen(true)
            }
          }}
          style={{
            flex: 1,
            minWidth: 0,
            border: 'none',
            outline: 'none',
            background: 'transparent',
            fontSize: 12.5,
            padding: '5px 8px',
            color: '#0f172a',
          }}
        />
        <button
          type="button"
          disabled={disabled}
          aria-label={`Toggle ${label} dropdown`}
          title="Choose, add, or delete saved colors"
          onClick={openDropdown}
          style={{
            border: 'none',
            borderLeft: '1px solid #e2e8f0',
            background: dropdownOpen ? '#eff6ff' : '#f8fafc',
            color: dropdownOpen ? '#1d4ed8' : '#475569',
            padding: '0 8px',
            height: 32,
            cursor: disabled ? 'not-allowed' : 'pointer',
            fontSize: 11,
            fontWeight: 700,
            flexShrink: 0,
            display: 'inline-flex',
            alignItems: 'center',
            justifyContent: 'center',
          }}
        >
          {dropdownOpen ? '▲' : '▼'}
        </button>
      </div>

      {dropdownOpen && (
        <div
          style={{
            position: 'absolute',
            ...(openUpward ? { bottom: 'calc(100% + 4px)' } : { top: 'calc(100% + 4px)' }),
            ...(alignRight ? { right: 0 } : { left: 0 }),
            minWidth: '100%',
            width: 245,
            maxWidth: 'calc(100vw - 40px)',
            background: '#fff',
            border: '1px solid #cbd5e1',
            borderRadius: 8,
            boxShadow: '0 10px 25px rgba(15, 23, 42, 0.14)',
            zIndex: 80,
            padding: 8,
            display: 'flex',
            flexDirection: 'column',
            gap: 6,
          }}
        >
          {/* Inline Add Color bar inside dropdown */}
          {onSaveColor && (
            <div style={{ display: 'flex', gap: 4, alignItems: 'center' }}>
              <input
                type="text"
                className="input sm"
                placeholder="Add new color..."
                value={newColorText}
                disabled={disabled || savingColor}
                onChange={(e) => setNewColorText(e.target.value)}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') {
                    e.preventDefault()
                    void handleSave(newColorText, true)
                  }
                }}
                style={{ flex: 1, minWidth: 0, fontSize: 12, padding: '4px 7px' }}
              />
              <button
                type="button"
                className="btn primary xs"
                disabled={disabled || savingColor || !newColorText.trim()}
                onClick={() => handleSave(newColorText, true)}
                style={{ whiteSpace: 'nowrap', flexShrink: 0 }}
              >
                {savingColor ? '...' : '+ Add'}
              </button>
            </div>
          )}

          {canSaveMain && (
            <button
              type="button"
              className="btn ghost xs"
              disabled={disabled || savingColor}
              onClick={() => handleSave(trimmed, false)}
              style={{
                justifyContent: 'flex-start',
                color: '#1d4ed8',
                background: '#eff6ff',
                border: '1px dashed #93c5fd',
                fontWeight: 600,
              }}
            >
              {savingColor ? 'Saving...' : `+ Save "${trimmed}"`}
            </button>
          )}

          {/* Saved Colors List with Delete Option */}
          <div
            style={{
              maxHeight: 190,
              overflowY: 'auto',
              display: 'flex',
              flexDirection: 'column',
              gap: 2,
              borderTop: onSaveColor || canSaveMain ? '1px solid #f1f5f9' : 'none',
              paddingTop: onSaveColor || canSaveMain ? 4 : 0,
            }}
          >
            {visibleColorOptions.length === 0 ? (
              <div className="tiny muted" style={{ padding: '8px 6px', textAlign: 'center', display: 'flex', flexDirection: 'column', gap: 4 }}>
                <span>
                  {colorOptions.length === 0
                    ? 'No saved colors yet. Add one above.'
                    : `No saved colors match "${trimmed}".`}
                </span>
                {shouldFilter && colorOptions.length > 0 && (
                  <button
                    type="button"
                    className="btn ghost xs"
                    style={{ alignSelf: 'center', fontSize: 11 }}
                    onClick={() => setShowAllColors(true)}
                  >
                    Show all ({colorOptions.length})
                  </button>
                )}
              </div>
            ) : (
              <>
                {shouldFilter && visibleColorOptions.length < colorOptions.length && (
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', padding: '0 4px 2px', fontSize: 10.5, color: '#64748b' }}>
                    <span>Matches ({visibleColorOptions.length})</span>
                    <button
                      type="button"
                      onClick={() => setShowAllColors(true)}
                      style={{ border: 'none', background: 'transparent', color: '#2563eb', fontWeight: 600, cursor: 'pointer', fontSize: 10.5, padding: 0 }}
                    >
                      Show all ({colorOptions.length})
                    </button>
                  </div>
                )}
                {visibleColorOptions.map((c) => {
                const selected = c.toLowerCase() === trimmed.toLowerCase()
                const isDeleting = deletingColor === c
                return (
                  <div
                    key={c}
                    style={{
                      display: 'flex',
                      alignItems: 'center',
                      gap: 4,
                      borderRadius: 5,
                      background: selected ? '#eff6ff' : 'transparent',
                    }}
                  >
                    <button
                      type="button"
                      onClick={() => {
                        onChange(c)
                        setDropdownOpen(false)
                      }}
                      style={{
                        flex: 1,
                        minWidth: 0,
                        textAlign: 'left',
                        border: 'none',
                        background: 'transparent',
                        padding: '5px 7px',
                        fontSize: 12,
                        fontWeight: selected ? 700 : 500,
                        color: selected ? '#1d4ed8' : '#1e293b',
                        cursor: 'pointer',
                        overflow: 'hidden',
                        textOverflow: 'ellipsis',
                        whiteSpace: 'nowrap',
                      }}
                    >
                      {c}
                    </button>
                    {onDeleteColor && (
                      <button
                        type="button"
                        disabled={disabled || isDeleting}
                        aria-label={`Delete color ${c}`}
                        title={`Delete "${c}"`}
                        onClick={(e) => {
                          e.stopPropagation()
                          void handleDelete(c)
                        }}
                        style={{
                          border: 'none',
                          background: 'transparent',
                          color: isDeleting ? '#94a3b8' : '#dc2626',
                          cursor: disabled || isDeleting ? 'not-allowed' : 'pointer',
                          padding: '4px 6px',
                          fontSize: 12,
                          fontWeight: 700,
                          lineHeight: 1,
                          flexShrink: 0,
                          borderRadius: 4,
                        }}
                      >
                        {isDeleting ? '…' : '✕'}
                      </button>
                    )}
                  </div>
                )
              })}
              </>
            )}
          </div>
        </div>
      )}
    </div>
  )
}
