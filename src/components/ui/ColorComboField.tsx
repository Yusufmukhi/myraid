import React, { useState } from 'react'
import { isKnownOrderColor } from '../../lib/orderColors'

interface Props {
  label: string
  value: string
  placeholder?: string
  colorOptions: string[]
  disabled?: boolean
  onChange: (nextVal: string) => void
  onSaveColor?: (colorName: string) => Promise<void> | void
}

export function ColorComboField({
  label,
  value,
  placeholder = 'Write or choose color...',
  colorOptions,
  disabled = false,
  onChange,
  onSaveColor,
}: Props) {
  const [savingColor, setSavingColor] = useState(false)
  const trimmed = value.trim()
  const matchedPreset = colorOptions.find((c) => c.toLowerCase() === trimmed.toLowerCase()) || ''
  const canSaveNew = Boolean(trimmed) && !isKnownOrderColor(trimmed, colorOptions) && Boolean(onSaveColor)

  const handleSaveClick = async () => {
    if (!onSaveColor || !trimmed) return
    setSavingColor(true)
    try {
      await onSaveColor(trimmed)
    } finally {
      setSavingColor(false)
    }
  }

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
      <span className="tiny font-bold">{label}</span>
      <select
        className="select-input compact"
        aria-label={`${label} Preset`}
        value={matchedPreset}
        disabled={disabled}
        onChange={(e) => {
          if (e.target.value) onChange(e.target.value)
        }}
        style={{ width: '100%', fontSize: 12 }}
      >
        <option value="">Choose saved color...</option>
        {colorOptions.map((c) => (
          <option key={c} value={c}>
            {c}
          </option>
        ))}
      </select>
      <div style={{ display: 'flex', gap: 4, alignItems: 'center' }}>
        <input
          type="text"
          className="input sm"
          aria-label={label}
          placeholder={placeholder}
          value={value}
          disabled={disabled}
          onChange={(e) => onChange(e.target.value)}
          style={{ width: '100%', fontSize: 12, flex: 1 }}
        />
        {canSaveNew && (
          <button
            type="button"
            className="btn ghost xs"
            disabled={disabled || savingColor}
            onClick={handleSaveClick}
            title={`Save "${trimmed}" for future orders`}
            style={{ whiteSpace: 'nowrap', fontSize: 11, padding: '3px 7px' }}
          >
            {savingColor ? '…' : '+ Save'}
          </button>
        )}
      </div>
    </div>
  )
}
