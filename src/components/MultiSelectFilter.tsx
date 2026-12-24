import { useEffect, useMemo, useRef, useState } from 'react'

export interface MultiSelectOption {
  value: string
  label: string
  count?: number
  sub?: string
}

interface Props {
  label: string
  allLabel?: string
  options: MultiSelectOption[]
  selected: string[]
  onChange: (next: string[]) => void
  searchable?: boolean
  searchPlaceholder?: string
  minWidth?: number
  title?: string
}

/**
 * Compact, mobile-friendly multi-select dropdown popover with search, select-all, and clear controls.
 * Empty `selected` array represents "All" (no filter applied).
 */
export function MultiSelectFilter({
  label,
  allLabel = 'All',
  options,
  selected,
  onChange,
  searchable = true,
  searchPlaceholder = 'Search…',
  minWidth = 175,
  title,
}: Props) {
  const [open, setOpen] = useState(false)
  const [query, setQuery] = useState('')
  const rootRef = useRef<HTMLDivElement | null>(null)

  useEffect(() => {
    if (!open) return
    const onDocDown = (e: MouseEvent) => {
      if (rootRef.current && !rootRef.current.contains(e.target as Node)) {
        setOpen(false)
      }
    }
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setOpen(false)
    }
    document.addEventListener('mousedown', onDocDown)
    document.addEventListener('keydown', onKeyDown)
    return () => {
      document.removeEventListener('mousedown', onDocDown)
      document.removeEventListener('keydown', onKeyDown)
    }
  }, [open])

  const selectedSet = useMemo(() => new Set(selected), [selected])

  const filteredOptions = useMemo(() => {
    const q = query.trim().toLowerCase()
    if (!q) return options
    return options.filter(
      (opt) =>
        opt.label.toLowerCase().includes(q) ||
        (opt.sub ? opt.sub.toLowerCase().includes(q) : false),
    )
  }, [options, query])

  const summaryText = useMemo(() => {
    if (selected.length === 0) return allLabel
    if (selected.length === 1) {
      const hit = options.find((o) => o.value === selected[0])
      return hit ? hit.label : selected[0]
    }
    return `${selected.length} selected`
  }, [selected, options, allLabel])

  const toggleValue = (val: string) => {
    if (selectedSet.has(val)) {
      onChange(selected.filter((v) => v !== val))
    } else {
      onChange([...selected, val])
    }
  }

  const handleSelectAllFiltered = () => {
    const next = new Set(selected)
    for (const o of filteredOptions) next.add(o.value)
    onChange(Array.from(next))
  }

  const isFiltered = selected.length > 0

  return (
    <div
      ref={rootRef}
      style={{ position: 'relative', display: 'inline-block', minWidth: `${minWidth}px` }}
    >
      <button
        type="button"
        className="select sm"
        title={title || `${label} (multi-select)`}
        onClick={() => setOpen((v) => !v)}
        aria-expanded={open}
        style={{
          width: '100%',
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'space-between',
          gap: '6px',
          textAlign: 'left',
          cursor: 'pointer',
          background: isFiltered ? '#eff6ff' : '#ffffff',
          borderColor: isFiltered ? '#2563eb' : undefined,
          color: isFiltered ? '#1e3a8a' : '#0f172a',
          fontWeight: isFiltered ? 700 : 500,
          paddingRight: '8px',
        }}
      >
        <span
          style={{
            overflow: 'hidden',
            textOverflow: 'ellipsis',
            whiteSpace: 'nowrap',
            display: 'flex',
            alignItems: 'center',
            gap: '5px',
          }}
        >
          <span style={{ fontSize: '11px', color: isFiltered ? '#2563eb' : '#64748b', fontWeight: 700 }}>
            {label}:
          </span>
          <span style={{ overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
            {summaryText}
          </span>
        </span>
        <span style={{ display: 'inline-flex', alignItems: 'center', gap: '4px', flexShrink: 0 }}>
          {isFiltered && (
            <span
              role="button"
              tabIndex={-1}
              title={`Clear ${label} filter`}
              onClick={(e) => {
                e.stopPropagation()
                onChange([])
              }}
              style={{
                display: 'inline-flex',
                alignItems: 'center',
                justifyContent: 'center',
                width: '16px',
                height: '16px',
                borderRadius: '999px',
                background: '#dbeafe',
                color: '#1d4ed8',
                fontSize: '11px',
                fontWeight: 800,
                lineHeight: 1,
              }}
            >
              ×
            </span>
          )}
          <span style={{ fontSize: '10px', color: '#64748b' }}>{open ? '▴' : '▾'}</span>
        </span>
      </button>

      {open && (
        <div
          role="listbox"
          aria-multiselectable="true"
          style={{
            position: 'absolute',
            top: 'calc(100% + 4px)',
            left: 0,
            zIndex: 80,
            minWidth: '250px',
            maxWidth: 'min(340px, calc(100vw - 24px))',
            background: '#ffffff',
            border: '1px solid #cbd5e1',
            borderRadius: '10px',
            boxShadow: '0 12px 28px rgba(15, 23, 42, 0.16)',
            padding: '8px',
            display: 'flex',
            flexDirection: 'column',
            gap: '6px',
          }}
        >
          {(searchable || options.length > 6) && (
            <input
              type="text"
              className="input sm"
              placeholder={searchPlaceholder}
              value={query}
              onChange={(e) => setQuery(e.target.value)}
              autoFocus
              style={{ width: '100%', boxSizing: 'border-box', fontSize: '12px' }}
            />
          )}

          <div
            style={{
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'space-between',
              padding: '2px 4px',
              borderBottom: '1px solid #f1f5f9',
              fontSize: '11px',
            }}
          >
            <span style={{ color: '#64748b', fontWeight: 600 }}>
              {selected.length === 0 ? `All (${options.length})` : `${selected.length} of ${options.length} selected`}
            </span>
            <div style={{ display: 'flex', gap: '8px' }}>
              {filteredOptions.length > 0 && (
                <button
                  type="button"
                  onClick={handleSelectAllFiltered}
                  style={{
                    background: 'none',
                    border: 'none',
                    color: '#2563eb',
                    fontWeight: 700,
                    fontSize: '11px',
                    cursor: 'pointer',
                    padding: 0,
                  }}
                >
                  Select all
                </button>
              )}
              {selected.length > 0 && (
                <button
                  type="button"
                  onClick={() => onChange([])}
                  style={{
                    background: 'none',
                    border: 'none',
                    color: '#b91c1c',
                    fontWeight: 700,
                    fontSize: '11px',
                    cursor: 'pointer',
                    padding: 0,
                  }}
                >
                  Clear
                </button>
              )}
            </div>
          </div>

          <div style={{ maxHeight: '230px', overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: '2px' }}>
            {filteredOptions.length === 0 ? (
              <div style={{ padding: '12px 8px', textAlign: 'center', fontSize: '12px', color: '#64748b' }}>
                No matching options
              </div>
            ) : (
              filteredOptions.map((opt) => {
                const checked = selectedSet.has(opt.value)
                return (
                  <label
                    key={opt.value}
                    style={{
                      display: 'flex',
                      alignItems: 'center',
                      justifyContent: 'space-between',
                      gap: '8px',
                      padding: '5px 7px',
                      borderRadius: '6px',
                      cursor: 'pointer',
                      fontSize: '12px',
                      background: checked ? '#eff6ff' : 'transparent',
                      color: checked ? '#1e3a8a' : '#0f172a',
                      fontWeight: checked ? 600 : 400,
                    }}
                  >
                    <span style={{ display: 'flex', alignItems: 'center', gap: '7px', minWidth: 0 }}>
                      <input
                        type="checkbox"
                        checked={checked}
                        onChange={() => toggleValue(opt.value)}
                        style={{ margin: 0, accentColor: '#2563eb', flexShrink: 0 }}
                      />
                      <span style={{ overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
                        {opt.label}
                        {opt.sub ? <span style={{ color: '#64748b', fontSize: '11px' }}> ({opt.sub})</span> : null}
                      </span>
                    </span>
                    {opt.count !== undefined && (
                      <span
                        className="font-mono"
                        style={{
                          fontSize: '10.5px',
                          color: checked ? '#1d4ed8' : '#64748b',
                          background: checked ? '#dbeafe' : '#f1f5f9',
                          borderRadius: '999px',
                          padding: '1px 6px',
                          flexShrink: 0,
                        }}
                      >
                        {opt.count}
                      </span>
                    )}
                  </label>
                )
              })
            )}
          </div>
        </div>
      )}
    </div>
  )
}
