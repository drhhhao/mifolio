import { useMemo, useState } from 'react'
import { useI18n } from '../i18n/locale'

interface Props {
  /** inner YAML text, without the --- fences */
  value: string
  onChange: (value: string) => void
  readOnly?: boolean
}

interface PillEntry {
  key: string
  values: string[]
  isTag: boolean
}

/**
 * Display-only YAML pill extractor. Never writes back to the source string:
 * editing always goes through the raw textarea so exotic YAML survives untouched.
 */
function parseFrontmatterPills(raw: string): PillEntry[] {
  const entries: PillEntry[] = []
  const lines = raw.split(/\r?\n/)
  let current: PillEntry | null = null
  for (const line of lines) {
    const trimmed = line.trim()
    if (!trimmed || trimmed.startsWith('#')) continue
    if (/^-\s+/.test(trimmed) && current) {
      const item = trimmed.replace(/^-\s+/, '').replace(/^['"]|['"]$/g, '')
      if (item) current.values.push(item)
      continue
    }
    const idx = line.indexOf(':')
    if (idx <= 0) continue
    const key = line.slice(0, idx).trim()
    if (!key || /\s/.test(key)) continue
    const rest = line.slice(idx + 1).trim()
    const isTag = key.toLowerCase() === 'tags' || key.toLowerCase() === 'tag'
    let values: string[] = []
    if (rest.startsWith('[') && rest.endsWith(']')) {
      values = rest
        .slice(1, -1)
        .split(',')
        .map((s) => s.trim().replace(/^['"]|['"]$/g, ''))
        .filter(Boolean)
    } else if (rest) {
      values = [rest.replace(/^['"]|['"]$/g, '')]
    }
    current = { key, values, isTag }
    entries.push(current)
  }
  return entries
}

/**
 * Properties panel: displays parsed YAML as v3 pills and toggles to a raw-text
 * textarea for verbatim editing so exotic YAML survives untouched.
 */
export function FrontmatterPanel({ value, onChange, readOnly }: Props) {
  const { t } = useI18n()
  const [collapsed, setCollapsed] = useState(false)
  const [editing, setEditing] = useState(() => value.trim() === '')
  const entries = useMemo(() => parseFrontmatterPills(value), [value])
  const rows = Math.min(12, Math.max(2, value.split('\n').length))
  const showTextarea = editing || entries.length === 0

  return (
    <div className="fm-panel">
      <div className="fm-head">
        <button
          type="button"
          className="fm-title-btn"
          aria-expanded={!collapsed}
          onClick={() => setCollapsed((v) => !v)}
        >
          <svg
            className={`fm-chevron${collapsed ? ' collapsed' : ''}`}
            width="11"
            height="11"
            viewBox="0 0 16 16"
            fill="none"
            stroke="currentColor"
            strokeWidth="1.6"
            aria-hidden="true"
          >
            <path d="M4.5 6.5 8 10l3.5-3.5" />
          </svg>
          <span>{t('fmProperties')}</span>
        </button>
        <div className="fm-head-right">
          {entries.length > 0 && <span className="fm-count">{entries.length}</span>}
          {!readOnly && entries.length > 0 && (
            <button
              type="button"
              className="fm-edit-toggle"
              onClick={() => {
                setCollapsed(false)
                setEditing((v) => !v)
              }}
            >
              {editing ? t('fmDone') : t('fmEditRaw')}
            </button>
          )}
        </div>
      </div>

      <div className={`fm-collapse${!collapsed ? ' is-open' : ''}`} aria-hidden={collapsed}>
        <div className="fm-collapse-inner">
          {!showTextarea ? (
            <div
              className="fm-pills"
              onClick={() => {
                if (!readOnly) setEditing(true)
              }}
            >
              {entries.map((entry, idx) => {
                const isList = entry.values.length > 1
                return (
                  <span
                    className={`fm-pill${isList ? ' fm-pill-list' : ''}`}
                    key={`${entry.key}-${idx}`}
                  >
                    <span className="fm-k">{entry.key}</span>
                    {entry.values.length > 0 && (
                      <span className="fm-values">
                        {entry.values.map((val, vi) => (
                          <span
                            className={entry.isTag ? 'fm-tag' : isList ? 'fm-v fm-v-item' : 'fm-v'}
                            key={vi}
                          >
                            {entry.isTag && !val.startsWith('#') ? `#${val}` : val}
                          </span>
                        ))}
                      </span>
                    )}
                  </span>
                )
              })}
            </div>
          ) : (
            <textarea
              className="fm-textarea"
              value={value}
              rows={rows}
              spellCheck={false}
              readOnly={readOnly}
              tabIndex={collapsed ? -1 : undefined}
              placeholder="key: value"
              onChange={(e) => onChange(e.target.value)}
            />
          )}
        </div>
      </div>
    </div>
  )
}
