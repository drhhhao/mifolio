import { useEffect, useMemo, useState, type CSSProperties } from 'react'
import { useI18n } from '../i18n/locale'
import {
  groupSensesByPos,
  lookupSynonyms,
  type PartOfSpeech,
  type ThesaurusSense,
} from '../thesaurus-offline'
import { IconSearch } from './icons'
import { MotionChevron, SmoothCollapse } from './motion-helpers'

const POS_LABEL: Record<PartOfSpeech, string> = {
  n: 'n.',
  v: 'v.',
  a: 'adj.',
  r: 'adv.',
}

const searchRowStyle: CSSProperties = {
  display: 'flex',
  alignItems: 'center',
  gap: 6,
  padding: '8px 10px',
  borderBottom: '1px solid var(--border)',
}

const searchInputStyle: CSSProperties = {
  flex: 1,
  minWidth: 0,
  margin: 0,
}

const iconBtnStyle: CSSProperties = {
  flexShrink: 0,
  display: 'inline-flex',
  alignItems: 'center',
  justifyContent: 'center',
  padding: '5px 7px',
  border: '1px solid var(--border)',
  borderRadius: 6,
  background: 'var(--surface)',
  color: 'var(--text)',
  cursor: 'pointer',
}

const groupHeaderStyle: CSSProperties = {
  display: 'flex',
  alignItems: 'center',
  justifyContent: 'space-between',
  width: '100%',
  padding: '5px 8px',
  border: 0,
  borderRadius: 6,
  background: 'var(--surface-2)',
  color: 'var(--text)',
  fontSize: 12,
  fontWeight: 600,
  cursor: 'pointer',
  textAlign: 'start',
}

const senseDividerStyle: CSSProperties = {
  borderTop: '1px solid var(--border)',
  margin: '4px 6px',
  opacity: 0.6,
}

const synonymRowStyle: CSSProperties = {
  display: 'flex',
  alignItems: 'center',
  gap: 2,
}

const synonymBtnStyle: CSSProperties = {
  flex: 1,
  minWidth: 0,
  padding: '4px 8px',
  fontSize: 12.5,
  overflow: 'hidden',
  textOverflow: 'ellipsis',
  whiteSpace: 'nowrap',
}

const lookupBtnStyle: CSSProperties = {
  flexShrink: 0,
  display: 'inline-flex',
  alignItems: 'center',
  justifyContent: 'center',
  width: 24,
  height: 24,
  padding: 0,
  border: 0,
  borderRadius: 4,
  background: 'none',
  color: 'var(--text-dim)',
  cursor: 'pointer',
}

const footerStyle: CSSProperties = {
  display: 'flex',
  alignItems: 'center',
  justifyContent: 'space-between',
  gap: 8,
  padding: '8px 10px',
  borderTop: '1px solid var(--border)',
  fontSize: 12,
  color: 'var(--text-dim)',
}

const backBtnStyle: CSSProperties = {
  padding: '3px 9px',
  border: '1px solid var(--border)',
  borderRadius: 5,
  background: 'var(--surface)',
  color: 'var(--text)',
  fontSize: 12,
  cursor: 'pointer',
}

const backBtnDisabledStyle: CSSProperties = {
  ...backBtnStyle,
  color: 'var(--text-dim)',
  opacity: 0.55,
  cursor: 'default',
}

export interface ThesaurusPaneProps {
  /** Initial word extracted from selection or caret */
  word: string
  /** Monotonic trigger counter so re-invoking Thesaurus refreshes the lookup */
  nonce: number
  /** Whether clicking a synonym replaces the current word in the editor */
  canReplace: boolean
  onReplace: (synonym: string) => void
  onClose: () => void
}

/**
 * Right-hand offline English WordNet Thesaurus pane.
 * Displays synonyms grouped by part of speech; clicking a synonym replaces the
 * word in the editor cleanly, and the lookup icon drills into that synonym.
 */
export function ThesaurusPane({ word, nonce, canReplace, onReplace, onClose }: ThesaurusPaneProps) {
  const { t } = useI18n()
  const [text, setText] = useState(word)
  const [trail, setTrail] = useState<string[]>([word])
  const [senses, setSenses] = useState<ThesaurusSense[] | null>(null)
  const [collapsed, setCollapsed] = useState<ReadonlySet<PartOfSpeech>>(new Set())

  // Sync when the user re-invokes Thesaurus on a new selection or caret word
  useEffect(() => {
    setText(word)
    setTrail([word])
    setCollapsed(new Set())
  }, [word, nonce])

  const looked = trail[trail.length - 1] ?? ''

  useEffect(() => {
    let alive = true
    setCollapsed(new Set())
    if (!looked.trim()) {
      setSenses([])
      return
    }
    setSenses(null)
    void lookupSynonyms(looked)
      .catch((): ThesaurusSense[] => [])
      .then((found) => {
        if (alive) setSenses(found)
      })
    return () => {
      alive = false
    }
  }, [looked])

  const groups = useMemo(() => groupSensesByPos(senses ?? []), [senses])

  const lookUp = (next: string) => {
    setText(next)
    const trimmed = next.trim()
    if (!trimmed || trimmed === looked.trim()) return
    setTrail((prev) => (looked.trim() ? [...prev, trimmed] : [trimmed]))
  }

  const goBack = () => {
    if (trail.length < 2) return
    const nextTrail = trail.slice(0, -1)
    setTrail(nextTrail)
    setText(nextTrail[nextTrail.length - 1] ?? '')
  }

  const toggleGroup = (pos: PartOfSpeech) => {
    setCollapsed((prev) => {
      const next = new Set(prev)
      if (!next.delete(pos)) next.add(pos)
      return next
    })
  }

  return (
    <aside
      className="comments-pane selection-pane thesaurus-pane"
      aria-label={t('ribbonThesaurus')}
    >
      <div className="comments-pane-head">
        <span className="comments-pane-title">{t('ribbonThesaurus')}</span>
        <button
          type="button"
          className="comments-pane-close"
          data-tip={t('appClose')}
          aria-label={t('appClose')}
          onClick={onClose}
        >
          ✕
        </button>
      </div>

      <div style={searchRowStyle}>
        <input
          type="search"
          className="styles-pane-search"
          style={searchInputStyle}
          name="thesaurus-word"
          placeholder={t('appFindPlaceholder')}
          aria-label={t('appFindPlaceholder')}
          value={text}
          onChange={(e) => setText(e.target.value)}
          onKeyDown={(e) => {
            if (e.key === 'Enter') lookUp(text)
            else if (e.key === 'Escape') onClose()
          }}
        />
        <button
          type="button"
          style={iconBtnStyle}
          data-tip={t('appFindPlaceholder')}
          aria-label={t('appFindPlaceholder')}
          onClick={() => lookUp(text)}
        >
          <IconSearch size={14} />
        </button>
      </div>

      <div className="comments-pane-list" style={{ flex: 1, minHeight: 0 }}>
        {!looked.trim() && <div className="comments-empty">{t('appThesaurusSelect')}</div>}
        {looked.trim() && senses !== null && groups.length === 0 && (
          <div className="comments-empty">{t('appNoResults')}</div>
        )}
        {groups.map((group) => {
          const isCollapsed = collapsed.has(group.pos)
          const totalWords = group.senses.reduce((sum, list) => sum + list.length, 0)
          return (
            <div key={group.pos}>
              <button
                type="button"
                style={groupHeaderStyle}
                aria-expanded={!isCollapsed}
                onClick={() => toggleGroup(group.pos)}
              >
                <span style={{ display: 'inline-flex', alignItems: 'center', gap: 5 }}>
                  <MotionChevron open={!isCollapsed} size={11} />
                  <span>{POS_LABEL[group.pos]}</span>
                </span>
                <span style={{ color: 'var(--text-dim)', fontWeight: 400 }}>{totalWords}</span>
              </button>
              <SmoothCollapse open={!isCollapsed}>
                {group.senses.map((words, senseIdx) => (
                  <div key={senseIdx}>
                    {senseIdx > 0 && <div style={senseDividerStyle} />}
                    {words.map((synonym) => (
                      <div key={`${senseIdx}-${synonym}`} style={synonymRowStyle}>
                        <button
                          type="button"
                          className="selection-pane-row"
                          style={synonymBtnStyle}
                          data-word={synonym}
                          data-tip={canReplace ? t('appReplace') : t('appFindPlaceholder')}
                          onClick={() => {
                            if (canReplace) onReplace(synonym)
                            else lookUp(synonym)
                          }}
                        >
                          {synonym}
                        </button>
                        <button
                          type="button"
                          className="comments-pane-close"
                          style={lookupBtnStyle}
                          data-tip={t('appFindPlaceholder')}
                          aria-label={`${t('appFindPlaceholder')}: ${synonym}`}
                          onClick={() => lookUp(synonym)}
                        >
                          <IconSearch size={12} />
                        </button>
                      </div>
                    ))}
                  </div>
                ))}
              </SmoothCollapse>
            </div>
          )
        })}
      </div>

      <div style={footerStyle}>
        <span>{t('appLangEnglish')}</span>
        <button
          type="button"
          name="thesaurus-back"
          style={trail.length < 2 ? backBtnDisabledStyle : backBtnStyle}
          disabled={trail.length < 2}
          onClick={goBack}
        >
          ← {t('appGoToPrevious')}
        </button>
      </div>
    </aside>
  )
}
