import { forwardRef, useEffect, useImperativeHandle, useState } from 'react'
import type { SlashMenuState } from '../editor/slashCommand'
import { useI18n } from '../i18n/locale'

export interface SlashMenuHandle {
  handleKey(event: KeyboardEvent): boolean
}

interface Props {
  state: SlashMenuState | null
  onDismiss: () => void
}

const SLASH_META: Record<string, { ico: string; hint: string }> = {
  h1: { ico: 'H1', hint: '#' },
  h2: { ico: 'H2', hint: '##' },
  h3: { ico: 'H3', hint: '###' },
  bullet: { ico: '•', hint: '-' },
  ordered: { ico: '1.', hint: '1.' },
  task: { ico: '☑', hint: '[]' },
  quote: { ico: '❝', hint: '>' },
  code: { ico: '</>', hint: '```' },
  diagram: { ico: '◇', hint: 'mermaid' },
  waveform: { ico: '∿', hint: 'clk' },
  math: { ico: '∑', hint: '$$' },
  table: { ico: '⊞', hint: 'table' },
  image: { ico: '▣', hint: 'img' },
  hr: { ico: '—', hint: '---' },
  footnote: { ico: '¹', hint: '[^1]' },
}

export const SlashMenu = forwardRef<SlashMenuHandle, Props>(function SlashMenu(
  { state, onDismiss },
  ref,
) {
  const { t } = useI18n()
  const [index, setIndex] = useState(0)

  const count = state?.items.length ?? 0

  useEffect(() => {
    setIndex(0)
  }, [state?.items])

  useImperativeHandle(
    ref,
    () => ({
      handleKey(event: KeyboardEvent): boolean {
        if (!state) return false
        if (event.key === 'ArrowDown') {
          setIndex((i) => (count === 0 ? 0 : (i + 1) % count))
          return true
        }
        if (event.key === 'ArrowUp') {
          setIndex((i) => (count === 0 ? 0 : (i - 1 + count) % count))
          return true
        }
        if (event.key === 'Enter') {
          const item = state.items[index]
          if (item) state.command(item)
          return true
        }
        if (event.key === 'Escape') {
          onDismiss()
          return true
        }
        return false
      },
    }),
    [state, index, count, onDismiss],
  )

  if (!state || !state.clientRect) return null
  const rect = state.clientRect
  const edgePad = 8
  const vw = typeof window !== 'undefined' ? window.innerWidth : 320 + edgePad * 2
  const menuMaxW = Math.min(320, Math.max(0, vw - edgePad * 2))
  const left = Math.max(edgePad, Math.min(rect.left, vw - menuMaxW - edgePad))

  return (
    <div
      className="slash-menu"
      style={{ position: 'fixed', top: rect.bottom + 4, left }}
      onMouseDown={(e) => e.preventDefault()}
    >
      {state.items.length === 0 ? (
        <div className="slash-empty">{t('slashNoResults')}</div>
      ) : (
        state.items.map((item, i) => {
          const meta = SLASH_META[item.id]
          return (
            <button
              key={item.id}
              type="button"
              className={`slash-item${i === index ? ' active' : ''}`}
              onMouseEnter={() => setIndex(i)}
              onClick={() => state.command(item)}
            >
              {meta && <span className="slash-item-ico">{meta.ico}</span>}
              <span className="slash-item-label">{t(item.labelKey)}</span>
              {meta && <span className="slash-item-hint">{meta.hint}</span>}
            </button>
          )
        })
      )}
    </div>
  )
})
