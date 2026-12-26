import {
  forwardRef,
  useEffect,
  useImperativeHandle,
  useLayoutEffect,
  useRef,
  useState,
} from 'react'
import { usePresence } from '@mifolio/ui'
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
  const lastStateRef = useRef<SlashMenuState | null>(null)
  const menuRef = useRef<HTMLDivElement>(null)
  const [pos, setPos] = useState<{
    left: number
    top: number
    placement: 'below' | 'above'
  } | null>(null)

  const isOpen = Boolean(state && state.clientRect)
  if (isOpen && state) lastStateRef.current = state
  const presence = usePresence(isOpen)
  const activeState = isOpen ? state : lastStateRef.current

  useLayoutEffect(() => {
    if (!presence.present || !activeState?.clientRect) return
    const rect = activeState.clientRect
    const el = menuRef.current
    const pad = 8
    const vw = typeof window !== 'undefined' ? window.innerWidth : 320 + pad * 2
    const vh = typeof window !== 'undefined' ? window.innerHeight : 720
    const w = el?.offsetWidth || Math.min(320, Math.max(0, vw - pad * 2))
    const h = el?.offsetHeight || Math.min(320, Math.max(44, activeState.items.length * 30 + 12))
    const left = Math.max(pad, Math.min(rect.left, vw - w - pad))
    const belowTop = rect.bottom + 4
    const flipped = belowTop + h > vh - pad && rect.top - 4 - h >= pad
    const top = flipped
      ? Math.max(pad, rect.top - 4 - h)
      : Math.max(pad, Math.min(belowTop, vh - h - pad))
    setPos({ left, top, placement: flipped ? 'above' : 'below' })
  }, [presence.present, activeState])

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

  if (!presence.present || !activeState || !activeState.clientRect) return null
  const rect = activeState.clientRect
  const edgePad = 8
  const vw = typeof window !== 'undefined' ? window.innerWidth : 320 + edgePad * 2
  const menuMaxW = Math.min(320, Math.max(0, vw - edgePad * 2))
  const fallbackLeft = Math.max(edgePad, Math.min(rect.left, vw - menuMaxW - edgePad))
  const left = pos?.left ?? fallbackLeft
  const top = pos?.top ?? rect.bottom + 4
  const placement = pos?.placement ?? 'below'

  return (
    <div
      ref={menuRef}
      className="slash-menu ui-motion-pop"
      data-state={presence.dataState}
      data-placement={placement}
      aria-hidden={presence.closing || undefined}
      style={{ position: 'fixed', top, left }}
      onMouseDown={(e) => e.preventDefault()}
    >
      {activeState.items.length === 0 ? (
        <div className="slash-empty">{t('slashNoResults')}</div>
      ) : (
        activeState.items.map((item, i) => {
          const meta = SLASH_META[item.id]
          return (
            <button
              key={item.id}
              type="button"
              className={`slash-item${i === index ? ' active' : ''}`}
              onMouseEnter={() => setIndex(i)}
              onClick={() => {
                if (!presence.closing) activeState.command(item)
              }}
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
