import {
  forwardRef,
  useEffect,
  useImperativeHandle,
  useLayoutEffect,
  useRef,
  useState,
} from 'react'
import { usePresence } from '@mifolio/ui'
import type { WikiSuggestState } from '../editor/wikiSuggest'
import { useI18n } from '../i18n/locale'

export interface WikiSuggestMenuHandle {
  handleKey(event: KeyboardEvent): boolean
}

interface Props {
  state: WikiSuggestState | null
  onDismiss: () => void
}

const NO_ITEMS: WikiSuggestState['items'] = []

/**
 * The `[[` suggester's popup: vault notes, shallowest first, filtered live,
 * and — while the query names something no note has — a last row that creates
 * that note (Obsidian's "Create new note"), keyboard and click both fine.
 * After a `#` the rows are the target's headings (`##`-glyphed) or its
 * `^block` ids with a line of context.
 */
export const WikiSuggestMenu = forwardRef<WikiSuggestMenuHandle, Props>(function WikiSuggestMenu(
  { state, onDismiss },
  ref,
) {
  const { t } = useI18n()
  const [index, setIndex] = useState(0)
  const lastStateRef = useRef<WikiSuggestState | null>(null)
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
    const h =
      el?.offsetHeight || Math.min(320, Math.max(44, (activeState.items.length + 1) * 30 + 12))
    const left = Math.max(pad, Math.min(rect.left, vw - w - pad))
    const belowTop = rect.bottom + 4
    const flipped = belowTop + h > vh - pad && rect.top - 4 - h >= pad
    const top = flipped
      ? Math.max(pad, rect.top - 4 - h)
      : Math.max(pad, Math.min(belowTop, vh - h - pad))
    setPos({ left, top, placement: flipped ? 'above' : 'below' })
  }, [presence.present, activeState])

  const items = state?.items ?? NO_ITEMS
  const canCreate = (state?.createName ?? '') !== ''
  const count = items.length + (canCreate ? 1 : 0)

  const renderItems = activeState?.items ?? NO_ITEMS
  const renderCanCreate = (activeState?.createName ?? '') !== ''
  const renderCreateAt = renderItems.length
  const renderCount = renderItems.length + (renderCanCreate ? 1 : 0)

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
          const item = items[index]
          if (item) state.command(item)
          else if (canCreate) state.create()
          return true
        }
        if (event.key === 'Escape') {
          onDismiss()
          return true
        }
        return false
      },
    }),
    [state, index, count, items, canCreate, onDismiss],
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
      className="slash-menu wiki-suggest ui-motion-pop"
      data-state={presence.dataState}
      data-placement={placement}
      aria-hidden={presence.closing || undefined}
      style={{ position: 'fixed', top, left }}
      onMouseDown={(e) => e.preventDefault()}
    >
      {renderCount === 0 ? (
        <div className="slash-empty">{t('slashNoResults')}</div>
      ) : (
        <>
          {renderItems.map((item, i) => {
            const row =
              item.kind === 'note'
                ? {
                    ico: '[[',
                    name: item.entry.name,
                    path: item.entry.relPath,
                    title: item.entry.relPath,
                  }
                : item.kind === 'heading'
                  ? { ico: '##', name: item.text, path: '#'.repeat(item.level), title: item.text }
                  : { ico: '^', name: `^${item.id}`, path: item.text, title: item.text }
            return (
              <button
                key={`${item.kind}:${i}`}
                type="button"
                className={`slash-item wiki-suggest-item${i === index ? ' active' : ''}`}
                title={row.title}
                onMouseEnter={() => setIndex(i)}
                onClick={() => {
                  if (!presence.closing) activeState.command(item)
                }}
              >
                <span className="slash-item-ico">{row.ico}</span>
                <span className="wiki-suggest-name">{row.name}</span>
                <span className="wiki-suggest-path">{row.path}</span>
              </button>
            )
          })}
          {renderCanCreate && (
            <button
              type="button"
              className={`slash-item wiki-suggest-item${renderCreateAt === index ? ' active' : ''}`}
              title={activeState.createName}
              onMouseEnter={() => setIndex(renderCreateAt)}
              onClick={() => {
                if (!presence.closing) activeState.create()
              }}
            >
              <span className="slash-item-ico">+</span>
              <span className="wiki-suggest-name">{t('suggestCreateNote')}</span>
              <span className="wiki-suggest-path">{activeState.createName}</span>
            </button>
          )}
        </>
      )}
    </div>
  )
})
