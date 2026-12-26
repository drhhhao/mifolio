/**
 * PowerPoint-style paste-options floater: a small clipboard button sitting on
 * the just-pasted slide's thumbnail. Its menu re-runs the paste with another
 * mode (keep source formatting / use destination theme / paste as picture).
 */
import React, { useEffect, useRef, useState } from 'react'
import { useEscOverlay } from '../esc-overlay'
import type { PasteSlideMode } from '../../shared/ipc'
import { ContextMenu, type CtxItem } from './ContextMenu'
import { IconPaste } from './icons'
import { CaretChevron, usePresenceValue } from './PresenceSlot'
import { t } from '../i18n/locale'

interface Props {
  mode: PasteSlideMode
  onSelect: (mode: PasteSlideMode) => void
  onDismiss: () => void
  dataState?: 'open' | 'closing'
}

export function PasteOptionsFloater({ mode, onSelect, onDismiss, dataState = 'open' }: Props) {
  useEscOverlay(dataState !== 'closing')
  const btnRef = useRef<HTMLButtonElement>(null)
  const [menuPos, setMenuPos] = useState<{ x: number; y: number } | null>(null)
  const menuPresence = usePresenceValue(menuPos)

  // Escape with the menu closed dismisses the whole floater (the open menu's own
  // Escape handler only closes the menu)
  useEffect(() => {
    if (menuPos || dataState === 'closing') return
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onDismiss()
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [menuPos, onDismiss, dataState])

  const mark = (m: PasteSlideMode) => (m === mode ? '✓ ' : '\u2003 ')
  const items: CtxItem[] = [
    {
      label: `${mark('source')}${t('appPasteOptSource')}`,
      onClick: () => onSelect('source'),
    },
    {
      label: `${mark('theme')}${t('appPasteOptTheme')}`,
      onClick: () => onSelect('theme'),
    },
    {
      label: `${mark('picture')}${t('appCtxPasteSlideAsPicture')}`,
      onClick: () => onSelect('picture'),
    },
  ]

  return (
    <>
      <button
        ref={btnRef}
        className="paste-floater-btn"
        data-state={dataState}
        data-tip={t('appPasteOptions')}
        aria-label={t('appPasteOptions')}
        aria-haspopup="menu"
        aria-expanded={!!menuPos}
        // The thumbnail behind is clickable and draggable: don't select the page or start a drag
        draggable={false}
        onMouseDown={(e) => e.stopPropagation()}
        onClick={(e) => {
          e.stopPropagation()
          if (menuPos) {
            setMenuPos(null)
            return
          }
          const r = btnRef.current?.getBoundingClientRect()
          if (r) setMenuPos({ x: r.left, y: r.bottom + 4 })
        }}
        onContextMenu={(e) => {
          e.preventDefault()
          e.stopPropagation()
        }}
      >
        <IconPaste size={14} />
        <span className="paste-floater-caret" aria-hidden="true">
          <CaretChevron size={9} />
        </span>
      </button>
      {menuPresence.present && menuPresence.value && (
        <ContextMenu
          x={menuPresence.value.x}
          y={menuPresence.value.y}
          items={items}
          dataState={menuPresence.dataState}
          onClose={() => setMenuPos(null)}
        />
      )}
    </>
  )
}
