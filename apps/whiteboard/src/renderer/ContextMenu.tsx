import { useLayoutEffect, useRef, useState, type KeyboardEvent } from 'react'
import type { Point } from '../shared/board'
import { Icon, type IconName } from './icons'
import { menuOrigin, menuPlace, rowChosen, type MenuOrigin } from './context-menu'

export interface MenuItem {
  key: string
  icon: IconName
  label: string
  shortcut?: string
  disabled?: boolean
  action(): void
}

export function ContextMenu({
  at,
  sections,
  label,
  close,
  dataState = 'open',
}: {
  at: Point
  sections: MenuItem[][]
  label: string
  close(): void
  dataState?: 'open' | 'closing'
}) {
  const menu = useRef<HTMLDivElement>(null)
  const [place, setPlace] = useState(at)
  const [origin, setOrigin] = useState<MenuOrigin>('top-left')
  // the lift of the long-press that opened the menu can arrive as a click on a row under the finger
  const pressed = useRef(false)
  useLayoutEffect(() => {
    const element = menu.current
    const room = element?.offsetParent
    if (!element || !room) return
    const size = { width: element.offsetWidth, height: element.offsetHeight }
    const nextPlace = menuPlace(at, size, { width: room.clientWidth, height: room.clientHeight })
    setPlace(nextPlace)
    setOrigin(menuOrigin(at, nextPlace, size))
    if (dataState !== 'closing') element.focus()
  }, [at, dataState])

  function step(event: KeyboardEvent<HTMLDivElement>) {
    const forward = event.key === 'ArrowDown' || event.key === 'Home'
    if (!forward && event.key !== 'ArrowUp' && event.key !== 'End') return
    event.preventDefault()
    const rows = Array.from(
      menu.current?.querySelectorAll<HTMLButtonElement>('button:not(:disabled)') ?? [],
    )
    if (!rows.length) return
    const from = rows.indexOf(document.activeElement as HTMLButtonElement)
    const next =
      event.key === 'Home'
        ? 0
        : event.key === 'End'
          ? rows.length - 1
          : from < 0
            ? forward
              ? 0
              : rows.length - 1
            : (from + (forward ? 1 : -1) + rows.length) % rows.length
    rows[next].focus()
  }

  return (
    <div
      className="panel context-menu ui-motion-pop"
      data-state={dataState}
      data-origin={origin}
      aria-hidden={dataState === 'closing' || undefined}
      role="menu"
      aria-label={label}
      tabIndex={-1}
      ref={menu}
      style={{ left: place.x, top: place.y }}
      onKeyDown={step}
      onPointerDown={() => (pressed.current = true)}
      onContextMenu={(event) => event.preventDefault()}
    >
      {sections
        .filter((rows) => rows.length)
        .map((rows, index) => (
          <div className="menu-section" role="none" key={index}>
            {rows.map((row) => (
              <button
                className={row.key === 'delete' ? 'panel-row danger' : 'panel-row'}
                role="menuitem"
                type="button"
                key={row.key}
                disabled={row.disabled}
                onClick={(event) => {
                  if (!rowChosen(event.detail, pressed.current)) return
                  close()
                  row.action()
                }}
              >
                <Icon name={row.icon} />
                {row.label}
                {row.shortcut && <kbd>{row.shortcut}</kbd>}
              </button>
            ))}
          </div>
        ))}
    </div>
  )
}
