import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { PrintDialog } from '../src/renderer/components/PrintDialog'

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true

afterEach(() => {
  vi.restoreAllMocks()
  delete (window as unknown as { desktop?: unknown }).desktop
})

describe('PrintDialog layout', () => {
  it('places print settings on the left and live preview on the right', () => {
    ;(window as unknown as { desktop: unknown }).desktop = {
      listPrinters: vi.fn().mockResolvedValue([]),
      print: vi.fn().mockResolvedValue({ ok: true }),
    }
    const container = document.createElement('div')
    document.body.appendChild(container)
    const root: Root = createRoot(container)
    try {
      act(() => {
        root.render(
          createElement(PrintDialog, {
            onClose: vi.fn(),
            setStatus: vi.fn(),
            editor: null,
          }),
        )
      })
      const body = container.querySelector('.print-dialog-body')
      expect(body).not.toBeNull()
      const children = [...body!.children].map((el) => el.className)
      expect(children).toEqual(['print-options', 'print-preview-pane'])
    } finally {
      act(() => root.unmount())
      container.remove()
    }
  })
})
