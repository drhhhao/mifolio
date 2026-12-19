/**
 * Eyedropper color sampling helper: prefers Chromium's native EyeDropper API
 * (available in Electron 43), falling back to an interactive canvas pixel-sampling
 * overlay (reading Stage/canvas pixels via getImageData) when EyeDropper is unavailable.
 */

export interface EyeDropperResult {
  sRGBHex: string
}

export interface EyeDropperInstance {
  open(options?: { signal?: AbortSignal }): Promise<EyeDropperResult>
}

export interface EyeDropperConstructor {
  new (): EyeDropperInstance
}

export interface PickEyedropperOptions {
  /** Optional provider returning a canvas to sample (e.g. Konva stage.toCanvas()) */
  getStageCanvas?: () => HTMLCanvasElement | null
  /** Optional AbortSignal to cancel picking programmatically */
  signal?: AbortSignal
}

/** Check whether the browser/Electron runtime exposes window.EyeDropper. */
export function isNativeEyeDropperSupported(): boolean {
  return (
    typeof window !== 'undefined' &&
    typeof (window as unknown as { EyeDropper?: EyeDropperConstructor }).EyeDropper === 'function'
  )
}

/** Normalize #rgb, #rrggbb, #rrggbbaa, or rgb(r, g, b) into lowercase #rrggbb. */
export function normalizeHexColor(raw: string): string | null {
  const s = raw.trim()
  const hex6 = /^#?([0-9a-fA-F]{6})(?:[0-9a-fA-F]{2})?$/.exec(s)
  if (hex6) return `#${hex6[1]!.toLowerCase()}`
  const hex3 = /^#?([0-9a-fA-F])([0-9a-fA-F])([0-9a-fA-F])$/.exec(s)
  if (hex3) return `#${hex3[1]}${hex3[1]}${hex3[2]}${hex3[2]}${hex3[3]}${hex3[3]}`.toLowerCase()
  const rgb = /^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)(?:\s*,\s*([0-9.]+))?\s*\)$/.exec(s)
  if (rgb) {
    const a = rgb[4] !== undefined ? parseFloat(rgb[4]) : 1
    if (a <= 0) return null
    const clampByte = (v: string) => Math.max(0, Math.min(255, parseInt(v, 10)))
    const h = (n: number) => n.toString(16).padStart(2, '0')
    return `#${h(clampByte(rgb[1]!))}${h(clampByte(rgb[2]!))}${h(clampByte(rgb[3]!))}`
  }
  return null
}

/** Sample a single pixel from a canvas at viewport coordinates (clientX, clientY). */
export function sampleCanvasPixel(
  canvas: HTMLCanvasElement,
  clientX: number,
  clientY: number,
): string | null {
  const rect = canvas.getBoundingClientRect()
  if (rect.width <= 0 || rect.height <= 0) return null
  if (clientX < rect.left || clientX > rect.right || clientY < rect.top || clientY > rect.bottom) {
    return null
  }
  const scaleX = canvas.width / rect.width
  const scaleY = canvas.height / rect.height
  const px = Math.min(canvas.width - 1, Math.max(0, Math.floor((clientX - rect.left) * scaleX)))
  const py = Math.min(canvas.height - 1, Math.max(0, Math.floor((clientY - rect.top) * scaleY)))
  const ctx = canvas.getContext('2d')
  if (!ctx) return null
  try {
    const data = ctx.getImageData(px, py, 1, 1).data
    if (data[3]! === 0) return null
    const h = (n: number) => n.toString(16).padStart(2, '0')
    return `#${h(data[0]!)}${h(data[1]!)}${h(data[2]!)}`
  } catch {
    return null
  }
}

/** Sample the topmost opaque canvas pixel at (clientX, clientY) across document canvases. */
export function sampleDocumentAtPoint(
  clientX: number,
  clientY: number,
  getStageCanvas?: () => HTMLCanvasElement | null,
): string | null {
  if (getStageCanvas) {
    const provided = getStageCanvas()
    if (provided) {
      const hit = sampleCanvasPixel(provided, clientX, clientY)
      if (hit) return hit
    }
  }
  const canvases = Array.from(document.querySelectorAll('canvas'))
  // Iterate top-most painted canvas first (DOM order last -> first)
  for (let i = canvases.length - 1; i >= 0; i--) {
    const hit = sampleCanvasPixel(canvases[i]!, clientX, clientY)
    if (hit) return hit
  }
  // Fallback to computed background color of the DOM element under the pointer
  if (typeof document.elementFromPoint === 'function') {
    let el = document.elementFromPoint(clientX, clientY) as HTMLElement | null
    while (el) {
      const bg = normalizeHexColor(window.getComputedStyle(el).backgroundColor)
      if (bg) return bg
      el = el.parentElement
    }
  }
  return null
}

/** Interactive fallback picker overlay that samples pixels on click and cancels on Escape. */
export function pickColorFromCanvasFallback(
  options: PickEyedropperOptions = {},
): Promise<string | null> {
  if (typeof document === 'undefined') return Promise.resolve(null)
  return new Promise((resolve) => {
    const overlay = document.createElement('div')
    overlay.setAttribute('data-eyedropper-overlay', 'true')
    overlay.style.position = 'fixed'
    overlay.style.inset = '0'
    overlay.style.zIndex = '99999'
    overlay.style.cursor = 'crosshair'
    overlay.style.background = 'transparent'

    let settled = false
    const finish = (hex: string | null) => {
      if (settled) return
      settled = true
      window.removeEventListener('keydown', onKey, true)
      options.signal?.removeEventListener('abort', onAbort)
      overlay.remove()
      resolve(hex)
    }

    const onKey = (ev: KeyboardEvent) => {
      if (ev.key === 'Escape') {
        ev.preventDefault()
        ev.stopPropagation()
        finish(null)
      }
    }

    const onAbort = () => finish(null)

    overlay.addEventListener('mousedown', (ev) => {
      ev.preventDefault()
      ev.stopPropagation()
      if (ev.button !== 0) {
        finish(null)
        return
      }
      overlay.style.pointerEvents = 'none'
      const hex = sampleDocumentAtPoint(ev.clientX, ev.clientY, options.getStageCanvas)
      finish(hex)
    })

    if (options.signal?.aborted) {
      resolve(null)
      return
    }
    options.signal?.addEventListener('abort', onAbort, { once: true })
    window.addEventListener('keydown', onKey, true)
    document.body.appendChild(overlay)
  })
}

/**
 * Pick a color from the screen or canvas. Uses native window.EyeDropper when available
 * and falls back to sampling stage/document canvas pixels via getImageData.
 */
export async function pickColorWithEyedropper(
  options: PickEyedropperOptions = {},
): Promise<string | null> {
  if (isNativeEyeDropperSupported()) {
    const Ctor = (window as unknown as { EyeDropper: EyeDropperConstructor }).EyeDropper
    try {
      const result = await new Ctor().open(options.signal ? { signal: options.signal } : undefined)
      return normalizeHexColor(result.sRGBHex)
    } catch {
      return null
    }
  }
  return pickColorFromCanvasFallback(options)
}
