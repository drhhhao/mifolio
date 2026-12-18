// @vitest-environment jsdom
import { readFileSync } from 'node:fs'
import { URL as NodeURL } from 'node:url'
import { runInNewContext } from 'node:vm'
import ts from 'typescript'
import { afterEach, expect, it } from 'vitest'
import { createZoomWheelClassifier, officeZoomStep } from '@genoffice/ui'
import { MAX_SCALE, MIN_SCALE } from '../src/renderer/view-config'

// Execute the actual PDF wheel zoom effect from App.tsx so mouse notches and
// trackpad pinch regressions are caught directly against the renderer code.
const source = ts.createSourceFile(
  'App.tsx',
  readFileSync(new NodeURL('../src/renderer/App.tsx', import.meta.url), 'utf8'),
  ts.ScriptTarget.Latest,
  true,
  ts.ScriptKind.TSX,
)
let effect: ts.Expression | undefined
function visit(node: ts.Node): void {
  if (
    ts.isCallExpression(node) &&
    node.expression.getText(source) === 'useEffect' &&
    node.arguments[0]?.getText(source).includes("el.addEventListener('wheel', onWheel") &&
    node.arguments[0]?.getText(source).includes('zoomWheel.feed')
  ) {
    effect = node.arguments[0]
  }
  ts.forEachChild(node, visit)
}
visit(source)
if (!effect) throw new Error('PDF wheel zoom effect not found')
const effectJs = ts.transpile(`(${effect.getText(source)})`, { target: ts.ScriptTarget.ES2022 })
const cleanups: Array<() => void> = []

afterEach(() => {
  for (const cleanup of cleanups.splice(0)) cleanup()
  document.body.replaceChildren()
})

function harness(initial = 1) {
  const host = document.createElement('div')
  document.body.append(host)
  let scale = initial
  const layoutRef = { current: { scale: initial } }
  const queuedScaleRef = { current: null as number | null }
  const zoomAnchorRef = { current: null as unknown }
  const fitModeRef = { current: 'width' as string | null }
  const zoomWheelRef = { current: null as ReturnType<typeof createZoomWheelClassifier> | null }
  const clampScale = (s: number) => Math.min(MAX_SCALE, Math.max(MIN_SCALE, s))
  const environment = {
    scrollRef: { current: host },
    zoomWheelRef,
    createZoomWheelClassifier,
    officeZoomStep,
    MIN_SCALE,
    MAX_SCALE,
    clampScale,
    layoutRef,
    queuedScaleRef,
    zoomAnchorRef,
    fitModeRef,
    anchorZoomScroll: () => {},
    setScale: (next: number) => {
      scale = next
    },
  }
  const setup = runInNewContext(effectJs, environment)
  const dispose = setup()
  cleanups.push(dispose)
  return {
    scale: () => scale,
    wheel(deltaY: number, timeStamp: number, modifier: Partial<WheelEventInit> = {}) {
      const event = new WheelEvent('wheel', {
        deltaY,
        ctrlKey: true,
        bubbles: true,
        cancelable: true,
        clientX: 120,
        clientY: 160,
        ...modifier,
      })
      Object.defineProperty(event, 'timeStamp', { value: timeStamp })
      host.dispatchEvent(event)
      return event
    },
  }
}

it('steps smoothly by 10% per Windows mouse notch instead of jumping 60-72%', () => {
  const h = harness(1)
  expect(h.wheel(-120, 0).defaultPrevented).toBe(true)
  expect(h.scale()).toBe(1.1)
  expect(h.wheel(-120, 80).defaultPrevented).toBe(true)
  expect(h.scale()).toBe(1.2)
  expect(h.wheel(120, 160).defaultPrevented).toBe(true)
  expect(h.scale()).toBe(1.1)
})

it('preserves continuous exponential trackpad pinch zoom', () => {
  const h = harness(1)
  expect(h.wheel(-3.4, 0, { ctrlKey: true, metaKey: false }).defaultPrevented).toBe(true)
  expect(h.scale()).toBeCloseTo(Math.exp(0.034), 10)
})

it('clamps cleanly to PDF min/max zoom bounds', () => {
  const atMin = harness(MIN_SCALE)
  atMin.wheel(120, 0)
  expect(atMin.scale()).toBe(MIN_SCALE)

  const atMax = harness(MAX_SCALE)
  atMax.wheel(-120, 0)
  expect(atMax.scale()).toBe(MAX_SCALE)
})
