import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

/**
 * Detached editor windows (src/main/detached-windows.ts): the open-documents
 * listing, the per-kind unsaved-changes guard, tear-off (a window steered by
 * the shell's held pointer) and docking a natively dragged window back onto
 * the shell strip. Electron and the app mains are faked.
 */

const instances: FakeWindow[] = []

class FakeWindow {
  destroyed = false
  title: string
  shown: boolean
  autoHideMenuBar?: boolean
  position: [number, number]
  size: [number, number]
  handlers = new Map<string, (...args: never[]) => void>()
  contentView = { addChildView: vi.fn(), removeChildView: vi.fn() }
  setMenuBarVisibility = vi.fn()

  constructor(opts: {
    title?: string
    show?: boolean
    x?: number
    y?: number
    width?: number
    height?: number
    autoHideMenuBar?: boolean
  }) {
    this.title = opts.title ?? ''
    this.shown = opts.show !== false
    this.autoHideMenuBar = opts.autoHideMenuBar
    this.position = [opts.x ?? 0, opts.y ?? 0]
    this.size = [opts.width ?? 800, opts.height ?? 600]
    instances.push(this)
  }

  on = (event: string, fn: (...args: never[]) => void): void => {
    this.handlers.set(event, fn)
  }

  emit(event: string, ...args: unknown[]): void {
    this.handlers.get(event)?.(...(args as never[]))
  }

  isDestroyed = (): boolean => this.destroyed
  isMinimized = (): boolean => false
  isVisible = (): boolean => this.shown && !this.destroyed
  restore = vi.fn()
  show = vi.fn(() => {
    this.shown = true
  })
  showInactive = vi.fn(() => {
    this.shown = true
  })
  focus = vi.fn()
  getContentBounds = (): { x: number; y: number; width: number; height: number } => ({
    x: this.position[0],
    y: this.position[1] + 28,
    width: 100,
    height: 100,
  })
  getPosition = (): [number, number] => this.position
  // like Windows at a 150% display scale: every setPosition rounds the size up a pixel
  setPosition = vi.fn((x: number, y: number) => {
    this.position = [x, y]
    this.size = [this.size[0] + 1, this.size[1] + 1]
  })
  getSize = (): [number, number] => this.size
  opacity = 1
  getOpacity = (): number => this.opacity
  setOpacity = vi.fn((o: number) => {
    this.opacity = o
  })
  setBounds = vi.fn((b: { x: number; y: number; width: number; height: number }) => {
    this.position = [b.x, b.y]
    this.size = [b.width, b.height]
  })
  setTitle = (title: string): void => {
    this.title = title
  }

  getTitle = (): string => {
    if (this.destroyed) throw new Error('window destroyed')
    return this.title
  }

  focused = false
  isFocused = (): boolean => this.focused
  destroy = (): void => {
    this.destroyed = true
    this.emit('closed')
  }
}

const cursor = { x: 0, y: 0 }
const workArea = { x: 0, y: 0, width: 2000, height: 1200 }

vi.mock('electron', () => ({
  app: { on: vi.fn(), quit: vi.fn() },
  BrowserWindow: FakeWindow,
  screen: {
    getCursorScreenPoint: () => ({ ...cursor }),
    getDisplayNearestPoint: () => ({ workArea }),
  },
}))

vi.mock('../../docs/src/main/docs-main', () => ({
  docsQueryDirty: vi.fn(() => Promise.resolve(false)),
  requestDocsClose: vi.fn(() => Promise.resolve(true)),
  setActiveDocsResolver: vi.fn(),
  teardownDocsRenderer: vi.fn(),
}))

vi.mock('../../sheets/src/main/sheets-main', () => ({
  requestSheetsClose: vi.fn(() => Promise.resolve(true)),
  setActiveSheetsWebContents: vi.fn(),
  sheetsPendingEditCount: vi.fn(() => 0),
  resetSheetsShuttingDown: vi.fn(),
}))

vi.mock('../../slides/src/main/slides-main', () => ({
  requestSlidesClose: vi.fn(() => Promise.resolve(true)),
  setActiveSlidesWebContents: vi.fn(),
  slidesIsDirty: vi.fn(() => false),
}))

vi.mock('../../pdf/src/main/pdf-main', () => ({
  pdfIsDirty: vi.fn(() => false),
  requestPdfClose: vi.fn(() => Promise.resolve(true)),
}))

vi.mock('../../markdown/src/main/markdown-main', () => ({
  markdownIsDirty: vi.fn(() => false),
  requestMarkdownClose: vi.fn(() => Promise.resolve(true)),
}))

vi.mock('../../html/src/main/html-main', () => ({
  htmlIsDirty: vi.fn(() => false),
  requestHtmlClose: vi.fn(() => Promise.resolve(true)),
}))

vi.mock('../src/main/tab-manager', () => ({
  canonicalPath: (p: string) => p.toLowerCase(),
}))

type DetachedModule = typeof import('../src/main/detached-windows')

let detached: DetachedModule

function fakeView(id: number) {
  return {
    webContents: {
      id,
      isDestroyed: () => false,
      focus: vi.fn(),
      close: vi.fn(),
    },
    setBounds: vi.fn(),
    setVisible: vi.fn(),
  }
}

const flush = () => new Promise((resolve) => setTimeout(resolve, 0))

beforeEach(async () => {
  vi.resetModules()
  instances.length = 0
  cursor.x = 0
  cursor.y = 0
  detached = await import('../src/main/detached-windows')
})

afterEach(() => {
  vi.useRealTimers()
})

describe('detachedOpenDocuments', () => {
  it('lists live windows', async () => {
    detached.createDetachedEditorWindow({
      view: fakeView(22) as never,
      kind: 'sheets',
      title: 'b',
      filePath: 'C:/docs/b.txt',
      applyMenuFor: () => {},
    })
    const docs = await detached.detachedOpenDocuments()
    expect(docs.map((d) => d.id)).toEqual(['detached:22'])
  })

  it('skips windows destroyed during the async dirty check', async () => {
    detached.createDetachedEditorWindow({
      view: fakeView(31) as never,
      kind: 'docs',
      title: 'c',
      filePath: 'C:/docs/c.txt',
      applyMenuFor: () => {},
    })
    const win = instances[0]!
    const { docsQueryDirty } = await import('../../docs/src/main/docs-main')
    vi.mocked(docsQueryDirty).mockImplementationOnce(async () => {
      win.destroyed = true
      return false
    })
    await expect(detached.detachedOpenDocuments()).resolves.toEqual([])
  })

  it('reports dirtiness for every kind through its own family', async () => {
    const { pdfIsDirty } = await import('../../pdf/src/main/pdf-main')
    const { slidesIsDirty } = await import('../../slides/src/main/slides-main')
    vi.mocked(pdfIsDirty).mockReturnValue(true)
    vi.mocked(slidesIsDirty).mockReturnValue(false)
    detached.createDetachedEditorWindow({
      view: fakeView(1) as never,
      kind: 'pdf',
      title: 'scan.pdf',
      applyMenuFor: () => {},
    })
    detached.createDetachedEditorWindow({
      view: fakeView(2) as never,
      kind: 'slides',
      title: 'deck.pptx',
      applyMenuFor: () => {},
    })
    const docs = await detached.detachedOpenDocuments()
    expect(docs.map((d) => [d.kind, d.dirty])).toEqual([
      ['pdf', true],
      ['slides', false],
    ])
  })
})

describe('close guard', () => {
  it('closes a clean window of any kind without a prompt and releases the renderer', async () => {
    const view = fakeView(5)
    detached.createDetachedEditorWindow({
      view: view as never,
      kind: 'markdown',
      title: 'notes.md',
      applyMenuFor: () => {},
    })
    const win = instances[0]!
    const event = { preventDefault: vi.fn() }
    win.emit('close', event)
    expect(event.preventDefault).toHaveBeenCalled()
    await flush()
    const { requestMarkdownClose } = await import('../../markdown/src/main/markdown-main')
    expect(requestMarkdownClose).not.toHaveBeenCalled()
    expect(win.destroyed).toBe(true)
    expect(win.contentView.removeChildView).toHaveBeenCalled()
    expect(view.webContents.close).toHaveBeenCalled()
  })

  it('asks the owning family when the document is dirty and keeps the window on cancel', async () => {
    const { htmlIsDirty, requestHtmlClose } = await import('../../html/src/main/html-main')
    vi.mocked(htmlIsDirty).mockReturnValue(true)
    vi.mocked(requestHtmlClose).mockResolvedValueOnce(false)
    const view = fakeView(6)
    detached.createDetachedEditorWindow({
      view: view as never,
      kind: 'html',
      title: 'page.html',
      applyMenuFor: () => {},
    })
    const win = instances[0]!
    win.emit('close', { preventDefault: vi.fn() })
    await flush()
    expect(requestHtmlClose).toHaveBeenCalledWith(view.webContents, win)
    expect(win.destroyed).toBe(false)
    expect(view.webContents.close).not.toHaveBeenCalled()

    vi.mocked(requestHtmlClose).mockResolvedValueOnce(true)
    win.emit('close', { preventDefault: vi.fn() })
    await flush()
    expect(win.destroyed).toBe(true)
  })

  // app.quit() runs before-quit, then closes every window in the same pass
  const beginQuit = async () => {
    const { app } = await import('electron')
    // the shell window's guard creates the tracker at startup
    ;(await import('../src/main/window-close-guard')).shellQuitTracker()
    // the tracker of this test's module instance registered last
    const registered = vi.mocked(app.on).mock.calls.filter(([name]) => name === 'before-quit')
    vi.mocked(app.quit).mockClear()
    ;(registered[registered.length - 1]![1] as () => void)()
    return app
  }
  const openClean = (id: number) => {
    detached.createDetachedEditorWindow({
      view: fakeView(id) as never,
      kind: 'docs',
      title: `${id}.docx`,
      applyMenuFor: () => {},
    })
    return instances[instances.length - 1]!
  }

  it('a quit that this window cancelled is issued again once the window may close', async () => {
    const win = openClean(8)
    const app = await beginQuit()
    win.emit('close', { preventDefault: vi.fn() })
    await flush()
    expect(win.destroyed).toBe(true)
    expect(app.quit).toHaveBeenCalledTimes(1)
  })

  it('closing the window alone quits nothing', async () => {
    const win = openClean(9)
    const { app } = await import('electron')
    vi.mocked(app.quit).mockClear()
    win.emit('close', { preventDefault: vi.fn() })
    await flush()
    expect(win.destroyed).toBe(true)
    expect(app.quit).not.toHaveBeenCalled()
  })

  it('a denied prompt leaves the quit cancelled, also for a later close', async () => {
    const { docsQueryDirty, requestDocsClose } = await import('../../docs/src/main/docs-main')
    vi.mocked(docsQueryDirty).mockResolvedValueOnce(true).mockResolvedValueOnce(true)
    vi.mocked(requestDocsClose).mockResolvedValueOnce(false)
    const win = openClean(10)
    const app = await beginQuit()
    win.emit('close', { preventDefault: vi.fn() })
    await flush()
    expect(win.destroyed).toBe(false)
    expect(app.quit).not.toHaveBeenCalled()

    vi.mocked(requestDocsClose).mockResolvedValueOnce(true)
    win.emit('close', { preventDefault: vi.fn() })
    await flush()
    expect(win.destroyed).toBe(true)
    expect(app.quit).not.toHaveBeenCalled()
  })

  it('with two windows the quit goes through after the second one has answered', async () => {
    const { docsQueryDirty, requestDocsClose } = await import('../../docs/src/main/docs-main')
    vi.mocked(docsQueryDirty).mockResolvedValueOnce(true).mockResolvedValueOnce(true)
    let answerSecond = (_ok: boolean): void => {}
    vi.mocked(requestDocsClose)
      .mockResolvedValueOnce(true)
      .mockReturnValueOnce(new Promise<boolean>((resolve) => (answerSecond = resolve)))
    const first = openClean(11)
    const second = openClean(12)
    const app = await beginQuit()
    first.emit('close', { preventDefault: vi.fn() })
    second.emit('close', { preventDefault: vi.fn() })
    await flush()
    expect(first.destroyed).toBe(true)
    expect(app.quit).toHaveBeenCalledTimes(1)
    // that quit reaches the second window while its prompt is still open
    const again = { preventDefault: vi.fn() }
    second.emit('close', again)
    expect(again.preventDefault).toHaveBeenCalled()
    answerSecond(true)
    await flush()
    expect(second.destroyed).toBe(true)
    expect(app.quit).toHaveBeenCalledTimes(2)
  })

  it('docs never has its webContents closed: the teardown path owns it', async () => {
    const { teardownDocsRenderer } = await import('../../docs/src/main/docs-main')
    const view = fakeView(7)
    detached.createDetachedEditorWindow({
      view: view as never,
      kind: 'docs',
      title: 'a.docx',
      applyMenuFor: () => {},
    })
    expect(detached.closeDetachedWithoutPrompt('detached:7')).toBe(true)
    expect(teardownDocsRenderer).toHaveBeenCalledWith(view.webContents)
    expect(view.webContents.close).not.toHaveBeenCalled()
    expect(detached.isDetachedTabId('detached:7')).toBe(false)
  })
})

describe('focused window as menu target', () => {
  it('resolves the focused detached document with its kind and file', () => {
    detached.createDetachedEditorWindow({
      view: fakeView(8) as never,
      kind: 'pdf',
      title: 'scan.pdf',
      filePath: '/tmp/scan.pdf',
      applyMenuFor: () => {},
    })
    expect(detached.focusedDetachedTab()).toBeUndefined()
    instances[0]!.focused = true
    expect(detached.focusedDetachedTab()).toMatchObject({
      id: 'detached:8',
      kind: 'pdf',
      filePath: '/tmp/scan.pdf',
    })
    expect(detached.focusedDetachedKind()).toBe('pdf')
  })

  it('lists the windows of a kind for window switching, with the one that has the keys', () => {
    for (const [id, kind] of [
      [21, 'docs'],
      [22, 'sheets'],
      [23, 'docs'],
    ] as const) {
      detached.createDetachedEditorWindow({
        view: fakeView(id) as never,
        kind,
        title: `window ${id}`,
        applyMenuFor: () => {},
      })
    }
    instances.at(-1)!.focused = true
    expect(detached.detachedTabsOf('docs')).toEqual([
      { id: 'detached:21', title: 'window 21', focused: false },
      { id: 'detached:23', title: 'window 23', focused: true },
    ])
  })

  it('claims the slides menu target on focus', async () => {
    const { setActiveSlidesWebContents } = await import('../../slides/src/main/slides-main')
    const view = fakeView(9)
    const applyMenuFor = vi.fn()
    detached.createDetachedEditorWindow({
      view: view as never,
      kind: 'slides',
      title: 'deck.pptx',
      applyMenuFor,
    })
    instances[0]!.emit('focus')
    expect(setActiveSlidesWebContents).toHaveBeenCalledWith(view.webContents)
    expect(applyMenuFor).toHaveBeenCalledWith('slides')
  })
})

describe('tear-off', () => {
  it('creates the window under the pointer without focus and steers it with the pointer', () => {
    const view = fakeView(10)
    detached.createDetachedEditorWindow({
      view: view as never,
      kind: 'sheets',
      title: 'x.xlsx',
      applyMenuFor: () => {},
      tearOffAt: { x: 500, y: 300 },
    })
    const win = instances[0]!
    expect(win.showInactive).toHaveBeenCalled()
    expect(win.focus).not.toHaveBeenCalled()
    expect(view.webContents.focus).not.toHaveBeenCalled()
    // the pointer lands inside the title bar: a bit right of and below the origin
    const [x0, y0] = win.position
    expect(x0).toBeLessThan(500)
    expect(y0).toBeLessThan(300)
    expect(detached.isTearingOff()).toBe(true)

    const [w0, h0] = win.size
    detached.dragTornWindow(560, 340)
    expect(win.setBounds).toHaveBeenLastCalledWith({
      x: x0 + 60,
      y: y0 + 40,
      width: w0,
      height: h0,
    })

    // steered to the screen edge: a (-0.5, 0) offset must not reach Electron as -0
    detached.dragTornWindow(500 - x0 - 0.25, 300 - y0 - 0.25)
    const { x: ex, y: ey } = win.setBounds.mock.lastCall![0]
    expect(Object.is(ex, -0)).toBe(false)
    expect(Object.is(ey, -0)).toBe(false)
    expect([ex, ey]).toEqual([0, 0])

    detached.endTornDrag()
    expect(win.focus).toHaveBeenCalled()
    expect(view.webContents.focus).toHaveBeenCalled()
    expect(detached.isTearingOff()).toBe(false)
    // an ordinary detached window now: steering is over
    win.setBounds.mockClear()
    detached.dragTornWindow(600, 400)
    expect(win.setBounds).not.toHaveBeenCalled()
    expect(win.setPosition).not.toHaveBeenCalled()
  })

  it('keeps the torn-off size however long the pointer steers or rests', () => {
    detached.createDetachedEditorWindow({
      view: fakeView(13) as never,
      kind: 'docs',
      title: 'b.docx',
      applyMenuFor: () => {},
      tearOffAt: { x: 900, y: 600 },
    })
    const win = instances[0]!
    const size = [...win.size]
    // a hand held still jitters a pixel at a time
    for (let i = 0; i < 200; i++) detached.dragTornWindow(900 + (i % 2), 600 + (i % 3))
    expect(win.size).toEqual(size)
    expect(win.setPosition).not.toHaveBeenCalled()
    // a pointer that has not moved the window steers nothing: no synthetic-move loop
    win.setBounds.mockClear()
    detached.dragTornWindow(905, 605)
    detached.dragTornWindow(905, 605)
    expect(win.setBounds).toHaveBeenCalledTimes(1)
  })

  it('fades the torn-off window as the strip reports a dock zone and restores it on release', () => {
    vi.useFakeTimers()
    detached.createDetachedEditorWindow({
      view: fakeView(24) as never,
      kind: 'docs',
      title: 'a.docx',
      applyMenuFor: () => {},
      tearOffAt: { x: 500, y: 300 },
    })
    const win = instances[0]!
    detached.dragTornWindow(520, 320, 'on')
    vi.advanceTimersByTime(100)
    expect(win.opacity).toBeCloseTo(0.12)
    detached.dragTornWindow(520, 420, null)
    expect(win.opacity).toBe(1)
    detached.dragTornWindow(520, 330, 'near')
    vi.advanceTimersByTime(100)
    expect(win.opacity).toBeCloseTo(0.85)
    detached.endTornDrag()
    expect(win.opacity).toBe(1)
  })

  it('keeps the window on the pointer display', () => {
    detached.createDetachedEditorWindow({
      view: fakeView(11) as never,
      kind: 'docs',
      title: 'a.docx',
      applyMenuFor: () => {},
      tearOffAt: { x: 10, y: 5 },
    })
    expect(instances[0]!.position).toEqual([workArea.x, workArea.y])
  })

  it('takeTornTab hands the live view back and destroys the window without a prompt', () => {
    const view = fakeView(12)
    detached.createDetachedEditorWindow({
      view: view as never,
      kind: 'pdf',
      title: 'scan.pdf',
      filePath: '/tmp/scan.pdf',
      applyMenuFor: () => {},
      tearOffAt: { x: 500, y: 300 },
    })
    const win = instances[0]!
    const tab = detached.takeTornTab()
    expect(tab).toMatchObject({ kind: 'pdf', title: 'scan.pdf', filePath: '/tmp/scan.pdf' })
    expect(tab!.view).toBe(view)
    expect(win.contentView.removeChildView).toHaveBeenCalledWith(view)
    expect(win.destroyed).toBe(true)
    expect(view.webContents.close).not.toHaveBeenCalled()
    expect(detached.isDetachedTabId('detached:12')).toBe(false)
    expect(detached.takeTornTab()).toBeNull()
  })

  it('a torn-off window does not dock through the native-drag path', () => {
    const host = {
      band: vi.fn(() => ({ x: 0, y: 0, width: 2000, height: 56 })),
      preview: vi.fn(),
      dock: vi.fn(),
    }
    detached.setDockHost(host)
    detached.createDetachedEditorWindow({
      view: fakeView(13) as never,
      kind: 'docs',
      title: 'a.docx',
      applyMenuFor: () => {},
      tearOffAt: { x: 500, y: 20 },
    })
    cursor.x = 500
    cursor.y = 20
    instances[0]!.emit('move')
    expect(host.preview).not.toHaveBeenCalled()
  })
})

describe('releaseDetachedOf', () => {
  it('hands back every window of the kind with its live view and leaves the other kinds open', () => {
    const views = [fakeView(21), fakeView(22), fakeView(23)]
    const open = (view: (typeof views)[number], kind: 'docs' | 'pdf', title: string) =>
      detached.createDetachedEditorWindow({
        view: view as never,
        kind,
        title,
        filePath: `/tmp/${title}`,
        applyMenuFor: () => {},
      })
    open(views[0]!, 'docs', 'a.docx')
    open(views[1]!, 'pdf', 'scan.pdf')
    open(views[2]!, 'docs', 'b.docx')

    const tabs = detached.releaseDetachedOf('docs')
    expect(tabs.map((tab) => tab.title)).toEqual(['a.docx', 'b.docx'])
    expect(tabs.map((tab) => tab.view)).toEqual([views[0], views[2]])
    expect(tabs[0]).toMatchObject({ kind: 'docs', filePath: '/tmp/a.docx' })
    expect(instances.map((win) => win.destroyed)).toEqual([true, false, true])
    expect(instances[0]!.contentView.removeChildView).toHaveBeenCalledWith(views[0])
    // the renderers stay alive: nothing was closed or asked to save
    for (const view of views) expect(view.webContents.close).not.toHaveBeenCalled()
    expect(detached.isDetachedTabId('detached:21')).toBe(false)
    expect(detached.isDetachedTabId('detached:22')).toBe(true)
    expect(detached.releaseDetachedOf('docs')).toEqual([])
  })
})

describe('docking a natively dragged window', () => {
  const band = { x: 100, y: 200 - 8, width: 1000, height: 56 }
  const realPlatform = process.platform
  const onPlatform = (platform: NodeJS.Platform) =>
    Object.defineProperty(process, 'platform', { value: platform, configurable: true })
  // macOS reports no release, so resting over the strip docks there; the
  // Windows-only release path is covered by its own tests below
  beforeEach(() => onPlatform('darwin'))
  afterEach(() => onPlatform(realPlatform))

  function host() {
    return { band: vi.fn(() => band), preview: vi.fn(), dock: vi.fn() }
  }
  const onStrip = (x: number) => expect.objectContaining({ x, zone: 'on' })
  /** Windows: the user grabs the window and moves it off its start */
  const dragByHand = (win: FakeWindow) => {
    win.emit('will-move')
    win.position = [win.position[0] + 300, win.position[1] - 200]
  }

  it('on Windows, Esc puts the window back and does not dock over the strip', () => {
    onPlatform('win32')
    vi.useFakeTimers()
    const h = host()
    detached.setDockHost(h)
    detached.createDetachedEditorWindow({
      view: fakeView(25) as never,
      kind: 'docs',
      title: 'a.docx',
      applyMenuFor: () => {},
    })
    const win = instances[0]!
    const start = [...win.position] as [number, number]
    cursor.x = 400
    cursor.y = 210
    dragByHand(win)
    win.emit('move')
    expect(h.preview).toHaveBeenLastCalledWith(onStrip(300))
    // Esc: Windows moves the window back to where the drag started
    win.position = start
    win.emit('moved')
    vi.advanceTimersByTime(100)
    expect(h.dock).not.toHaveBeenCalled()
    expect(h.preview).toHaveBeenLastCalledWith(null)
    expect(win.opacity).toBe(1)
  })

  it('on Windows, a move the app makes gives no dock feedback', () => {
    onPlatform('win32')
    vi.useFakeTimers()
    const h = host()
    detached.setDockHost(h)
    detached.createDetachedEditorWindow({
      view: fakeView(26) as never,
      kind: 'docs',
      title: 'a.docx',
      applyMenuFor: () => {},
    })
    const win = instances[0]!
    cursor.x = 400
    cursor.y = 270
    // no will-move: not a drag by hand, and no `moved` will follow
    win.emit('move')
    vi.advanceTimersByTime(100)
    expect(h.preview).not.toHaveBeenCalled()
    expect(win.opacity).toBe(1)
  })

  it('approaching the strip: a slot preview and a slight fade; on it: a ghost, back at once', () => {
    onPlatform('win32')
    vi.useFakeTimers()
    const h = host()
    detached.setDockHost(h)
    detached.createDetachedEditorWindow({
      view: fakeView(21) as never,
      kind: 'docs',
      title: 'a.docx',
      applyMenuFor: () => {},
    })
    const win = instances[0]!
    // 30px below the strip (200..240): the approach zone
    cursor.x = 400
    cursor.y = 270
    dragByHand(win)
    win.emit('move')
    expect(h.preview).toHaveBeenLastCalledWith({
      x: 300,
      zone: 'near',
      kind: 'docs',
      title: 'a.docx',
    })
    vi.advanceTimersByTime(100)
    expect(win.opacity).toBeCloseTo(0.85)
    // onto the strip: fades in steps down to a faint ghost
    cursor.y = 220
    win.emit('move')
    expect(h.preview).toHaveBeenLastCalledWith(onStrip(300))
    expect(win.opacity).toBeGreaterThan(0.12)
    vi.advanceTimersByTime(100)
    expect(win.opacity).toBeCloseTo(0.12)
    // away again: fully back in one step
    cursor.y = 700
    win.emit('move')
    expect(win.opacity).toBe(1)
    expect(h.preview).toHaveBeenLastCalledWith(null)
  })

  it('on Windows, a release in the approach zone restores the window and does not dock', () => {
    onPlatform('win32')
    vi.useFakeTimers()
    const h = host()
    detached.setDockHost(h)
    detached.createDetachedEditorWindow({
      view: fakeView(22) as never,
      kind: 'docs',
      title: 'a.docx',
      applyMenuFor: () => {},
    })
    const win = instances[0]!
    cursor.x = 400
    cursor.y = 270
    dragByHand(win)
    win.emit('move')
    win.emit('moved')
    vi.advanceTimersByTime(100)
    expect(h.dock).not.toHaveBeenCalled()
    expect(h.preview).toHaveBeenLastCalledWith(null)
    expect(win.opacity).toBe(1)
  })

  it('on macOS, approach feedback left without a move is taken as a release', () => {
    vi.useFakeTimers()
    const h = host()
    detached.setDockHost(h)
    detached.createDetachedEditorWindow({
      view: fakeView(23) as never,
      kind: 'docs',
      title: 'a.docx',
      applyMenuFor: () => {},
    })
    const win = instances[0]!
    cursor.x = 400
    cursor.y = 270
    win.emit('move')
    vi.advanceTimersByTime(2000)
    expect(h.dock).not.toHaveBeenCalled()
    expect(h.preview).toHaveBeenLastCalledWith(null)
    expect(win.opacity).toBe(1)
  })

  it('on Windows, previews while held over the strip but docks only on release', () => {
    onPlatform('win32')
    vi.useFakeTimers()
    const h = host()
    detached.setDockHost(h)
    const view = fakeView(18)
    detached.createDetachedEditorWindow({
      view: view as never,
      kind: 'docs',
      title: 'a.docx',
      applyMenuFor: () => {},
    })
    const win = instances[0]!
    cursor.x = 400
    cursor.y = 210
    dragByHand(win)
    win.emit('move')
    expect(h.preview).toHaveBeenLastCalledWith(onStrip(300))
    // held over the strip as long as it likes: no dock
    vi.advanceTimersByTime(5000)
    expect(h.dock).not.toHaveBeenCalled()
    expect(win.destroyed).toBe(false)
    // released there: docks — after the end-of-move message, not inside it
    win.emit('moved')
    expect(h.dock).not.toHaveBeenCalled()
    expect(win.destroyed).toBe(false)
    vi.advanceTimersByTime(0)
    expect(h.dock).toHaveBeenCalledTimes(1)
    expect(h.dock.mock.calls[0][0].view).toBe(view)
  })

  it('on Windows, a release away from the strip does not dock', () => {
    onPlatform('win32')
    vi.useFakeTimers()
    const h = host()
    detached.setDockHost(h)
    detached.createDetachedEditorWindow({
      view: fakeView(19) as never,
      kind: 'docs',
      title: 'a.docx',
      applyMenuFor: () => {},
    })
    const win = instances[0]!
    cursor.x = 400
    cursor.y = 210
    dragByHand(win)
    win.emit('move')
    // the pointer kept going and let go below the strip
    cursor.y = 900
    win.emit('moved')
    vi.advanceTimersByTime(10)
    expect(h.dock).not.toHaveBeenCalled()
    expect(h.preview).toHaveBeenLastCalledWith(null)
    expect(win.destroyed).toBe(false)
  })

  it('previews the slot while the cursor is over the strip and docks after the dwell', () => {
    vi.useFakeTimers()
    const h = host()
    detached.setDockHost(h)
    const view = fakeView(14)
    detached.createDetachedEditorWindow({
      view: view as never,
      kind: 'slides',
      title: 'deck.pptx',
      filePath: '/tmp/deck.pptx',
      applyMenuFor: () => {},
    })
    const win = instances[0]!
    cursor.x = 400
    cursor.y = 210
    win.emit('move')
    expect(h.preview).toHaveBeenLastCalledWith(onStrip(300))
    expect(h.dock).not.toHaveBeenCalled()

    vi.advanceTimersByTime(500)
    expect(h.dock).toHaveBeenCalledTimes(1)
    expect(h.dock.mock.calls[0][0]).toMatchObject({
      kind: 'slides',
      title: 'deck.pptx',
      filePath: '/tmp/deck.pptx',
    })
    expect(h.dock.mock.calls[0][0].view).toBe(view)
    expect(win.destroyed).toBe(true)
    expect(view.webContents.close).not.toHaveBeenCalled()
    expect(detached.detachedFilePaths()).toEqual([])
  })

  it('clears the preview and the pending dock when the cursor leaves the strip', () => {
    vi.useFakeTimers()
    const h = host()
    detached.setDockHost(h)
    detached.createDetachedEditorWindow({
      view: fakeView(15) as never,
      kind: 'docs',
      title: 'a.docx',
      applyMenuFor: () => {},
    })
    const win = instances[0]!
    cursor.x = 400
    cursor.y = 210
    win.emit('move')
    expect(h.preview).toHaveBeenLastCalledWith(onStrip(300))
    cursor.y = 600
    win.emit('move')
    expect(h.preview).toHaveBeenLastCalledWith(null)
    vi.advanceTimersByTime(1000)
    expect(h.dock).not.toHaveBeenCalled()
    expect(win.destroyed).toBe(false)
  })

  it('does not dock when the cursor left the strip before the dwell elapsed', () => {
    vi.useFakeTimers()
    const h = host()
    detached.setDockHost(h)
    detached.createDetachedEditorWindow({
      view: fakeView(16) as never,
      kind: 'pdf',
      title: 'scan.pdf',
      applyMenuFor: () => {},
    })
    cursor.x = 400
    cursor.y = 210
    instances[0]!.emit('move')
    // the last move landed inside, but the pointer kept going without another event
    cursor.y = 900
    vi.advanceTimersByTime(1000)
    expect(h.dock).not.toHaveBeenCalled()
    expect(h.preview).toHaveBeenLastCalledWith(null)
  })

  it('ignores moves when there is no shell to dock into', () => {
    vi.useFakeTimers()
    const h = { band: vi.fn(() => null), preview: vi.fn(), dock: vi.fn() }
    detached.setDockHost(h)
    detached.createDetachedEditorWindow({
      view: fakeView(17) as never,
      kind: 'docs',
      title: 'a.docx',
      applyMenuFor: () => {},
    })
    instances[0]!.emit('move')
    vi.advanceTimersByTime(1000)
    expect(h.preview).not.toHaveBeenCalled()
    expect(h.dock).not.toHaveBeenCalled()
  })
})

describe('dockBandFor', () => {
  it('is the strip band of a visible shell window, null otherwise', () => {
    const win = new FakeWindow({ x: 10, y: 20 })
    expect(detached.dockBandFor(win as never)).toEqual({
      x: 10,
      y: 20 + 28 - 8,
      width: 100,
      height: 40 + 16,
    })
    win.shown = false
    expect(detached.dockBandFor(win as never)).toBeNull()
    expect(detached.dockBandFor(null)).toBeNull()
  })
})

describe('detached window external-sync & menu-bar parity', () => {
  it('looks up detached windows by webContents id and surfaces/clears conflict banners', async () => {
    const view = {
      ...fakeView(44),
      webContents: {
        id: 44,
        isDestroyed: () => false,
        focus: vi.fn(),
        close: vi.fn(),
        send: vi.fn(),
      },
    }
    detached.createDetachedEditorWindow({
      view: view as never,
      kind: 'docs',
      title: 'report.docx',
      filePath: '/vault/report.docx',
      applyMenuFor: () => {},
    })
    const win = instances[0]!
    expect(detached.findByWebContentsId(44)).toMatchObject({
      id: 'detached:44',
      kind: 'docs',
      filePath: '/vault/report.docx',
    })
    expect(detached.listDetachedIds()).toEqual(['detached:44'])

    // Surface conflict banner -> localized title prefix, snapshot sent, view shifted cleanly
    const { setUiLang } = await import('@mifolio/i18n')
    const banner = {
      tabId: 'detached:44',
      filePath: '/vault/report.docx',
      status: 'conflict' as const,
      updatedAt: 1234,
    }
    setUiLang('en')
    expect(detached.setDetachedSyncBanner(44, banner, 36)).toBe(true)
    expect(win.getTitle()).toBe('[Modified externally] report.docx')
    expect(detached.detachedSyncBannerFor(44)).toEqual(banner)
    expect(view.webContents.send).toHaveBeenCalled()

    setUiLang('zh')
    expect(detached.setDetachedSyncBanner(44, banner, 36)).toBe(true)
    expect(win.getTitle()).toBe('[文件已被外部修改] report.docx')

    expect(detached.setDetachedSyncBanner(44, { ...banner, status: 'deleted' }, 36)).toBe(true)
    expect(win.getTitle()).toBe('[磁盘文件已删除] report.docx')

    // Clear banner -> original title restored
    expect(detached.setDetachedSyncBanner(44, null, 0)).toBe(true)
    expect(win.getTitle()).toBe('report.docx')
    expect(detached.detachedSyncBannerFor(44)).toBeNull()
  })

  it('keeps the top menu bar visible on Windows detached windows', () => {
    detached.createDetachedEditorWindow({
      view: fakeView(55) as never,
      kind: 'docs',
      title: 'menu.docx',
      applyMenuFor: () => {},
    })
    const win = instances[0]!
    if (process.platform === 'win32') {
      expect(win.autoHideMenuBar).toBe(false)
      expect(win.setMenuBarVisibility).toHaveBeenCalledWith(true)
    } else {
      expect(win.autoHideMenuBar).toBe(true)
    }
  })
})
