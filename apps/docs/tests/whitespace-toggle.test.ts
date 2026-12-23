/**
 * Word's Hide / Show White Space (double-click between pages or at the page-1
 * top edge): verifies hit bands in both states, collapsed gap metrics/ledger,
 * vertical ruler band alignment, and localStorage preference persistence.
 */
import { afterEach, describe, expect, it } from 'vitest'
import {
  whitespaceBandAt,
  whitespaceToggleBands,
  WS_COLLAPSED_EDGE_INNER_PX,
  WS_COLLAPSED_PAD_PX,
  WS_EDGE_OUTER_PX,
  WS_TOP_EDGE_INNER_PX,
} from '../src/renderer/editor/whitespace-hit'
import {
  GAP_BAND,
  HIDE_WS_EDGE_PX,
  HIDE_WS_GAP_BAND,
  gapLedgerOf,
  makeGapEl,
  syncPageSheets,
} from '../src/renderer/editor/pagination-gaps'
import { hiddenRulerBodyHeight, pageTopsOnScreen } from '../src/renderer/components/VerticalRuler'
import { pageBoxesOf } from '../src/renderer/editor/page-boxes'
import {
  HIDE_WHITESPACE_KEY,
  isWhitespaceHidden,
  setWhitespaceHidden,
  subscribeWhitespacePref,
} from '../src/renderer/whitespace-pref'
import {
  applyGapLedger,
  buildPageCuts,
  hiddenPagePad,
  type GapLedgerEntry,
} from '../src/renderer/pagination-cuts'
import type { BlockBox, FloatBox } from '../src/renderer/pagination-types'

const para = (top: number, height: number): BlockBox => ({
  top,
  height,
  el: document.createElement('p'),
})

function cutsOf(ledger: GapLedgerEntry[], pageCount = 3) {
  const blocks = Array.from({ length: pageCount }, (_, i) => para(i * 400, 400))
  const slices = Array.from({ length: pageCount }, (_, i) => ({
    start: i * 400,
    end: (i + 1) * 400,
    section: 0,
  }))
  const cuts = buildPageCuts(
    blocks,
    slices,
    [{ contentHeight: 400, forceBreak: false }],
    [{ headerPx: 0, footerPx: 0 }],
  )
  applyGapLedger(cuts, ledger)
  return cuts
}

describe('whitespaceToggleBands when white space is shown', () => {
  const shownEntry = (page: number): GapLedgerEntry => ({
    page,
    kind: 'block',
    heightPx: 146 + GAP_BAND + 120,
    marginBottomPx: 146,
    marginTopPx: 120,
    marginLeftPx: 90,
    pullUpPx: 0,
    repeatHeaderPx: 0,
  })
  const bands = whitespaceToggleBands(cutsOf([shownEntry(1), shownEntry(2)]), 96, 1980, false)

  it('targets the top rim of page 1, every 28px gray gap band, and the bottom rim', () => {
    expect(bands).toEqual([
      { top: -WS_EDGE_OUTER_PX, bottom: WS_TOP_EDGE_INNER_PX, page: 0, edge: 'top' },
      { top: 642, bottom: 670, page: 1, edge: 'gap' },
      { top: 1336, bottom: 1364, page: 2, edge: 'gap' },
      { top: 1974, bottom: 1980 + WS_EDGE_OUTER_PX, page: 2, edge: 'bottom' },
    ])
  })

  it('hits the gray gap and outer top rim while leaving margins and body alone', () => {
    // top rim of page 1 (above and at the very edge)
    expect(whitespaceBandAt(bands, -4)).toMatchObject({ page: 0, edge: 'top' })
    expect(whitespaceBandAt(bands, 4)).toMatchObject({ page: 0, edge: 'top' })
    // header margin interior belongs to header editing, not white space toggle
    expect(whitespaceBandAt(bands, 40)).toBeNull()
    // body area
    expect(whitespaceBandAt(bands, 300)).toBeNull()
    // footer margin interior belongs to footer editing
    expect(whitespaceBandAt(bands, 600)).toBeNull()
    // gray inter-page gap between page 1 and page 2
    expect(whitespaceBandAt(bands, 655)).toMatchObject({ page: 1, edge: 'gap' })
    // page 2 header margin interior
    expect(whitespaceBandAt(bands, 700)).toBeNull()
    // gray inter-page gap between page 2 and page 3
    expect(whitespaceBandAt(bands, 1350)).toMatchObject({ page: 2, edge: 'gap' })
  })

  it('ignores zero-height cut markers and floating-table gaps', () => {
    const cut: GapLedgerEntry = {
      page: 1,
      kind: 'cut',
      heightPx: 0,
      marginBottomPx: 0,
      marginTopPx: 0,
      marginLeftPx: 0,
      pullUpPx: 0,
      repeatHeaderPx: 0,
    }
    const floatGap: GapLedgerEntry = { ...shownEntry(2), floatGap: true }
    const b = whitespaceToggleBands(cutsOf([cut, floatGap]), 96, 1500, false)
    expect(b.filter((x) => x.edge === 'gap')).toEqual([])
  })
})

describe('whitespaceToggleBands when white space is hidden', () => {
  // collapsed gaps keep unused body pad (50px) + the seam, with 0 top/bottom margins
  const hiddenEntry = (page: number): GapLedgerEntry => ({
    page,
    kind: 'block',
    heightPx: 50 + HIDE_WS_GAP_BAND,
    marginBottomPx: 50,
    marginTopPx: 0,
    marginLeftPx: 90,
    pullUpPx: 0,
    repeatHeaderPx: 0,
  })
  // three 400px pages and two gaps
  const flow = 1200 + 2 * (50 + HIDE_WS_GAP_BAND)
  const second = 900 + HIDE_WS_GAP_BAND
  const bands = whitespaceToggleBands(cutsOf([hiddenEntry(1), hiddenEntry(2)]), 0, flow, true)

  it('targets the top edge, every collapsed seam with hit padding, and bottom edge', () => {
    expect(bands).toEqual([
      { top: -WS_EDGE_OUTER_PX, bottom: WS_COLLAPSED_EDGE_INNER_PX, page: 0, edge: 'top' },
      {
        top: 450 - WS_COLLAPSED_PAD_PX,
        bottom: 450 + HIDE_WS_GAP_BAND + WS_COLLAPSED_PAD_PX,
        page: 1,
        edge: 'gap',
      },
      {
        top: second - WS_COLLAPSED_PAD_PX,
        bottom: second + HIDE_WS_GAP_BAND + WS_COLLAPSED_PAD_PX,
        page: 2,
        edge: 'gap',
      },
      {
        top: flow - WS_COLLAPSED_EDGE_INNER_PX,
        bottom: flow + WS_EDGE_OUTER_PX,
        page: 2,
        edge: 'bottom',
      },
    ])
  })

  it('keeps top/bottom edge toggle targets on a single-page document', () => {
    const single = whitespaceToggleBands(cutsOf([], 1), 0, 400, true)
    expect(single.map((b) => b.edge)).toEqual(['top', 'bottom'])
    expect(whitespaceBandAt(single, 0)).toMatchObject({ page: 0, edge: 'top' })
    expect(whitespaceBandAt(single, 200)).toBeNull()
  })
})

describe('collapsed gap DOM, ledger, and vertical ruler geometry', () => {
  it('uses custom band height in makeGapEl and gapLedgerOf while preserving unused body pad', () => {
    const metrics = {
      marginTop: 0,
      marginBottom: 42,
      bodyMarginBottom: 0,
      band: HIDE_WS_GAP_BAND,
      marginLeft: 96,
      marginRight: 96,
    }
    const el = makeGapEl(metrics, 'block')
    expect(el.style.height).toBe(`${42 + HIDE_WS_GAP_BAND}px`)
    expect(el.style.getPropertyValue('--gap-band')).toBe(`${HIDE_WS_GAP_BAND}px`)
    expect(el.style.getPropertyValue('--gap-mb')).toBe('42px')
    expect(el.style.getPropertyValue('--gap-mt')).toBe('0px')

    const ledger = gapLedgerOf([{ el: document.createElement('p'), page: 1, metrics }], [])
    expect(ledger[0]).toMatchObject({
      page: 1,
      heightPx: 42 + HIDE_WS_GAP_BAND,
      marginBottomPx: 42,
      marginTopPx: 0,
    })
  })

  it('uses bandPx when computing VerticalRuler page tops', () => {
    const tops = pageTopsOnScreen(
      100,
      [{ top: 500, marginBottomPx: 42, bandPx: HIDE_WS_GAP_BAND }],
      1.25,
    )
    expect(tops).toEqual([100, 500 + (42 + HIDE_WS_GAP_BAND) * 1.25])
  })
})

describe('whitespace preference store', () => {
  afterEach(() => {
    localStorage.removeItem(HIDE_WHITESPACE_KEY)
  })

  it('persists and notifies subscribers', () => {
    expect(isWhitespaceHidden()).toBe(false)
    let calls = 0
    const unsub = subscribeWhitespacePref(() => {
      calls++
    })
    setWhitespaceHidden(true)
    expect(isWhitespaceHidden()).toBe(true)
    expect(localStorage.getItem(HIDE_WHITESPACE_KEY)).toBe('1')
    expect(calls).toBe(1)

    setWhitespaceHidden(false)
    expect(isWhitespaceHidden()).toBe(false)
    expect(localStorage.getItem(HIDE_WHITESPACE_KEY)).toBeNull()
    expect(calls).toBe(2)
    unsub()
  })
})

// expectations checked against Word 365 with white space hidden
describe('hiddenPagePad', () => {
  // a page that starts at 1000, holds 400px of content and has 500px blank
  const cut = { end: 1400, usedPx: 400, padPx: 500, boxes: [], floats: [], anchored: [] }
  const page = { blocks: [], floatBoxes: [], footnotes: false, vAlignPx: 0, topPushPx: 0 }
  const box = (over: Partial<FloatBox>): FloatBox => ({
    el: document.createElement('div'),
    top: 1100,
    height: 60,
    anchorTop: 1100,
    pinned: false,
    pageRelV: false,
    ...over,
  })

  it('trims a page that ends early right below its text', () => {
    expect(hiddenPagePad(cut, page)).toBe(0)
  })

  it('keeps the whole page when footnotes sit at its bottom', () => {
    expect(hiddenPagePad(cut, { ...page, footnotes: true })).toBe(500)
  })

  it('keeps the shift of a vertically centred page', () => {
    expect(hiddenPagePad(cut, { ...page, vAlignPx: 250 })).toBe(250)
  })

  it('keeps as far as a drawing reaches below the text', () => {
    const at = (f: Partial<FloatBox>) =>
      hiddenPagePad({ ...cut, boxes: [0] }, { ...page, floatBoxes: [box(f)] })
    expect(at({ top: 1100 })).toBe(0)
    expect(at({ top: 1420 })).toBe(80)
    expect(at({ top: 2000 })).toBe(500)
    // page-positioned: the offset counts from the body top, not the flow
    expect(at({ pageRelV: true, top: 1700, anchorTop: 1100 })).toBe(260)
    expect(at({ pinned: true, top: 450 })).toBe(110)
  })

  it('keeps room for a floated picture taller than the text beside it', () => {
    const blocks = [{ ...para(1350, 200), floated: true }]
    expect(hiddenPagePad({ ...cut, floats: [0] }, { ...page, blocks })).toBe(150)
  })
})

describe('hidden-whitespace ruler, page boxes, and mixed-width sheets', () => {
  it('clips the vertical ruler body height to the seam on shortened pages only', () => {
    // 3 pages at 1.25 zoom: page 1 body = 80px, page 2 body = 200px, page 3 = last
    const tops = [
      100,
      100 + (80 + HIDE_WS_GAP_BAND) * 1.25,
      100 + (280 + 2 * HIDE_WS_GAP_BAND) * 1.25,
    ]
    expect(hiddenRulerBodyHeight(tops, 0, 1.25)).toBeCloseTo(80, 5)
    expect(hiddenRulerBodyHeight(tops, 1, 1.25)).toBeCloseTo(200, 5)
    expect(hiddenRulerBodyHeight(tops, 2, 1.25)).toBeNull()
  })

  it('keeps collapsed margins and last-page height in pageBoxesOf when white space is hidden', () => {
    const entry: GapLedgerEntry = {
      page: 1,
      kind: 'block',
      heightPx: HIDE_WS_GAP_BAND,
      marginBottomPx: 0,
      marginTopPx: 0,
      marginLeftPx: 96,
      pullUpPx: 0,
      repeatHeaderPx: 0,
    }
    const cuts = cutsOf([entry], 2)
    const sec = {
      pageWidth: 12240,
      pageHeight: 15840,
      orientation: 'portrait' as const,
      marginTop: 1440,
      marginBottom: 1440,
      marginLeft: 1440,
      marginRight: 1440,
      headerDist: 720,
      footerDist: 720,
      columns: 1,
      pageBorder: false,
    }
    const boxes = pageBoxesOf(cuts, {
      origin: { x: 0, y: 0 },
      height: 1280,
      first: { marginTop: HIDE_WS_EDGE_PX, marginLeft: 96, left: 0, width: 816 },
      settingsOf: () => sec,
      hideWhitespace: true,
      lastMarginBottom: HIDE_WS_EDGE_PX,
    })
    expect(boxes).toHaveLength(2)
    expect(boxes[0]!.margin).toEqual({ left: 96, top: HIDE_WS_EDGE_PX, right: 96, bottom: 0 })
    expect(boxes[1]!.margin).toEqual({ left: 96, top: 0, right: 96, bottom: HIDE_WS_EDGE_PX })
    // last sheet stops at collapsed canvas height, not full 1056px pageHeight
    expect(boxes[1]!.top + boxes[1]!.height).toBe(1280)
  })

  it('butts differing-width .page-sheet divs flush at the seam midpoint when hidden', () => {
    const wrap = document.createElement('div')
    const pm = document.createElement('div')
    pm.className = 'ProseMirror doc-page'
    pm.style.paddingTop = `${HIDE_WS_EDGE_PX}px`
    wrap.appendChild(pm)
    wrap.getBoundingClientRect = () => ({
      top: 0,
      left: 0,
      width: 1056,
      height: 900,
      right: 1056,
      bottom: 900,
      x: 0,
      y: 0,
      toJSON: () => ({}),
    })
    pm.getBoundingClientRect = () => ({
      top: 0,
      left: 0,
      width: 1056,
      height: 900,
      right: 1056,
      bottom: 900,
      x: 0,
      y: 0,
      toJSON: () => ({}),
    })
    const entry: GapLedgerEntry = {
      page: 1,
      kind: 'block',
      heightPx: HIDE_WS_GAP_BAND,
      marginBottomPx: 0,
      marginTopPx: 0,
      marginLeftPx: 96,
      pullUpPx: 0,
      repeatHeaderPx: 0,
      pageBox: { left: 0, width: 1056 },
    }
    const cuts = cutsOf([entry], 2)
    syncPageSheets(wrap, 1, { left: 120, width: 816 }, cuts, true)
    const sheets = Array.from(wrap.querySelectorAll<HTMLElement>('.page-sheet'))
    expect(sheets).toHaveLength(2)
    const s0Top = parseFloat(sheets[0]!.style.top)
    const s0Bottom = s0Top + parseFloat(sheets[0]!.style.height)
    const s1Top = parseFloat(sheets[1]!.style.top)
    expect(s0Bottom).toBe(s1Top)
    expect(parseFloat(sheets[0]!.style.width)).toBe(816)
    expect(parseFloat(sheets[1]!.style.width)).toBe(1056)
  })
})
