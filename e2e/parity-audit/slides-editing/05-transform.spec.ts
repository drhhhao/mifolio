import { test } from '@playwright/test'
import {
  blurToCanvas,
  click,
  closeDeck,
  cmd,
  drag,
  fixtureCopy,
  key,
  nodes,
  openDeck,
  railSelect,
  record,
  save,
  selection,
  slideXml,
} from './lib'

const F = 'transform'
const SLIDE = 2
const boxOf = async (d: any, i: number) => (await nodes(d, SLIDE))[i]?.box

test('resize handles: plain, Shift, Ctrl; rotation handle with Shift; flips', async () => {
  test.setTimeout(150_000)
  const path = await fixtureCopy('fx-xf.pptx')
  const d = await openDeck(path, 'xf')
  const out: Record<string, unknown> = {}
  try {
    await railSelect(d, SLIDE)
    await blurToCanvas(d)
    // A: 96,96 96x96 → drag bottom-right corner (192,192) to (240,216)
    await click(d, 140, 140)
    await drag(d, 192, 192, 240, 216)
    out.resizePlain = await boxOf(d, 0)
    await blurToCanvas(d)
    await key(d, 'Control+z', 500)
    out.resizeUndo = await boxOf(d, 0)
    await click(d, 140, 140)
    await drag(d, 192, 192, 260, 216, ['Shift'])
    out.resizeShiftCorner = await boxOf(d, 0)
    await blurToCanvas(d)
    await key(d, 'Control+z', 500)
    await click(d, 140, 140)
    await drag(d, 192, 192, 240, 240, ['Control'])
    out.resizeCtrlCorner = { box: await boxOf(d, 0), expectCenter: { x: 48, y: 48, w: 192, h: 192 } }
    await blurToCanvas(d)
    await key(d, 'Control+z', 500)
    // B 288,192 144x72: rotation handle above top-centre
    await click(d, 360, 228)
    const zoom = await d.page.evaluate(() => {
      const c = document.querySelector('.stage-wrap .konvajs-content') as HTMLElement
      const cv = c.querySelector('canvas') as HTMLCanvasElement
      return c.getBoundingClientRect().width / parseFloat(cv.style.width)
    })
    const off = 50 / zoom
    // rotate ~ +37° around centre (360,228) with Shift
    const r = Math.hypot(0, 228 - (192 - off))
    const ang = (37 * Math.PI) / 180
    await drag(d, 360, 192 - off, 360 + r * Math.sin(ang), 228 - r * Math.cos(ang), ['Shift'])
    out.rotateShift37 = { box: await boxOf(d, 1), handleOffsetPx: off }
    await blurToCanvas(d)
    await key(d, 'Control+z', 500)
    await click(d, 360, 228)
    await drag(d, 360, 192 - off, 360 + r * Math.sin(ang), 228 - r * Math.cos(ang))
    out.rotateFree37 = await boxOf(d, 1)
    await blurToCanvas(d)
    await key(d, 'Control+z', 500)
    await click(d, 360, 228)
    await cmd(d, 'flip-horizontal')
    out.flipH = (await d.page.evaluate(() => (window as any).slidesApi.getRenderSlides()))[SLIDE].nodes.filter((n: any) => !n.decoration)[1]?.box
    await cmd(d, 'rotate-right')
    out.rotateRight90 = await boxOf(d, 1)
    // size via format pane is UI-only; record pane presence
    await cmd(d, 'format-object', 'size')
    out.formatPaneSize = await d.page.evaluate(() => {
      const p = document.querySelector('.format-pane')
      return p ? [...p.querySelectorAll('label, .fp-label, input')].slice(0, 30).map((e) => (e as HTMLElement).innerText || (e as HTMLInputElement).value) : null
    })
    // picture lock aspect default: insert picture via stubbed dialog
  } finally {
    record(F, 'handles', out)
    await closeDeck(d, 'xf')
  }
})

test('group then ungroup/regroup with explicit selection; group naming', async () => {
  test.setTimeout(120_000)
  const path = await fixtureCopy('fx-grp.pptx')
  const d = await openDeck(path, 'grp')
  const out: Record<string, unknown> = {}
  try {
    await railSelect(d, SLIDE)
    await blurToCanvas(d)
    await click(d, 140, 140)
    await click(d, 360, 228, ['Shift'])
    await key(d, 'Control+g', 700)
    out.afterGroupSel = await selection(d)
    await save(d)
    const xml = await slideXml(path, 3)
    out.groupXmlNames = [...xml.matchAll(/<p:cNvPr id="(\d+)" name="([^"]*)"/g)].map((m) => `${m[1]}:${m[2]}`)
    // click a member of the group once: PowerPoint selects the group; second click selects the member
    await click(d, 1000, 600)
    await click(d, 140, 140)
    out.clickMember1 = await selection(d)
    await click(d, 140, 140)
    out.clickMember2 = await selection(d)
    await key(d, 'Escape')
    await click(d, 140, 140)
    out.groupSelectedBeforeUngroup = await selection(d)
    await key(d, 'Control+Shift+g', 700)
    out.ungroup = { types: (await nodes(d, SLIDE)).map((n) => n.type), sel: await selection(d) }
    await click(d, 1000, 600)
    await click(d, 612, 84) // select C only
    await key(d, 'Control+Shift+j', 700)
    out.regroupWithOtherSel = { types: (await nodes(d, SLIDE)).map((n) => n.type), sel: await selection(d) }
    await key(d, 'Control+z', 700)
    out.regroupUndo1 = (await nodes(d, SLIDE)).map((n) => n.type)
  } finally {
    record(F, 'group', out)
    await closeDeck(d, 'grp')
  }
})

test('picture insert default size/position and lock aspect; table insert defaults', async () => {
  test.setTimeout(150_000)
  const path = await fixtureCopy('fx-pic.pptx')
  const d = await openDeck(path, 'pic')
  const out: Record<string, unknown> = {}
  try {
    const { PIC } = await import('./lib')
    await d.app.evaluate(({ dialog }, p) => {
      ;(dialog as any).showOpenDialog = async () => ({ canceled: false, filePaths: [p] })
      ;(dialog as any).showOpenDialogSync = () => [p]
    }, PIC)
    await railSelect(d, 3)
    await blurToCanvas(d)
    await cmd(d, 'insert-picture')
    await d.page.waitForTimeout(1500)
    const all = (await d.page.evaluate(() => (window as any).slidesApi.getRenderSlides()))[3].nodes.filter((n: any) => !n.decoration)
    out.picture = all.map((n: any) => ({ type: n.type, box: n.box, aspectLocked: n.aspectLocked }))
    // Shift+Right on picture (lock aspect) → both dims
    await blurToCanvas(d)
    out.pictureSel = await selection(d)
    // table: open dialog then fill 3x3
    await key(d, 'Escape')
    await cmd(d, 'insert-table')
    await d.page.waitForTimeout(500)
    out.tableDialog = await d.page.evaluate(() => {
      const dlg = document.querySelector('[role="dialog"], .modal, .dialog')
      return dlg ? { text: (dlg as HTMLElement).innerText.slice(0, 300), inputs: [...dlg.querySelectorAll('input')].map((i) => (i as HTMLInputElement).value) } : null
    })
    const ok = d.page.locator('[role="dialog"] button').filter({ hasText: /^(OK|Insert)$/i }).first()
    if (await ok.count()) {
      // set 3 x 3
      const inputs = d.page.locator('[role="dialog"] input')
      if ((await inputs.count()) >= 2) {
        await inputs.nth(0).fill('3')
        await inputs.nth(1).fill('3')
      }
      await ok.click()
      await d.page.waitForTimeout(800)
    }
    const nodesNow = (await d.page.evaluate(() => (window as any).slidesApi.getRenderSlides()))[3].nodes.filter((n: any) => !n.decoration)
    const tbl = nodesNow.find((n: any) => n.type === 'table')
    out.table = tbl ? { box: tbl.box, rows: tbl.cells?.length, cols: tbl.cells?.[0]?.length, editing: await d.page.evaluate(() => !!document.querySelector('.slide-text-editor')) } : null
    if (tbl) {
      // Tab to last cell then Tab again → new row
      const ed = await d.page.evaluate(() => !!document.querySelector('.slide-text-editor'))
      if (!ed) {
        await key(d, 'Enter')
      }
      for (let i = 0; i < 8; i++) await key(d, 'Tab', 200)
      await key(d, 'Tab', 600)
      const t2 = (await d.page.evaluate(() => (window as any).slidesApi.getRenderSlides()))[3].nodes.find((n: any) => n.type === 'table')
      out.tableAfterTabAtEnd = { rows: t2?.cells?.length, box: t2?.box }
    }
    await key(d, 'Escape')
    await key(d, 'Escape')
    await save(d)
    const xml = await slideXml(path, 4)
    out.tableXmlHead = /<a:tblPr[^>]*>.*?<\/a:tblPr>/.exec(xml)?.[0]
    out.tableRowH = [...xml.matchAll(/<a:tr h="(\d+)"/g)].map((m) => m[1])
    out.picXml = /<p:pic>.*?<\/p:spPr>/.exec(xml)?.[0]?.replace(/<a:extLst>.*?<\/a:extLst>/g, '')
  } finally {
    record(F, 'pictureTable', out)
    await closeDeck(d, 'pic')
  }
})
