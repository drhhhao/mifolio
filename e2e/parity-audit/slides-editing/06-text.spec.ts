import { test } from '@playwright/test'
import {
  blurToCanvas,
  click,
  closeDeck,
  fixtureCopy,
  key,
  nodes,
  openDeck,
  railSelect,
  record,
  renderSlides,
  save,
  selection,
  slideXml,
} from './lib'

const F = 'text'
const ed = (d: any) =>
  d.page.evaluate(() => {
    const e = document.querySelector('.slide-text-editor') as HTMLElement | null
    if (!e) return { editing: false }
    const s = window.getSelection()
    return { editing: true, text: e.innerText, selected: s?.toString() ?? '', focused: document.activeElement === e }
  })
const paras = (xml: string, name: string) => {
  const sp = [...xml.matchAll(/<p:sp>.*?<\/p:sp>/g)].map((m) => m[0]).find((s) => s.includes(`name="${name}"`)) ?? ''
  return [...sp.matchAll(/<a:p>(.*?)<\/a:p>/g)].map((m) => ({
    pPr: /<a:pPr[^>]*\/?>/.exec(m[1]!)?.[0],
    text: [...m[1]!.matchAll(/<a:t>([^<]*)<\/a:t>|<a:br\/?>|<a:br>.*?<\/a:br>/g)].map((t) => t[1] ?? '⏎').join(''),
    rPr: [...m[1]!.matchAll(/<a:rPr[^>]*\/?>/g)].map((r) => r[0]),
  }))
}

test('body placeholder: Enter, Tab, Shift+Tab, Alt+Shift+arrows, Shift+Enter', async () => {
  test.setTimeout(150_000)
  const path = await fixtureCopy('fx-body.pptx')
  const d = await openDeck(path, 'body')
  const out: Record<string, unknown> = {}
  try {
    await railSelect(d, 1)
    await blurToCanvas(d)
    out.nodes = await nodes(d, 1)
    // click on the body text (first line area)
    await click(d, 150, 215)
    out.firstClick = await ed(d)
    if (!(out.firstClick as any).editing) {
      await click(d, 150, 215)
      out.secondClick = await ed(d)
    }
    await key(d, 'Control+End')
    await key(d, 'Enter')
    await d.page.keyboard.type('Three')
    await key(d, 'Home')
    await key(d, 'Tab')
    out.afterTab = await ed(d)
    await key(d, 'End')
    await key(d, 'Enter')
    await d.page.keyboard.type('Four')
    await key(d, 'Home')
    await key(d, 'Shift+Tab')
    await key(d, 'End')
    await key(d, 'Enter')
    await d.page.keyboard.type('Five')
    await key(d, 'Alt+Shift+ArrowRight')
    await key(d, 'Shift+Enter')
    await d.page.keyboard.type('soft')
    await key(d, 'Escape', 600)
    out.afterEsc = { ed: await ed(d), sel: await selection(d) }
    await key(d, 'Escape')
    await save(d)
    const xml = await slideXml(path, 2)
    out.paras = paras(xml, 'Content Placeholder 2').length ? paras(xml, 'Content Placeholder 2') : [...xml.matchAll(/<a:p>(.*?)<\/a:p>/g)].map((m) => m[0].slice(0, 300))
    out.nodesAfter = (await renderSlides(d))[1].nodes
      .filter((n: any) => !n.decoration)
      .map((n: any) => n.text?.lines?.map((l: any) => ({ t: l.runs.map((r: any) => r.text).join(''), level: l.level, indent: l.indentPx ?? l.marginLeftPx, sizePx: l.runs.find((r: any) => !r.isBullet)?.fontSizePx, bullet: l.runs.find((r: any) => r.isBullet)?.text })))
  } finally {
    record(F, 'body', out)
    await closeDeck(d, 'body')
  }
})

test('font size steps, case, B/I/U, alignment on selected shape; Ctrl+Space', async () => {
  test.setTimeout(150_000)
  const path = await fixtureCopy('fx-fmt.pptx')
  const d = await openDeck(path, 'fmt')
  const out: Record<string, unknown> = {}
  const tRun = async () => (await nodes(d, 2)).find((n) => n.type === 'text')
  try {
    await railSelect(d, 2)
    await blurToCanvas(d)
    await click(d, 200, 404) // T textbox: does a click on text start editing?
    out.clickOnTextbox = { ed: await ed(d), sel: await selection(d) }
    await key(d, 'Escape')
    out.escFromClickEdit = { ed: await ed(d), sel: await selection(d) }
    await click(d, 1000, 600)
    await blurToCanvas(d)
    for (let i = 0; i < 4; i++) await key(d, 'Tab', 200)
    out.selT = await selection(d)
    const sizes: unknown[] = [(await tRun())?.run0?.size]
    for (const k of ['Control+Shift+>', 'Control+Shift+>', 'Control+Shift+>', 'Control+Shift+<', 'Control+Shift+<']) {
      await key(d, k, 500)
      sizes.push((await tRun())?.run0?.size)
    }
    out.ladderOnShape = sizes
    const sz2: unknown[] = []
    for (const k of ['Control+]', 'Control+]', 'Control+[']) {
      await key(d, k, 500)
      sz2.push({ size: (await tRun())?.run0?.size, z: (await nodes(d, 2)).map((n) => n.type).join(',') })
    }
    out.ctrlBracketOnShape = sz2
    const cs: unknown[] = []
    for (let i = 0; i < 4; i++) {
      await key(d, 'Shift+F3', 500)
      cs.push((await tRun())?.text)
    }
    out.shiftF3OnShape = cs
    await key(d, 'Control+b', 400)
    await key(d, 'Control+i', 400)
    await key(d, 'Control+u', 400)
    out.biuOnShape = (await tRun())?.run0
    await key(d, 'Control+e', 400)
    const a1 = (await tRun())?.align
    await key(d, 'Control+r', 400)
    const a2 = (await tRun())?.align
    await key(d, 'Control+j', 400)
    const a3 = (await tRun())?.align
    await key(d, 'Control+l', 400)
    const a4 = (await tRun())?.align
    out.alignOnShape = [a1, a2, a3, a4]
    // editing: Ctrl+A then Ctrl+Space should clear B/I/U
    await key(d, 'F2')
    out.f2Caret = await ed(d)
    await key(d, 'Control+a')
    await key(d, 'Control+Space', 400)
    await key(d, 'Escape', 600)
    out.escFromEditSel = await selection(d)
    out.afterCtrlSpace = (await tRun())?.run0
    // ctrl+] inside the editor
    await key(d, 'F2')
    await key(d, 'Control+a')
    const before = (await tRun())?.run0?.size
    await key(d, 'Control+]', 400)
    await key(d, 'Control+]', 400)
    await key(d, 'F2', 600)
    out.ctrlBracketInEditor = { before, after: (await tRun())?.run0?.size }
    out.f2ExitSel = { sel: await selection(d), ed: await ed(d) }
    // Enter on selected shape selects all text
    await blurToCanvas(d)
    await key(d, 'Enter')
    out.enterOnShape = await ed(d)
    await key(d, 'Escape')
  } finally {
    record(F, 'format', out)
    await closeDeck(d, 'fmt')
  }
})

test('undo granularity of typing; format painter; title typing font', async () => {
  test.setTimeout(150_000)
  const path = await fixtureCopy('fx-undo.pptx')
  const d = await openDeck(path, 'undo')
  const out: Record<string, unknown> = {}
  const tText = async () => (await nodes(d, 2)).find((n) => n.type === 'text')?.text
  try {
    await railSelect(d, 2)
    await blurToCanvas(d)
    for (let i = 0; i < 4; i++) await key(d, 'Tab', 200)
    await key(d, 'F2')
    out.f2State = await ed(d)
    await key(d, 'Control+End')
    await d.page.keyboard.type(' abc def ghi', { delay: 30 })
    // undo inside the live editor
    const inEditor: unknown[] = []
    for (let i = 0; i < 4; i++) {
      await key(d, 'Control+z', 300)
      inEditor.push((await ed(d)).text)
    }
    out.undoWhileEditing = inEditor
    await key(d, 'Control+End')
    await d.page.keyboard.type(' xyz uvw', { delay: 30 })
    await key(d, 'Escape', 600)
    out.committed = await tText()
    const steps: unknown[] = []
    for (let i = 0; i < 3; i++) {
      await key(d, 'Control+z', 500)
      steps.push(await tText())
    }
    out.undoAfterCommit = steps
    // format painter: make A bold-fill? use Ctrl+Shift+C on C (ellipse) then Ctrl+Shift+V on A
    await key(d, 'Escape')
    await key(d, 'Escape')
    await blurToCanvas(d)
    for (let i = 0; i < 4; i++) await key(d, 'Tab', 200)
    await key(d, 'Control+Shift+c', 400)
    await click(d, 144, 144)
    await key(d, 'Control+Shift+v', 600)
    const ns = await nodes(d, 2)
    out.pasteFormat = { A: ns[0], T: ns[3] }
    // typing into empty title placeholder of slide 1 and saved rPr
    await railSelect(d, 0)
    await blurToCanvas(d)
    await click(d, 640, 240)
    await d.page.keyboard.type('My Title')
    await key(d, 'Escape', 500)
    await key(d, 'Escape')
    await save(d)
    const x1 = await slideXml(path, 1)
    out.titleXml = /<p:sp>.*?<\/p:sp>/.exec(x1)?.[0]?.replace(/<a:extLst>.*?<\/a:extLst>/g, '')
    out.titleNode = (await nodes(d, 0))[0]
  } finally {
    record(F, 'undo', out)
    await closeDeck(d, 'undo')
  }
})

test('table: Tab through cells, Tab in last cell adds row; placeholder Ctrl+Enter', async () => {
  test.setTimeout(150_000)
  const path = await fixtureCopy('fx-tab.pptx')
  const d = await openDeck(path, 'tab')
  const out: Record<string, unknown> = {}
  const tbl = async () => {
    const n = (await renderSlides(d))[3].nodes.find((x: any) => x.type === 'table')
    if (!n) return null
    const rows = new Set(n.cells.map((c: any) => c.row)).size
    const cols = new Set(n.cells.map((c: any) => c.col)).size
    return { rows, cols, box: n.box }
  }
  try {
    await railSelect(d, 3)
    await blurToCanvas(d)
    await (await import('./lib')).cmd(d, 'insert-table')
    const inputs = d.page.locator('[role="dialog"] input')
    await inputs.nth(0).fill('2')
    await inputs.nth(1).fill('2')
    await d.page.locator('[role="dialog"] button').filter({ hasText: /^OK$/ }).first().click()
    await d.page.waitForTimeout(800)
    out.afterInsert = { t: await tbl(), ed: await ed(d), sel: await selection(d) }
    await key(d, 'Enter', 400)
    out.afterEnter = await ed(d)
    if (!(out.afterEnter as any).editing) {
      const b = (await tbl())!.box
      await click(d, b.x + 40, b.y + 15)
      out.afterCellClick = await ed(d)
    }
    await d.page.keyboard.type('a')
    for (const c of ['b', 'c', 'd']) {
      await key(d, 'Tab', 300)
      await d.page.keyboard.type(c)
    }
    await key(d, 'Tab', 700)
    out.tabInLastCell = { t: await tbl(), ed: await ed(d) }
    await key(d, 'Escape')
    await key(d, 'Escape')
    // Ctrl+Enter placeholder navigation on title slide
    await railSelect(d, 0)
    await blurToCanvas(d)
    await click(d, 640, 240)
    out.titleClick = await ed(d)
    await d.page.keyboard.type('T')
    await key(d, 'Control+Enter', 800)
    out.ctrlEnter1 = { ed: await ed(d), sel: await selection(d) }
    await d.page.keyboard.type('S')
    await key(d, 'Control+Enter', 800)
    out.ctrlEnter2 = { ed: await ed(d), slides: (await renderSlides(d)).length }
    await key(d, 'Escape')
  } finally {
    record(F, 'tableAndNav', out)
    await closeDeck(d, 'tab')
  }
})
