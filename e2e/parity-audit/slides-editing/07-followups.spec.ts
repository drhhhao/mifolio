import { test } from '@playwright/test'
import {
  blurToCanvas,
  click,
  closeDeck,
  fixtureCopy,
  insertShape,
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

const F = 'followups'
const ed = (d: any) =>
  d.page.evaluate(() => {
    const e = document.querySelector('.slide-text-editor') as HTMLElement | null
    return e
      ? { editing: true, text: e.innerText, html: e.innerHTML.slice(0, 600), active: document.activeElement?.className }
      : { editing: false, active: document.activeElement?.tagName + '.' + (document.activeElement as HTMLElement)?.className }
  })

test('edit state transitions: Esc then F2/typing; Ctrl+] and Ctrl+Space in editor', async () => {
  test.setTimeout(120_000)
  const path = await fixtureCopy('fx-f2.pptx')
  const d = await openDeck(path, 'f2')
  const out: Record<string, unknown> = {}
  const T = async () => (await nodes(d, 2)).find((n) => n.type === 'text')
  try {
    await railSelect(d, 2)
    await blurToCanvas(d)
    for (let i = 0; i < 4; i++) await key(d, 'Tab', 200)
    await key(d, 'F2')
    out.f2a = await ed(d)
    await key(d, 'Escape', 500)
    out.escA = { ed: await ed(d), sel: (await selection(d))?.result?.types }
    await key(d, 'F2')
    out.f2AfterEsc = await ed(d)
    await key(d, 'F2', 500)
    out.f2Toggle = { ed: await ed(d), sel: (await selection(d))?.result?.types }
    await key(d, 'F2')
    await key(d, 'Control+a')
    await key(d, 'Control+]', 300)
    await key(d, 'Control+]', 300)
    out.editorHtmlAfterCtrlBracket = (await ed(d)).html
    await key(d, 'Control+b', 300)
    await key(d, 'Control+Space', 300)
    out.editorHtmlAfterCtrlSpace = (await ed(d)).html
    await key(d, 'Escape', 600)
    out.tAfter = (await T())?.run0
    // typing on a selected text box replaces its text (PowerPoint)
    await blurToCanvas(d)
    await d.page.keyboard.type('Z')
    await key(d, 'Escape', 600)
    out.typeOnSelectedTextbox = (await T())?.text
  } finally {
    record(F, 'editState', out)
    await closeDeck(d, 'f2')
  }
})

test('indent levels on screen; soft break position; undo of insert', async () => {
  test.setTimeout(120_000)
  const path = await fixtureCopy('fx-lvl.pptx')
  const d = await openDeck(path, 'lvl')
  const out: Record<string, unknown> = {}
  try {
    const xmlBefore = await slideXml(path, 2)
    out.bodyParasBefore = [...xmlBefore.matchAll(/<a:p>(.*?)<\/a:p>/g)].map((m) => m[1]!.slice(0, 160))
    await railSelect(d, 1)
    await blurToCanvas(d)
    await click(d, 150, 215)
    await key(d, 'Control+End')
    await key(d, 'Enter')
    await d.page.keyboard.type('Three')
    await key(d, 'Home')
    await key(d, 'Tab')
    await key(d, 'End')
    await key(d, 'Enter')
    await d.page.keyboard.type('Ab')
    await key(d, 'Shift+Enter')
    await d.page.keyboard.type('cd')
    out.editorHtml = (await ed(d)).html
    await key(d, 'Escape', 700)
    const body = (await renderSlides(d))[1].nodes.filter((n: any) => !n.decoration)[1]
    out.lineKeys = Object.keys(body?.text?.lines?.[0] ?? {})
    out.lines = body?.text?.lines?.map((l: any) => ({
      t: l.runs.map((r: any) => r.text).join(''),
      x: l.x ?? l.runs?.[0]?.x,
      level: l.level,
      firstRunX: l.runs?.map((r: any) => Math.round(r.x ?? -1)),
    }))
    await save(d)
    const xml = await slideXml(path, 2)
    out.bodyParasAfter = [...xml.matchAll(/<a:p>(.*?)<\/a:p>/g)].map((m) => m[1]!.slice(0, 220))
    // undo of a shape insert
    await key(d, 'Escape')
    await railSelect(d, 3)
    await blurToCanvas(d)
    await insertShape(d, 'rect', { x: 300, y: 300 })
    const c1 = (await nodes(d, 3)).length
    await key(d, 'Escape')
    await blurToCanvas(d)
    await key(d, 'Control+z', 600)
    out.insertUndo = { afterInsert: c1, afterOneUndo: (await nodes(d, 3)).length }
    // insert + type text: undo steps
    await insertShape(d, 'rect', { x: 300, y: 300 })
    await blurToCanvas(d)
    await d.page.keyboard.type('Hi')
    await key(d, 'Escape', 600)
    await key(d, 'Escape')
    const seq: unknown[] = []
    for (let i = 0; i < 2; i++) {
      await key(d, 'Control+z', 600)
      seq.push((await nodes(d, 3)).map((n) => n.text))
    }
    out.insertTypeUndo = seq
  } finally {
    record(F, 'levels', out)
    await closeDeck(d, 'lvl')
  }
})

test('slide keys: Ctrl+Shift+D duplicate slide; Ctrl+M from rail; Ctrl+Enter new slide layout', async () => {
  test.setTimeout(120_000)
  const path = await fixtureCopy('fx-sk.pptx')
  const d = await openDeck(path, 'sk')
  const out: Record<string, unknown> = {}
  const parts = async () => (await renderSlides(d)).map((s: any) => s.partPath)
  try {
    await railSelect(d, 1)
    const p0 = await parts()
    await key(d, 'Control+Shift+d', 700)
    out.ctrlShiftDInRail = { before: p0.length, after: (await parts()).length }
    await railSelect(d, 1)
    await blurToCanvas(d)
    await key(d, 'Control+Shift+d', 700)
    out.ctrlShiftDOnCanvas = { after: (await parts()).length }
    // Ctrl+Enter at last placeholder of slide 2 (title+content)
    await railSelect(d, 1)
    await blurToCanvas(d)
    await click(d, 150, 215)
    await key(d, 'Control+Enter', 800)
    out.ctrlEnterFromBody = { slides: (await parts()).length, ed: await ed(d) }
    await key(d, 'Escape')
    await key(d, 'Escape')
    await save(d)
    out.newSlides = (await (await import('./lib')).deckOutline(path)).map((s) => `${s.layout}:${s.ph.join('+')}`)
  } finally {
    record(F, 'slideKeys', out)
    await closeDeck(d, 'sk')
  }
})

test('Ctrl+] / Ctrl+[ / Ctrl+Shift+> inside the editor; type replaces selected text box', async () => {
  test.setTimeout(120_000)
  const path = await fixtureCopy('fx-br.pptx')
  const d = await openDeck(path, 'br')
  const out: Record<string, unknown> = {}
  const T = async () => (await nodes(d, 2)).find((n) => n.type === 'text')
  const sizes = () =>
    d.page.evaluate(() =>
      [...document.querySelectorAll('.slide-text-editor [data-run-container]')].map((e) => (e as HTMLElement).style.fontSize),
    )
  try {
    await railSelect(d, 2)
    await blurToCanvas(d)
    for (let i = 0; i < 4; i++) await key(d, 'Tab', 200)
    await key(d, 'F2')
    out.editing = (await ed(d)).editing
    await key(d, 'Control+a')
    await key(d, 'Control+]', 300)
    out.afterCtrlRB1 = await sizes()
    await key(d, 'Control+]', 300)
    out.afterCtrlRB2 = await sizes()
    await key(d, 'Control+Shift+>', 300)
    out.afterGrow = await sizes()
    await key(d, 'Escape', 700)
    out.committed = (await T())?.run0
    out.selAfterEscChanged = (await selection(d))?.result?.types
    await blurToCanvas(d)
    await d.page.keyboard.type('Z')
    await key(d, 'Escape', 600)
    out.typeOnSelectedTextbox = (await T())?.text
  } finally {
    record(F, 'editorFontKeys', out)
    await closeDeck(d, 'br')
  }
})
