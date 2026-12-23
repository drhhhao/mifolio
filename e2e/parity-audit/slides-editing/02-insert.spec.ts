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
  save,
  shot,
  slideXml,
  deckOutline,
} from './lib'

const F = 'insert'

const editorState = (d: any) =>
  d.page.evaluate(() => {
    const ed = document.querySelector('.slide-text-editor') as HTMLElement | null
    return ed ? { editing: true, text: ed.innerText, focused: document.activeElement === ed } : { editing: false }
  })

test('insert shapes: click, drag, shift, ctrl; type into selected shape', async () => {
  test.setTimeout(150_000)
  const path = await fixtureCopy('fx-insert.pptx')
  const d = await openDeck(path, 'insert')
  const out: Record<string, unknown> = {}
  try {
    await railSelect(d, 3)
    await blurToCanvas(d)
    await insertShape(d, 'rect', { x: 100, y: 100 })
    out.clickRect = (await nodes(d, 3)).at(-1)
    out.clickRectEditing = await editorState(d)
    // type with the shape selected (not editing)
    await blurToCanvas(d)
    await d.page.keyboard.type('Abc')
    await d.page.waitForTimeout(300)
    out.typeOnSelected = await editorState(d)
    await key(d, 'Escape', 500)
    out.afterTypeEsc = { node: (await nodes(d, 3)).at(-1), editor: await editorState(d) }
    await key(d, 'Escape')
    // drag
    await insertShape(d, 'rect', { x: 300, y: 100, x2: 500, y2: 200 })
    out.dragRect = (await nodes(d, 3)).at(-1)?.box
    await key(d, 'Escape')
    await insertShape(d, 'rect', { x: 600, y: 100, x2: 750, y2: 180 }, ['Shift'])
    out.shiftDragRect = (await nodes(d, 3)).at(-1)?.box
    await key(d, 'Escape')
    await insertShape(d, 'rect', { x: 700, y: 400, x2: 800, y2: 460 }, ['Control'])
    out.ctrlDragRect = { box: (await nodes(d, 3)).at(-1)?.box, expectFromCenter: { x: 600, y: 340, w: 200, h: 120 } }
    await key(d, 'Escape')
    await insertShape(d, 'ellipse', { x: 950, y: 100 })
    out.clickEllipse = (await nodes(d, 3)).at(-1)
    await key(d, 'Escape')
    await insertShape(d, 'line', { x: 950, y: 300 })
    out.clickLine = (await nodes(d, 3)).at(-1)
    await key(d, 'Escape')
    await shot(d, 'insert-shapes')
    await save(d)
    const xml = await slideXml(path, 4)
    out.savedRectXml = /<p:sp>.*?<\/p:sp>/.exec(xml)?.[0]
    out.savedLineXml = /<p:cxnSp>.*?<\/p:cxnSp>/.exec(xml)?.[0]
  } finally {
    record(F, 'shapes', out)
    await closeDeck(d, 'insert')
  }
})

test('insert text boxes: click vs drag, empty discard', async () => {
  test.setTimeout(150_000)
  const path = await fixtureCopy('fx-textbox.pptx')
  const d = await openDeck(path, 'textbox')
  const out: Record<string, unknown> = {}
  try {
    await railSelect(d, 3)
    await blurToCanvas(d)
    await insertShape(d, 'textbox', { x: 100, y: 100 })
    out.clickTbEditor = await editorState(d)
    out.clickTbNode = (await nodes(d, 3)).at(-1)
    await d.page.keyboard.type('Hello world this is a fairly long line of text that keeps going on')
    await key(d, 'Escape', 500)
    out.clickTbAfterType = (await nodes(d, 3)).at(-1)
    await key(d, 'Escape')
    await insertShape(d, 'textbox', { x: 100, y: 300, x2: 400, y2: 330 })
    out.dragTbEditor = await editorState(d)
    await d.page.keyboard.type('Hello world this is a fairly long line of text that keeps going on')
    await key(d, 'Escape', 500)
    out.dragTbAfterType = (await nodes(d, 3)).at(-1)
    await key(d, 'Escape')
    const countBefore = (await nodes(d, 3)).length
    await insertShape(d, 'textbox', { x: 700, y: 500 })
    await click(d, 1000, 650)
    out.emptyTbDiscarded = { countBefore, countAfter: (await nodes(d, 3)).length }
    await save(d)
    const xml = await slideXml(path, 4)
    out.savedXml = [...xml.matchAll(/<p:sp>.*?<\/p:sp>/g)].map((m) => m[0].replace(/<a:extLst>.*?<\/a:extLst>/g, ''))
  } finally {
    record(F, 'textboxes', out)
    await closeDeck(d, 'textbox')
  }
})

test('placeholder: click empty title placeholder shows caret, prompt hidden', async () => {
  test.setTimeout(120_000)
  const path = await fixtureCopy('fx-ph.pptx')
  const d = await openDeck(path, 'ph')
  const out: Record<string, unknown> = {}
  try {
    await railSelect(d, 0)
    await blurToCanvas(d)
    out.nodesSlide1 = await nodes(d, 0)
    // title placeholder of Title Slide at 120pt,88pt 720x188 → px 160,118 960x251
    await click(d, 640, 240)
    out.afterFirstClick = await editorState(d)
    await shot(d, 'ph-after-click')
    await d.page.keyboard.type('My Title')
    await key(d, 'Escape', 500)
    out.afterTypeEsc = { node: (await nodes(d, 0))[0], editor: await editorState(d) }
    await key(d, 'Escape')
    // Ctrl+Enter from title goes to next placeholder
    await click(d, 640, 240)
    await key(d, 'End')
    await key(d, 'Control+Enter', 500)
    out.ctrlEnterNext = await editorState(d)
    await d.page.keyboard.type('Sub')
    await key(d, 'Control+Enter', 600)
    out.ctrlEnterAtLast = { editor: await editorState(d) }
    await key(d, 'Escape')
    await key(d, 'Escape')
    await save(d)
    out.outline = (await deckOutline(path)).map((s) => s.layout)
  } finally {
    record(F, 'placeholder', out)
    await closeDeck(d, 'ph')
  }
})
