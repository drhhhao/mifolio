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

const F = 'clip-arrange'
const SLIDE = 2
const boxes = async (d: any, s = SLIDE) => (await nodes(d, s)).map((n) => ({ type: n.type, ...n.box }))

test('copy/paste offsets, Ctrl+D offsets and step memory, F4', async () => {
  test.setTimeout(150_000)
  const path = await fixtureCopy('fx-clip.pptx')
  const d = await openDeck(path, 'clip')
  const out: Record<string, unknown> = {}
  try {
    await railSelect(d, SLIDE)
    await blurToCanvas(d)
    await click(d, 140, 140)
    await key(d, 'Control+c')
    await key(d, 'Control+v', 700)
    const p1 = (await boxes(d)).at(-1)
    await key(d, 'Control+v', 700)
    const p2 = (await boxes(d)).at(-1)
    out.pasteSameSlide = { orig: (await boxes(d))[0], p1, p2 }
    await railSelect(d, 3)
    await blurToCanvas(d)
    await key(d, 'Control+v', 700)
    out.pasteOtherSlide = (await boxes(d, 3)).at(-1)
    await railSelect(d, SLIDE)
    await blurToCanvas(d)
    // Ctrl+D on B
    await click(d, 360, 228)
    await key(d, 'Control+d', 700)
    const d1 = (await boxes(d)).at(-1)
    // move the duplicate by (+60,+30) with a mouse drag, then Ctrl+D again
    await drag(d, d1!.x + 40, d1!.y + 30, d1!.x + 100, d1!.y + 60)
    const d1moved = (await boxes(d)).at(-1)
    await key(d, 'Control+d', 700)
    const d2 = (await boxes(d)).at(-1)
    await key(d, 'Control+d', 700)
    const d3 = (await boxes(d)).at(-1)
    out.ctrlD = { orig: (await boxes(d))[1], d1, d1moved, d2, d3 }
    const before = (await boxes(d)).length
    await key(d, 'F4', 700)
    out.f4AfterCtrlD = { before, after: (await boxes(d)).length }
    await key(d, 'Control+y', 700)
    out.ctrlYAfterCtrlD = { before, after: (await boxes(d)).length, note: 'PowerPoint Ctrl+Y repeats when nothing to redo' }
    // undo count for one Ctrl+D
    const c0 = (await boxes(d)).length
    await key(d, 'Control+d', 700)
    await key(d, 'Control+z', 700)
    out.ctrlDUndo1 = { before: c0, afterUndo: (await boxes(d)).length }
  } finally {
    record(F, 'clipboard', out)
    await closeDeck(d, 'clip')
  }
})

test('group/ungroup/regroup, align, distribute, z-order, selection pane', async () => {
  test.setTimeout(150_000)
  const path = await fixtureCopy('fx-arrange.pptx')
  const d = await openDeck(path, 'arrange')
  const out: Record<string, unknown> = {}
  try {
    await railSelect(d, SLIDE)
    await blurToCanvas(d)
    await click(d, 140, 140)
    await click(d, 360, 228, ['Shift'])
    await key(d, 'Control+g', 700)
    const g = await nodes(d, SLIDE)
    out.group = { nodes: g.map((n) => ({ type: n.type, box: n.box, kids: n.children?.length })), sel: await selection(d) }
    await key(d, 'Control+z', 700)
    out.groupUndo1 = (await nodes(d, SLIDE)).map((n) => n.type)
    await key(d, 'Control+y', 700)
    out.groupRedo = (await nodes(d, SLIDE)).map((n) => n.type)
    await key(d, 'Control+Shift+g', 700)
    out.ungroup = { types: (await nodes(d, SLIDE)).map((n) => n.type), sel: await selection(d) }
    await key(d, 'Escape')
    await key(d, 'Control+Shift+j', 700)
    out.regroup = (await nodes(d, SLIDE)).map((n) => n.type)
    await key(d, 'Control+z', 700)
    await key(d, 'Control+z', 700)
    out.afterUndos = (await nodes(d, SLIDE)).map((n) => n.type)
    await save(d)
    const xml = await slideXml(path, 3)
    out.groupNameSaved = [...xml.matchAll(/<p:cNvPr id="\d+" name="([^"]*)"/g)].map((m) => m[1])
    await key(d, 'Escape')
    // align left with A,B,C
    await click(d, 140, 140)
    await click(d, 360, 228, ['Shift'])
    await click(d, 612, 84, ['Shift'])
    await cmd(d, 'align-objects', 'left')
    out.alignLeft3 = (await boxes(d)).slice(0, 3)
    await key(d, 'Control+z', 600)
    await cmd(d, 'align-objects', 'distribute-h')
    out.distributeH3 = (await boxes(d)).slice(0, 3)
    await key(d, 'Control+z', 600)
    // two objects distribute
    await key(d, 'Escape')
    await click(d, 140, 140)
    await click(d, 612, 84, ['Shift'])
    await cmd(d, 'align-objects', 'distribute-h')
    out.distributeH2 = [(await boxes(d))[0], (await boxes(d))[2]]
    await key(d, 'Control+z', 600)
    // single object align right → slide
    await key(d, 'Escape')
    await click(d, 612, 84)
    await cmd(d, 'align-objects', 'right')
    out.alignRight1 = (await boxes(d))[2]
    await key(d, 'Control+z', 600)
    // z-order: select A (bottom) and press Ctrl+Shift+] / Ctrl+] / Ctrl+[ / Ctrl+Shift+[
    await key(d, 'Escape')
    const order = async () => (await selection(d), (await nodes(d, SLIDE)).map((n) => `${n.type}@${n.box.x}`))
    out.zInitial = await order()
    await click(d, 140, 140)
    await key(d, 'Control+]', 600)
    out.zCtrlRightBracket = await order()
    await key(d, 'Control+Shift+]', 600)
    out.zCtrlShiftRightBracket = await order()
    await key(d, 'Control+[', 600)
    out.zCtrlLeftBracket = await order()
    await key(d, 'Control+Shift+[', 600)
    out.zCtrlShiftLeftBracket = await order()
    await key(d, 'Alt+F10', 600)
    out.selectionPane = await d.page.evaluate(() => {
      const p = document.querySelector('.selection-pane')
      return p ? [...p.querySelectorAll('.selection-pane-row')].map((r) => r.textContent?.trim()) : null
    })
  } finally {
    record(F, 'arrange', out)
    await closeDeck(d, 'arrange')
  }
})
