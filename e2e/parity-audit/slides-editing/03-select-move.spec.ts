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
  selection,
} from './lib'

const F = 'select-move'
// fixture slide 3 (index 2): A rect 96,96 96x96; B rect 288,192 144x72; C ellipse 576,48 72x72; T textbox 96,384 w288
const SLIDE = 2

async function sel(d: any): Promise<string[]> {
  const r = await selection(d)
  const all = await nodes(d, SLIDE)
  const name = (id: string) => {
    const i = all.findIndex((n) => n.id === id)
    return i >= 0 ? 'ABCT'[i] ?? id : id
  }
  return (r?.result?.elements ?? []).map(name)
}
const boxOf = async (d: any, i: number) => (await nodes(d, SLIDE))[i]?.box

test('selection: click, shift/ctrl click, marquee, Tab, Esc', async () => {
  test.setTimeout(120_000)
  const path = await fixtureCopy('fx-sel.pptx')
  const d = await openDeck(path, 'sel')
  const out: Record<string, unknown> = {}
  try {
    await railSelect(d, SLIDE)
    await blurToCanvas(d)
    out.nodes = await nodes(d, SLIDE)
    await click(d, 140, 140)
    out.clickA = await sel(d)
    await click(d, 360, 228, ['Shift'])
    out.shiftClickB = await sel(d)
    await click(d, 360, 228, ['Shift'])
    out.shiftClickBAgain = await sel(d)
    await click(d, 612, 84, ['Control'])
    out.ctrlClickC = await sel(d)
    await click(d, 612, 84, ['Control'])
    out.ctrlClickCAgain = await sel(d)
    await click(d, 1000, 600)
    out.clickBlank = await sel(d)
    await drag(d, 60, 60, 250, 250)
    out.marqueeFullA = await sel(d)
    await click(d, 1000, 600)
    await drag(d, 60, 60, 350, 240)
    out.marqueePartialB = await sel(d)
    await click(d, 1000, 600)
    await blurToCanvas(d)
    await key(d, 'Tab')
    out.tab1 = await sel(d)
    await key(d, 'Tab')
    out.tab2 = await sel(d)
    await key(d, 'Shift+Tab')
    out.shiftTab = await sel(d)
    await key(d, 'Control+a')
    out.ctrlA = await sel(d)
    await key(d, 'Escape')
    out.escAfterCtrlA = await sel(d)
    // enter text edit on T, then Esc steps
    await click(d, 140, 140)
    await key(d, 'F2')
    out.f2Editing = await d.page.evaluate(() => !!document.querySelector('.slide-text-editor'))
    await key(d, 'Escape')
    out.escFromEdit = { editing: await d.page.evaluate(() => !!document.querySelector('.slide-text-editor')), sel: await sel(d) }
    await key(d, 'Escape')
    out.escSecond = await sel(d)
  } finally {
    record(F, 'selection', out)
    await closeDeck(d, 'sel')
  }
})

test('nudge with arrows; snap off/on; Ctrl+arrow; Shift+arrow', async () => {
  test.setTimeout(120_000)
  const path = await fixtureCopy('fx-nudge.pptx')
  const d = await openDeck(path, 'nudge')
  const out: Record<string, unknown> = {}
  try {
    await railSelect(d, SLIDE)
    await blurToCanvas(d)
    out.viewSettings = await d.page.evaluate(() => (window as any).slidesApi.getViewSettings())
    out.zoom = await d.page.evaluate(() => document.querySelector('.zoom-value, .status-zoom')?.textContent ?? null)
    await click(d, 140, 140)
    const b0 = await boxOf(d, 0)
    await key(d, 'ArrowRight')
    const b1 = await boxOf(d, 0)
    await key(d, 'ArrowRight')
    const b2 = await boxOf(d, 0)
    await key(d, 'Control+ArrowRight')
    const b3 = await boxOf(d, 0)
    out.snapOff = { b0, b1, b2, ctrl: b3 }
    await cmd(d, 'toggle-snap-to-grid')
    await blurToCanvas(d)
    out.viewSettingsSnapOn = await d.page.evaluate(() => (window as any).slidesApi.getViewSettings())
    await key(d, 'ArrowDown')
    const c1 = await boxOf(d, 0)
    await key(d, 'ArrowDown')
    const c2 = await boxOf(d, 0)
    await key(d, 'Control+ArrowDown')
    const c3 = await boxOf(d, 0)
    out.snapOn = { c1, c2, ctrl: c3 }
    await key(d, 'Shift+ArrowRight')
    out.shiftRight = await boxOf(d, 0)
    await key(d, 'Shift+ArrowUp')
    out.shiftUp = await boxOf(d, 0)
    await key(d, 'Alt+ArrowRight')
    out.altRight = await boxOf(d, 0)
    await key(d, 'Alt+ArrowLeft')
    await key(d, 'Alt+ArrowLeft')
    out.altLeftTwice = await boxOf(d, 0)
    await key(d, 'Control+Alt+ArrowRight')
    out.ctrlAltRight = await boxOf(d, 0)
  } finally {
    record(F, 'nudge', out)
    await closeDeck(d, 'nudge')
  }
})

test('mouse move: drag, shift-drag axis lock, ctrl-drag copy, undo count', async () => {
  test.setTimeout(120_000)
  const path = await fixtureCopy('fx-drag.pptx')
  const d = await openDeck(path, 'drag')
  const out: Record<string, unknown> = {}
  try {
    await railSelect(d, SLIDE)
    await blurToCanvas(d)
    // plain drag of B by (+50,+40)
    await click(d, 360, 228)
    await drag(d, 360, 228, 410, 268)
    out.dragB = await boxOf(d, 1)
    await blurToCanvas(d)
    await key(d, 'Control+z', 500)
    out.dragBUndo1 = await boxOf(d, 1)
    // shift drag of A by (+150,+25) → PowerPoint locks to horizontal
    await click(d, 144, 144)
    await drag(d, 144, 144, 294, 169, ['Shift'])
    out.shiftDragA = await boxOf(d, 0)
    // ctrl drag C → copy
    const n0 = (await nodes(d, SLIDE)).length
    await click(d, 612, 84)
    await drag(d, 612, 84, 712, 184, ['Control'])
    const after = await nodes(d, SLIDE)
    out.ctrlDragC = { countBefore: n0, countAfter: after.length, original: after[2]?.box, last: after.at(-1)?.box, sel: await sel(d) }
    await blurToCanvas(d)
    await key(d, 'Control+z', 500)
    out.ctrlDragUndo1 = (await nodes(d, SLIDE)).length
  } finally {
    record(F, 'drag', out)
    await closeDeck(d, 'drag')
  }
})
