/**
 * Extra docs-editing probes that do not fit the shared case table:
 * Repeat (F4/Ctrl+Y) after keyboard vs ribbon commands, undo grouping with pauses,
 * undo of an AutoCorrect, Insert/overtype, Shift+click, F2 move, Shift+F5,
 * format painter single/double/Esc.
 */
import { test, type Page } from '@playwright/test'
import { closeAndSaveVideo } from '../../helpers'
import { launchDocs, resetDoc, setSel, snap, writeJson, closeStray } from './harness'

const T1 = ['Alpha beta gamma delta. Second sentence here.', 'Next paragraph text.', 'Third one.']

async function brief(ed: Page) {
  const s = await snap(ed)
  return { text: s.text, paras: s.paras.map((p: any) => `${p.type}${JSON.stringify(p.attrs)}`), runs: s.runs.filter((r: any) => r.marks) }
}

async function wordXY(ed: Page, off: number) {
  return ed.evaluate((off) => {
    const e = (window as any).__aidocs.editor
    const blocks: { start: number; len: number }[] = []
    e.state.doc.descendants((n: any, pos: number) => {
      if (n.isTextblock) {
        blocks.push({ start: pos + 1, len: n.content.size })
        return false
      }
      return true
    })
    let w = 0
    let pos = 1
    for (const bl of blocks) {
      if (off <= w + bl.len) {
        pos = bl.start + (off - w)
        break
      }
      w += bl.len + 1
    }
    const c1 = e.view.coordsAtPos(pos, 1)
    const c2 = e.view.coordsAtPos(pos + 1, -1)
    return { x: (c1.left + c2.left) / 2, y: (c1.top + c1.bottom) / 2 }
  }, off)
}

test('extra probes', async () => {
  test.setTimeout(240_000)
  const { launched, ed } = await launchDocs('extra')
  const out: Record<string, unknown> = {}
  const run = async (id: string, fn: () => Promise<void>) => {
    try {
      await closeStray(ed)
      await resetDoc(ed, T1)
      await setSel(ed, 6, 10)
      await fn()
      await ed.waitForTimeout(250)
      out[id] = await brief(ed)
    } catch (err) {
      out[id] = { error: String(err).slice(0, 300) }
    }
  }
  try {
    // Repeat after keyboard-run vs ribbon-run commands
    for (const [id, key] of [
      ['R-italic-F4', 'Control+KeyI'],
      ['R-underline-F4', 'Control+KeyU'],
      ['R-dblUnderline-F4', 'Control+Shift+KeyD'],
      ['R-grow-F4', 'Control+BracketRight'],
      ['R-subscript-F4', 'Control+Equal'],
    ] as const) {
      await run(id, async () => {
        await ed.keyboard.press(key)
        await setSel(ed, 11, 16)
        await ed.keyboard.press('F4')
      })
    }
    await run('R-italic-CtrlY', async () => {
      await ed.keyboard.press('Control+KeyI')
      await setSel(ed, 11, 16)
      await ed.keyboard.press('Control+KeyY')
    })
    await run('R-center-ribbon-F4', async () => {
      await setSel(ed, 8, 8)
      await ed.locator('[data-ribbon-body] button[aria-label^="Center"]').first().click()
      await setSel(ed, 50, 50)
      await ed.keyboard.press('F4')
    })
    await run('R-center-key-F4', async () => {
      await setSel(ed, 8, 8)
      await ed.keyboard.press('Control+KeyE')
      await setSel(ed, 50, 50)
      await ed.keyboard.press('F4')
    })
    // undo grouping with pauses between words
    await run('U-pause', async () => {
      await resetDoc(ed, [''])
      await setSel(ed, 0, 0)
      await ed.keyboard.type('Hello', { delay: 30 })
      await ed.waitForTimeout(900)
      await ed.keyboard.type(' world', { delay: 30 })
      await ed.waitForTimeout(900)
      await ed.keyboard.type(' foo', { delay: 30 })
      await ed.waitForTimeout(300)
      await ed.keyboard.press('Control+KeyZ')
    })
    await run('U-slowtype', async () => {
      await resetDoc(ed, [''])
      await setSel(ed, 0, 0)
      await ed.keyboard.type('Hello world', { delay: 600 })
      await ed.keyboard.press('Control+KeyZ')
    })
    await run('U-move-then-type', async () => {
      await resetDoc(ed, [''])
      await setSel(ed, 0, 0)
      await ed.keyboard.type('abc def', { delay: 30 })
      await ed.keyboard.press('ArrowLeft')
      await ed.keyboard.press('ArrowRight')
      await ed.keyboard.type(' ghi', { delay: 30 })
      await ed.keyboard.press('Control+KeyZ')
    })
    await run('A-undo-copyright', async () => {
      await resetDoc(ed, [''])
      await setSel(ed, 0, 0)
      await ed.keyboard.type('x (c) ', { delay: 30 })
      await ed.waitForTimeout(200)
      await ed.keyboard.press('Control+KeyZ')
    })
    await run('A-undo-twice-copyright', async () => {
      await resetDoc(ed, [''])
      await setSel(ed, 0, 0)
      await ed.keyboard.type('x (c) ', { delay: 30 })
      await ed.waitForTimeout(200)
      await ed.keyboard.press('Control+KeyZ')
      await ed.keyboard.press('Control+KeyZ')
    })
    await run('A-en-dash-single', async () => {
      await resetDoc(ed, [''])
      await setSel(ed, 0, 0)
      await ed.keyboard.type('a - b ', { delay: 30 })
    })
    // Insert key: Word toggles overtype (Options.INSKeyForOvertype = true)
    await run('K-Insert-overtype', async () => {
      await setSel(ed, 6, 6)
      await ed.keyboard.press('Insert')
      await ed.keyboard.type('XY', { delay: 30 })
      await ed.keyboard.press('Insert')
    })
    // Shift+click extends the selection
    await run('M-shift-click', async () => {
      const p = await wordXY(ed, 6)
      await ed.mouse.click(p.x, p.y)
      const q = await wordXY(ed, 14)
      await ed.keyboard.down('Shift')
      await ed.mouse.click(q.x, q.y)
      await ed.keyboard.up('Shift')
    })
    // double-click then Shift+click: Word extends by whole words
    await run('M-dbl-shift-click', async () => {
      const p = await wordXY(ed, 7)
      await ed.mouse.dblclick(p.x, p.y)
      const q = await wordXY(ed, 13)
      await ed.keyboard.down('Shift')
      await ed.mouse.click(q.x, q.y)
      await ed.keyboard.up('Shift')
    })
    // F2 move text: select, F2, put caret, Enter
    await run('K-F2-move', async () => {
      await ed.keyboard.press('F2')
      await setSel(ed, 67, 67)
      await ed.keyboard.press('Enter')
    })
    // Shift+F5 go back to last edit
    await run('K-ShiftF5', async () => {
      await setSel(ed, 50, 50)
      await ed.keyboard.type('Z')
      await setSel(ed, 0, 0)
      await ed.keyboard.press('Shift+F5')
    })
    // Format painter
    const painter = ed.getByRole('button', { name: /^Format Painter/ })
    await run('FP-single', async () => {
      await ed.keyboard.press('Control+KeyB')
      await painter.click()
      const a = await wordXY(ed, 13)
      await ed.mouse.click(a.x, a.y)
      await ed.waitForTimeout(200)
      const b = await wordXY(ed, 19)
      await ed.mouse.click(b.x, b.y)
      out['FP-single-pressed'] = await painter.getAttribute('aria-pressed')
    })
    await run('FP-double-esc', async () => {
      await ed.keyboard.press('Control+KeyB')
      await painter.dblclick()
      const a = await wordXY(ed, 13)
      await ed.mouse.click(a.x, a.y)
      await ed.waitForTimeout(200)
      const b = await wordXY(ed, 19)
      await ed.mouse.click(b.x, b.y)
      await ed.waitForTimeout(200)
      out['FP-double-pressed-before-esc'] = await painter.getAttribute('aria-pressed')
      await ed.keyboard.press('Escape')
      out['FP-double-pressed-after-esc'] = await painter.getAttribute('aria-pressed')
      const c = await wordXY(ed, 48)
      await ed.mouse.click(c.x, c.y)
    })
    // painter applied by dragging over a range
    await run('FP-drag', async () => {
      await ed.keyboard.press('Control+KeyI')
      await painter.click()
      const a = await wordXY(ed, 46)
      const b = await wordXY(ed, 58)
      await ed.mouse.move(a.x - 3, a.y)
      await ed.mouse.down()
      await ed.mouse.move(b.x, b.y, { steps: 5 })
      await ed.mouse.up()
    })
  } finally {
    writeJson('mifolio-extra.json', out)
    await closeAndSaveVideo(launched, 'pa-docs-editing-extra')
  }
})
