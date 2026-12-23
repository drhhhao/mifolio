/**
 * Slide show keyboard/mouse behaviour (PowerPoint for Windows keyset is the reference).
 * Fixture show.pptx (made by PowerPoint COM): 6 slides titled S1..S6, S3 hidden,
 * S2 has two On Click Fade effects. Play order is S1 S2 S4 S5 S6 (5 positions).
 */
import { test } from '@playwright/test'
import { statSync } from 'node:fs'
import {
  blur,
  closeDeck,
  key,
  openDeck,
  railSelect,
  record,
  scratchCopy,
  shot,
  showState,
  showUp,
  api,
  type Deck,
} from './lib'

const F = '01-show'

async function start(d: Deck, k = 'F5'): Promise<any> {
  if (await showUp(d)) {
    await key(d, 'Escape', 600)
  }
  await blur(d)
  await key(d, k, 1200)
  return showState(d)
}

async function home(d: Deck): Promise<void> {
  if (!(await showUp(d))) await start(d)
  await key(d, 'Home', 500)
}

test.describe.configure({ mode: 'serial' })

test('show: start keys, next/prev keys, click', async () => {
  test.setTimeout(240_000)
  const path = await scratchCopy('show-nav.pptx', 'show.pptx')
  const d = await openDeck(path, 'show-nav')
  const res: Record<string, unknown> = {}
  try {
    res.F5 = await start(d, 'F5')
    await shot(d, 'show-f5')
    for (const k of ['n', 'N', ' ', 'ArrowRight', 'ArrowDown', 'PageDown', 'Enter']) {
      await home(d)
      await key(d, k, 500)
      res[`next:${k}`] = (await showState(d))?.counter
    }
    for (const k of ['p', 'P', 'ArrowLeft', 'ArrowUp', 'PageUp', 'Backspace', 'Delete']) {
      await key(d, 'End', 500)
      await key(d, k, 500)
      res[`prev:${k}`] = (await showState(d))?.counter
    }
    // left click on the slide
    await home(d)
    const vp = d.page.viewportSize() ?? { width: 1280, height: 800 }
    await d.page.mouse.click(vp.width / 2, vp.height / 2)
    await d.page.waitForTimeout(600)
    res.leftClick = (await showState(d))?.counter
    // right click opens the show menu
    await d.page.mouse.click(vp.width / 2, vp.height / 2, { button: 'right' })
    await d.page.waitForTimeout(500)
    res.rightClick = await showState(d)
    res.rightMenuItems = await d.page.evaluate(() =>
      [...document.querySelectorAll('.ctx-menu [role="menuitem"], .ctx-menu button, .ctx-menu .ctx-item')]
        .map((e) => (e.textContent ?? '').trim())
        .filter(Boolean),
    )
    await shot(d, 'show-right-menu')
    await key(d, 'Escape', 400)
    res.afterMenuEsc = await showState(d)
    // Esc ends the show and lands on the slide being shown
    await key(d, 'End', 400)
    await key(d, 'Escape', 800)
    res.escShowUp = await showUp(d)
    res.escCurrentThumb = await d.page.evaluate(
      () => document.querySelector('.slide-list .thumb.active, .slide-list .thumb.selected, .slide-list .thumb[aria-selected="true"]')?.getAttribute('data-index'),
    )
    // Shift+F5 from slide 4 (index 3)
    await railSelect(d, 3)
    await blur(d)
    res.shiftF5_fromIdx3 = await start(d, 'Shift+F5')
    await key(d, 'Escape', 600)
    // Shift+F5 from the hidden slide (index 2)
    await railSelect(d, 2)
    await blur(d)
    res.shiftF5_fromHidden = await start(d, 'Shift+F5')
    await key(d, 'n', 500)
    res.shiftF5_fromHidden_next = (await showState(d))?.counter
    await key(d, 'Escape', 600)
    // Alt+F5 = Presenter View in PowerPoint
    await railSelect(d, 0)
    await blur(d)
    await key(d, 'Alt+F5', 1500)
    res.altF5 = {
      show: await showState(d),
      presenterDom: await d.page.evaluate(() =>
        [...document.querySelectorAll('[class]')]
          .map((e) => e.className)
          .filter((c) => typeof c === 'string' && /presenter|pv-/.test(c))
          .slice(0, 5),
      ),
    }
    await shot(d, 'show-alt-f5')
    await key(d, 'Escape', 800)
  } finally {
    record(F, 'nav', res)
    await closeDeck(d, 'show-nav')
  }
})

test('show: animations step, back step, hidden slide, goto, end of show', async () => {
  test.setTimeout(240_000)
  const path = await scratchCopy('show-anim.pptx', 'show.pptx')
  const d = await openDeck(path, 'show-anim')
  const res: Record<string, unknown> = {}
  try {
    await start(d)
    await key(d, 'n', 600)
    res.onS2 = (await showState(d))?.counter
    await key(d, 'n', 900)
    res.afterAnim1 = (await showState(d))?.counter
    await key(d, 'p', 900)
    res.backAfterAnim1 = (await showState(d))?.counter // PowerPoint: stays on S2 (2 / 5), animation reversed
    await home(d)
    await key(d, 'n', 500)
    await key(d, 'n', 700)
    await key(d, 'n', 700)
    res.afterAnim2 = (await showState(d))?.counter
    await key(d, 'n', 700)
    res.afterS2Done = (await showState(d))?.counter // hidden S3 skipped: 3 / 5 = S4
    // goto by number
    for (const seq of [['3'], ['4'], ['1'], ['9'], ['0'], ['2']]) {
      await key(d, 'End', 400)
      for (const c of seq) await key(d, c, 150)
      await key(d, 'Enter', 600)
      res[`goto:${seq.join('')}`] = (await showState(d))?.counter
    }
    // H on S2 shows the hidden S3 next
    await home(d)
    await key(d, 'n', 500)
    await key(d, 'h', 900)
    res.H_onS2 = (await showState(d))?.counter
    // Home / End
    await key(d, 'End', 500)
    res.End = (await showState(d))?.counter
    await key(d, 'Home', 500)
    res.Home = (await showState(d))?.counter
    // end of show
    await key(d, 'End', 500)
    await key(d, 'n', 700)
    res.pastLast = await showState(d)
    await shot(d, 'show-end')
    await key(d, 'p', 600)
    res.prevFromEnd = (await showState(d))?.counter
    await key(d, 'n', 500)
    await key(d, 'n', 800)
    res.clickPastEndExits = !(await showUp(d))
  } finally {
    record(F, 'anim-hidden-goto-end', res)
    await closeDeck(d, 'show-anim')
  }
})

test('show: black/white screens, pointers, ink, misc keys', async () => {
  test.setTimeout(240_000)
  const path = await scratchCopy('show-keys.pptx', 'show.pptx')
  const d = await openDeck(path, 'show-keys')
  const res: Record<string, unknown> = {}
  const st = async () => showState(d)
  try {
    await start(d)
    // screens
    for (const k of ['b', '.', 'w', ',']) {
      await home(d)
      await key(d, k, 400)
      const on = await st()
      await key(d, k, 400)
      const off = await st()
      res[`screen:${k}`] = { on: { black: on?.black, white: on?.white }, again: { black: off?.black, white: off?.white, counter: off?.counter } }
    }
    await home(d)
    await key(d, 'b', 400)
    await key(d, 'n', 500)
    res.blackThenN = await st() // PowerPoint: N leaves the black screen (no advance)
    await home(d)
    await key(d, 'b', 400)
    const vp = d.page.viewportSize() ?? { width: 1280, height: 800 }
    await d.page.mouse.click(vp.width / 2, vp.height / 2)
    await d.page.waitForTimeout(500)
    res.blackThenClick = await st()
    // pointer chords
    for (const k of ['Control+p', 'Control+a', 'Control+l', 'Control+e', 'Control+h', 'Control+i', 'Control+u', 'Control+m', 'a', '=']) {
      await home(d)
      await key(d, 'Control+a', 300)
      await key(d, k, 400)
      const s = await st()
      res[`ptr:${k}`] = { ink: s?.ink, hidden: s?.pointerHidden, counter: s?.counter }
    }
    // pen then draw then E erases
    await home(d)
    await key(d, 'Control+p', 300)
    await d.page.mouse.move(400, 300)
    await d.page.mouse.down()
    await d.page.mouse.move(600, 400, { steps: 8 })
    await d.page.mouse.up()
    await d.page.waitForTimeout(300)
    res.penStrokeDom = await d.page.evaluate(() => document.querySelectorAll('.slideshow svg path, .slideshow polyline, .slideshow canvas').length)
    await shot(d, 'show-pen')
    await key(d, 'e', 400)
    res.afterE = await d.page.evaluate(() => document.querySelectorAll('.slideshow svg path, .slideshow polyline, .slideshow canvas').length)
    await key(d, 'Control+a', 300)
    // misc
    for (const k of ['g', '+', 'Control+s', 'Control+t', 'F1', 'Shift+F10', 'Tab', 's']) {
      await home(d)
      const before = statSync(path).mtimeMs
      await key(d, k, 700)
      const s = await st()
      res[`misc:${k}`] = {
        state: s,
        fileSaved: statSync(path).mtimeMs !== before,
        dialogs: await d.page.evaluate(() =>
          [...document.querySelectorAll('.modal, [role="dialog"], .ctx-menu, .ss-help, .ss-all-slides')]
            .map((e) => e.className)
            .slice(0, 4),
        ),
      }
      // close whatever opened
      if (s?.grid) await key(d, 'Escape', 400)
      if (s?.menu) await key(d, 'Escape', 400)
      if (!(await showUp(d))) await start(d)
    }
    await home(d)
    await key(d, '-', 700)
    res['misc:-'] = { showUp: await showUp(d), state: await st() }
    if (!(await showUp(d))) await start(d)
    await key(d, 'Control+.', 700)
    res['misc:Ctrl+.'] = { showUp: await showUp(d) }
  } finally {
    record(F, 'screens-pointers-misc', res)
    await closeDeck(d, 'show-keys')
  }
})

test('show: loop until Esc, timings auto-advance, rehearse UI', async () => {
  test.setTimeout(240_000)
  const path = await scratchCopy('show-loop.pptx', 'show.pptx')
  const d = await openDeck(path, 'show-loop')
  const res: Record<string, unknown> = {}
  try {
    res.setupDefault = await api(d, 'getShowSetup')
    const setup = { ...(res.setupDefault as object), loop: true }
    res.setLoop = await api(d, 'setShowSetup', setup).catch((e: Error) => String(e))
    await start(d)
    await key(d, 'End', 400)
    await key(d, 'n', 800)
    res.loopPastLast = await showState(d)
    await key(d, 'Escape', 600)
    // timings: slide 1 advances after 1 s
    res.setAdvance = await api(d, 'setAdvanceTimes', { times: [{ slideIndex: 0, ms: 1000 }] }).catch((e: Error) => String(e))
    res.timingInfo0 = await api(d, 'getTransitionInfo', 0)
    await start(d)
    await d.page.waitForTimeout(2500)
    res.afterTimer = (await showState(d))?.counter
    await key(d, 'Escape', 600)
    res.showTimingApi = await api(d, 'getShowTiming', 0).catch((e: Error) => String(e))
  } finally {
    record(F, 'loop-timings', res)
    await closeDeck(d, 'show-loop')
  }
})
