import { test } from '@playwright/test'
import { writeFileSync } from 'node:fs'
import { join } from 'node:path'
import {
  OUT,
  closeDeck,
  insertShape,
  key,
  nodes,
  openDeck,
  record,
  renderSlides,
  save,
  scratchPptx,
  slideXml,
  stageInfo,
  shot,
  blurToCanvas,
} from './lib'

test('probe: new deck, render tree, insert rect', async () => {
  test.setTimeout(150_000)
  const path = await scratchPptx('probe.pptx')
  const d = await openDeck(path, 'probe')
  try {
    const s0 = await renderSlides(d)
    writeFileSync(join(OUT, 'probe-raw-slide0.json'), JSON.stringify(s0[0], null, 1).slice(0, 200_000))
    const st = await stageInfo(d)
    await shot(d, 'probe-initial')
    await insertShape(d, 'rect', { x: 200, y: 150 })
    const n1 = await nodes(d, 0)
    const raw = (await renderSlides(d))[0]?.nodes?.filter((n: any) => !n.decoration)
    writeFileSync(join(OUT, 'probe-raw-rect.json'), JSON.stringify(raw, null, 1).slice(0, 100_000))
    await shot(d, 'probe-rect')
    await blurToCanvas(d)
    await key(d, 'Control+m', 800)
    const after = await renderSlides(d)
    await save(d)
    const x1 = await slideXml(path, 1)
    const x2 = await slideXml(path, 2)
    record('probe', 'result', {
      stage: st,
      slideCount0: s0.length,
      size: { w: s0[0]?.widthPx, h: s0[0]?.heightPx, scale: s0[0]?.scale },
      n1,
      afterCtrlM: after.length,
      slide2Nodes: after[1]?.nodes?.filter((n: any) => !n.decoration).map((n: any) => ({ t: n.type, ph: n.placeholder, name: n.name })),
      x1,
      x2,
    })
  } finally {
    await closeDeck(d, 'probe')
  }
})
