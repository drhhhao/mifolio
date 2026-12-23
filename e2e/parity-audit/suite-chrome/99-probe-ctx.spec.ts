import { test } from '@playwright/test'
import { writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { OUT, close, launch, menuCmd, newDoc, outline, shot } from './lib'

test.setTimeout(180_000)

test('probe contextual tabs + sheets ctx menu', async () => {
  const s = await launch('probe-ctx')
  try {
    const d = await newDoc(s, 'docs')
    await d.locator('.ProseMirror').click()
    await menuCmd(s.app, d, 'menu:command', 'insert-table-grid', '3,3')
    await d.waitForTimeout(800)
    writeFileSync(join(OUT, 'probe-docs-table-tabs.txt'), await outline(d, '.ribbon-tabs', 4))
    const sh = await newDoc(s, 'sheets')
    const g = await sh.evaluate(() => {
      for (const c of document.querySelectorAll('canvas')) {
        const r = c.getBoundingClientRect()
        if (r.width > 500 && r.height > 300) return { x: r.x, y: r.y }
      }
      return null
    })
    await sh.mouse.click(g!.x + 146, g!.y + 54)
    const before = await sh.evaluate(() => document.body.querySelectorAll('*').length)
    await sh.mouse.click(g!.x + 146, g!.y + 54, { button: 'right' })
    await sh.waitForTimeout(1000)
    await shot(s.app, sh, 'probe-sheets-ctx')
    writeFileSync(
      join(OUT, 'probe-sheets-ctx.txt'),
      `${before}\n` +
        (await sh.evaluate(() =>
          Array.from(document.querySelectorAll<HTMLElement>('body *'))
            .filter((e) => {
              const r = e.getBoundingClientRect()
              const z = getComputedStyle(e).position
              return r.width > 100 && r.height > 150 && (z === 'fixed' || z === 'absolute')
            })
            .map((e) => `${e.tagName}.${String(e.className).slice(0, 80)} ${Math.round(e.getBoundingClientRect().x)},${Math.round(e.getBoundingClientRect().y)} :: ${(e.innerText || '').replace(/\s+/g, ' ').slice(0, 400)}`)
            .join('\n'),
        )),
    )
    const sl = await newDoc(s, 'slides')
    await menuCmd(s.app, sl, 'slides:menu', 'insert-shape', 'rect')
    const st = (await sl.locator('.stage-wrap .konvajs-content').boundingBox())!
    await sl.mouse.click(st.x + st.width * 0.3, st.y + st.height * 0.75)
    await sl.waitForTimeout(800)
    writeFileSync(join(OUT, 'probe-slides-shape-tabs.txt'), await outline(sl, '.ribbon-tabs', 5))
    await shot(s.app, sl, 'probe-slides-shape')
  } finally {
    await close(s, 'probe-ctx')
  }
})
