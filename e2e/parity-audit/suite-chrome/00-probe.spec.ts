import { test } from '@playwright/test'
import { writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { OUT, close, launch, newDoc, outline, shellShot, shot } from './lib'

test.setTimeout(180_000)

test('probe dom outline zh', async () => {
  const s = await launch('probe')
  try {
    writeFileSync(join(OUT, 'probe-home.txt'), await outline(s.shell, 'body', 7))
    for (const k of ['docs', 'sheets', 'slides'] as const) {
      const p = await newDoc(s, k)
      writeFileSync(join(OUT, `probe-${k}.txt`), await outline(p, 'body', 14))
      await shot(s.app, p, `probe-${k}`)
    }
    writeFileSync(join(OUT, 'probe-shell.txt'), await outline(s.shell, 'body', 9))
    await shellShot(s.app, 'probe-shell')
  } finally {
    await close(s, 'probe')
  }
})
