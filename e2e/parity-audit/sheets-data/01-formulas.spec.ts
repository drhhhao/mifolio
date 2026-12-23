import { test } from '@playwright/test'
import { openWorkbook, closeSession, seed, uv, settle, saveJson, snap, readTsv, saveWorkbook } from './lib'

/**
 * Formula parity: the same 370 scalar formulas + 32 spill formulas that
 * excel-formulas.ps1 writes through COM (Formula2) are written here through
 * the Univer facade, then raw value / cell type / display text are recorded.
 * The workbook is saved so excel-readback.ps1 can open Mifolio's file.
 */
async function run(tag: string, withSpill: boolean): Promise<void> {
  const cases = await readTsv('formulas.tsv')
  const spill = withSpill ? await readTsv('spill.tsv') : []
  const s = await openWorkbook(tag)
  try {
    await seed(s.sheets)
    await uv(s.sheets, `ws.setColumnWidth(10, 450); ws.setColumnWidths(13, 6, 220); ws.setColumnWidth(3, 110)`)
    await uv(
      s.sheets,
      `const cells = arg.map((f) => [{ f }]); await ws.getRange(1, 10, cells.length, 1).setValues(cells)`,
      cases.map((c) => c.f),
    )
    for (let i = 0; i < spill.length; i++) {
      const r = 1 + 12 * i
      await uv(
        s.sheets,
        `if (arg.block) await ws.getRange(arg.r + 1, 13).setValue('X'); await ws.getRange(arg.r, 13).setValue(arg.f)`,
        { r, f: spill[i]!.f, block: spill[i]!.flag === 'BLOCK' },
      )
    }
    await settle(s.sheets, 4000)
    const out = await uv<unknown[]>(
      s.sheets,
      `
      const res = []
      for (let i = 0; i < arg.length; i++) {
        const rg = ws.getRange(i + 1, 10)
        const cd = rg.getCellData() || {}
        res.push({ addr: 'K' + (i + 2), f: arg[i], raw: rg.getRawValue(), value: rg.getValue(), t: cd.t ?? null, display: rg.getDisplayValue(), formula: rg.getFormula() })
      }
      return res
      `,
      cases.map((c) => c.f),
    )
    await saveJson(`mifolio-${tag}.json`, out)
    const sout = await uv<unknown[]>(
      s.sheets,
      `
      const res = []
      for (let i = 0; i < arg.length; i++) {
        const r = 1 + 12 * i
        const rg = ws.getRange(r, 13, 11, 6)
        const anchor = ws.getRange(r, 13)
        res.push({ addr: 'N' + (r + 1), f: arg[i], grid: rg.getValues(), raw: rg.getRawValues(), display: anchor.getDisplayValue(), types: rg.getCellDatas().map((row) => row.map((c) => (c ? c.t ?? null : null))) })
      }
      return res
      `,
      spill.map((c) => c.f),
    )
    if (withSpill) await saveJson('mifolio-spill.json', sout)
    // does anything (e.g. SORT) disturb the source data seen by the engine?
    await uv(s.sheets, `await ws.getRange('U2').setValue('=TEXTJOIN("|",FALSE,A2:A11)'); await ws.getRange('U3').setValue('=TEXTJOIN("|",FALSE,B2:B11)')`)
    await settle(s.sheets, 1500)
    const integrity = await uv(s.sheets, `return { cellsA: ws.getRange('A2:A11').getRawValues().map((r) => r[0]), cellsB: ws.getRange('B2:B11').getRawValues().map((r) => r[0]), joinA: ws.getRange('U2').getValue(), joinB: ws.getRange('U3').getValue() }`)
    await saveJson(`mifolio-${tag}-integrity.json`, integrity)
    await uv(s.sheets, `ws.getRange('K2').activate()`)
    await snap(s.app, `${tag}-top.png`)
    await uv(s.sheets, `ws.getRange('N2').activate()`)
    await snap(s.app, 'spill-top.png')
    const saved = await saveWorkbook(s)
    // copies of Mifolio-saved xlsx get their sheet part stripped by a process on this machine,
    // so the Excel readback opens the scratch file in place (path recorded here)
    await saveJson(`mifolio-${tag}-save.json`, { saved, file: s.file })
  } finally {
    await closeSession(s, tag)
  }
}

test('formulas via facade: values and display text (with spill block)', async () => {
  test.setTimeout(300_000)
  await run('formulas', true)
})

test('formulas via facade: scalar formulas only (no SORT/spill on the sheet)', async () => {
  test.setTimeout(300_000)
  await run('formulas-nospill', false)
})

/** spill formulas without SORT/SORTBY in the same workbook (SORT disturbs other formulas, see above) */
async function runSpill(tag: string, pick: (f: string) => boolean): Promise<void> {
  const all = await readTsv('spill.tsv')
  const s = await openWorkbook(tag)
  try {
    await seed(s.sheets)
    await uv(s.sheets, `ws.setColumnWidths(13, 6, 220)`)
    const idx = all.map((c, i) => ({ c, i })).filter(({ c }) => pick(c.f))
    for (const { c, i } of idx) {
      const r = 1 + 12 * i
      await uv(
        s.sheets,
        `if (arg.block) await ws.getRange(arg.r + 1, 13).setValue('X'); await ws.getRange(arg.r, 13).setValue(arg.f)`,
        { r, f: c.f, block: c.flag === 'BLOCK' },
      )
    }
    await settle(s.sheets, 3000)
    const out = await uv<unknown[]>(
      s.sheets,
      `
      const res = []
      for (const { f, i } of arg) {
        const r = 1 + 12 * i
        const rg = ws.getRange(r, 13, 11, 6)
        res.push({ i, addr: 'N' + (r + 1), f, grid: rg.getValues(), display: ws.getRange(r, 13).getDisplayValue(), types: rg.getCellDatas().map((row) => row.map((c) => (c ? c.t ?? null : null))) })
      }
      return res
      `,
      idx.map(({ c, i }) => ({ f: c.f, i })),
    )
    await saveJson(`mifolio-${tag}.json`, out)
    await snap(s.app, `${tag}.png`)
  } finally {
    await closeSession(s, tag)
  }
}

const isSort = (f: string) => /^=SORT/.test(f)
test('spill formulas without SORT on the sheet', async () => {
  test.setTimeout(200_000)
  await runSpill('spill-nosort', (f) => !isSort(f))
})
for (const [n, f] of [['a', '=SORT(A2:A11)'], ['e', '=SORT(E2:E11)'], ['b', '=SORT(B2:B11,,-1)'], ['by', '=SORTBY(A2:A5,B2:B5,-1)']] as const) {
  test(`spill alone: ${f}`, async () => {
    test.setTimeout(120_000)
    await runSpill(`spill-sort-${n}`, (x) => x === f)
  })
}
