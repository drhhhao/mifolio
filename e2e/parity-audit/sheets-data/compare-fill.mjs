import { readFileSync, writeFileSync } from 'node:fs'
import { join, dirname } from 'node:path'
import { fileURLToPath } from 'node:url'
const R = join(dirname(fileURLToPath(import.meta.url)), '../results/sheets-data')
const ex = JSON.parse(readFileSync(join(R, 'excel-fill.json'), 'utf8').replace(/^\uFEFF/, ''))
const mi = JSON.parse(readFileSync(join(R, 'mifolio-fill.json'), 'utf8'))
const out = []
for (let i = 0; i < ex.length; i++) {
  const e = ex[i], m = mi[i]
  const isF = e.id.startsWith('formula')
  const eSeq = isF ? e.formulas : e.values.map((v) => (typeof v === 'number' ? +v.toFixed(6) : v))
  const mSeq = isF ? m.formulas : m.values.map((v) => (typeof v === 'number' ? +v.toFixed(6) : v === undefined ? null : v))
  const same = JSON.stringify(eSeq.map((v) => v ?? null)) === JSON.stringify(mSeq.map((v) => (v === '' ? null : v ?? null)))
  out.push({ id: e.id, mf: m.mf, same, excel: e.texts, excelValues: eSeq, mifolio: m.texts, mifolioValues: mSeq, fillErr: m.fillErr })
  console.log(same ? 'ok  ' : 'DIFF', e.id.padEnd(20), same ? '' : `\n     XL ${eSeq.join(' | ')}\n     MF ${mSeq.join(' | ')}  ${m.fillErr ?? ''}`)
}
writeFileSync(join(R, 'fill-diff.json'), JSON.stringify(out, null, 2))
console.log('total', out.length, 'same', out.filter((o) => o.same).length)
