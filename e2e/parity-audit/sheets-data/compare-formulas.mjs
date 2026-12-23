// node compare-formulas.mjs -> results/sheets-data/formula-diff.json + console summary
import { readFileSync, writeFileSync } from 'node:fs'
import { join, dirname } from 'node:path'
import { fileURLToPath } from 'node:url'
const R = join(dirname(fileURLToPath(import.meta.url)), '../results/sheets-data')
const ex = JSON.parse(readFileSync(join(R, 'excel-formulas.json'), 'utf8').replace(/^\uFEFF/, ''))
const TAG = process.argv[2] || 'formulas'
const mi = JSON.parse(readFileSync(join(R, `mifolio-${TAG}.json`), 'utf8'))
const norm = (v) => (v === undefined || v === '' ? null : v)
function mval(m) {
  if (m.t === 3) return m.raw === true || m.raw === 1 || m.raw === 'TRUE'
  return norm(m.raw)
}
function cmp(a, b) {
  a = norm(a); b = norm(b)
  if (a === b) return 'exact'
  if (typeof a === 'number' && typeof b === 'number' && Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a), Math.abs(b))) return 'close'
  return 'diff'
}
const rows = []
let valDiff = 0, textDiff = 0, same = 0
for (let i = 0; i < ex.length; i++) {
  const e = ex[i], m = mi[i]
  const ev = e.v, mv = mval(m)
  const vc = cmp(ev, mv)
  const tc = (e.text ?? '') === (m.display ?? '') ? 'same' : 'diff'
  if (vc === 'diff') valDiff++
  else if (tc === 'diff') textDiff++
  else same++
  rows.push({ addr: e.addr, cat: e.cat, f: e.f, excel: ev, excelText: e.text, excelFmt: e.fmt, mifolio: mv, mifolioType: m.t, mifolioText: m.display, value: vc, text: tc })
}
writeFileSync(join(R, `formula-diff-${TAG}.json`), JSON.stringify(rows, null, 2))
console.log(`total ${rows.length} same ${same} valueDiff ${valDiff} textOnlyDiff ${textDiff}`)
for (const r of rows) if (r.value === 'diff') console.log('V', r.addr, r.f, '| XL', JSON.stringify(r.excel), r.excelText, '| MF', JSON.stringify(r.mifolio), r.mifolioText)
for (const r of rows) if (r.value !== 'diff' && r.text === 'diff') console.log('T', r.addr, r.f, '| XL', JSON.stringify(r.excelText), r.excelFmt, '| MF', JSON.stringify(r.mifolioText))
// spill
const es = JSON.parse(readFileSync(join(R, 'excel-spill.json'), 'utf8').replace(/^\uFEFF/, ''))
const ms = JSON.parse(readFileSync(join(R, 'mifolio-spill.json'), 'utf8'))
const srows = []
for (let i = 0; i < es.length; i++) {
  const e = es[i], m = ms[i]
  let diffs = []
  for (let r = 0; r < 11; r++) for (let c = 0; c < 6; c++) {
    const ev = e.grid[r]?.[c] ?? null
    let mv = m.grid[r]?.[c] ?? null
    if (m.types[r]?.[c] === 3) mv = mv === true || mv === 1
    if (cmp(ev, mv) === 'diff') diffs.push(`R${r}C${c}: XL=${JSON.stringify(ev)} MF=${JSON.stringify(mv)}`)
  }
  srows.push({ addr: e.addr, f: e.f, flag: e.flag, ok: diffs.length === 0, diffs })
  if (diffs.length) console.log('S', e.addr, e.f, e.flag, diffs.slice(0, 6).join(' ; '))
}
console.log(`spill total ${srows.length} same ${srows.filter((r) => r.ok).length}`)
writeFileSync(join(R, 'spill-diff.json'), JSON.stringify(srows, null, 2))
