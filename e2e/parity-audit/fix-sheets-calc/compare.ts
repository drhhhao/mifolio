// Prints the cases where the engine disagrees with Excel.
// Usage: npx tsx compare.ts <engine.json> <excel.json> [filterRegex]
import { readFileSync } from 'node:fs'

type V = string | number | boolean | null
interface R {
  f: string
  grid: V[][]
  text?: string
}
const [enginePath, excelPath, filter] = process.argv.slice(2)
const engine = JSON.parse(readFileSync(enginePath!, 'utf8')).results as R[]
const excel = JSON.parse(readFileSync(excelPath!, 'utf8')).results as R[]

function same(a: V, b: V): boolean {
  if (typeof a === 'number' && typeof b === 'number') {
    return Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a), Math.abs(b))
  }
  if ((a === null || a === '') && (b === null || b === '')) return true
  if (a === '#SPILL!' && typeof b === 'string' && b.startsWith('#')) return b === '#SPILL!'
  return a === b
}

let bad = 0
let setErr = 0
engine.forEach((e, i) => {
  const x = excel[i]!
  if (filter && !new RegExp(filter, 'i').test(e.f)) return
  if (x.grid[0]?.[0] === 'SETERR') {
    setErr += 1
    return
  }
  let diff = false
  for (let r = 0; r < 11 && !diff; r += 1) {
    for (let c = 0; c < 8 && !diff; c += 1) {
      const a = e.grid[r]?.[c] ?? null
      const b = x.grid[r]?.[c] ?? null
      if (!same(a, b)) diff = true
    }
  }
  if (!diff) return
  bad += 1
  const trim = (g: V[][]) => {
    const rows = g.map((line) => {
      let end = line.length
      while (end > 0 && line[end - 1] === null) end -= 1
      return line.slice(0, end)
    })
    while (rows.length > 1 && rows[rows.length - 1]!.length === 0) rows.pop()
    const s = JSON.stringify(rows.length === 1 && rows[0]!.length === 1 ? rows[0]![0] : rows)
    return s.length > 160 ? `${s.slice(0, 160)}...` : s
  }
  console.log(`${e.f}\n    excel=${trim(x.grid)}  ours=${trim(e.grid)}`)
})
console.log(`\n${bad} differ / ${engine.length} (Excel refused ${setErr})`)
