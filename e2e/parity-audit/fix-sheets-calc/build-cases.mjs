// Builds cases.json (fixtures + cases.txt) into the given temp directory.
import { readFileSync, writeFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'

const here = dirname(fileURLToPath(import.meta.url))
const data = {}
const column = (letter, values, start = 1) =>
  values.forEach((value, i) => {
    if (value !== null) data[`${letter}${start + i}`] = value
  })
column('A', ['Name', 'Apple', 'banana', 'Cherry', 'apple', 'Date', '苹果', '香蕉', '橙子', null, 'Egg'])
column('B', ['Qty', 10, 20, 30, 40, 50, 60, 70, 80, null, 100])
column('C', ['Price', 1.5, 2.25, 3, -4, 0, 2.5, -2.5, 0.1, 0.2, 1234.5678])
column('D', ['Date', 45306, 45338, 45367, 45398, 45428, 45459, 45489, 45520, 45551, 45581])
column('E', ['Mixed', '1', 2, 'abc', true, false, null, ' 3 ', '1e3', '2024-01-01', 'ABC'])
column('F', ['Cat', 'x', 'y', 'x', 'z', 'y', 'x', 'x*', '?y', 'x', 'y'])
column('G', ['Score', 0, 50, 100, 200, 500])
column('H', ['Grade', 'F', 'D', 'C', 'B', 'A'])
column('I', ['姓名', '张三', '李四', '王五', '阿明', '赵六', '钱七', '重庆', '长沙', '单田', '曾国'])
column('J', ['Err', { f: '=1/0' }, { f: '=NA()' }, 5, 'x'])
column('K', ['x', 1, 2, 2, 3, 5, 8, 13, 21, 34, 55])
column('L', ['y', 2.5, 4, 4.5, 6, 9, 15, 25, 40, 66, 100])
column('M', ['Qty', '>20', null, 'Name', 'Cherry', null, 'Name', '*a*'])

const cases = []
let cat = ''
for (const line of readFileSync(join(here, process.argv[3] ?? 'cases.txt'), 'utf8').split(/\r?\n/)) {
  if (line.startsWith('## ')) cat = line.slice(3).trim()
  else if (line.trim()) cases.push({ f: line, cat })
}
writeFileSync(process.argv[2], JSON.stringify({ data, cases }))
console.log(cases.length, 'cases')
