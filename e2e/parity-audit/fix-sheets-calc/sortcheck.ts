import { readFileSync } from 'node:fs'
import { excelTextCompare } from '../../../apps/sheets/src/renderer/excel-parity/collation'
const T = 'C:/Users/Administrator/AppData/Local/Temp/parity/fix-sheets-calc/'
for (const f of ['sortout.json', 'punctout.json']) {
  const excel = JSON.parse(readFileSync(T + f, 'utf8')).fn as string[]
  const bad: string[] = []
  for (let i = 1; i < excel.length; i += 1) {
    if (excelTextCompare(excel[i - 1]!, excel[i]!) > 0) bad.push(`${JSON.stringify(excel[i - 1])}>${JSON.stringify(excel[i])}`)
  }
  console.log(f, excel.length, 'adjacent violations', bad.length, bad.slice(0, 40).join(' '))
}
