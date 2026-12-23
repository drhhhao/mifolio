// Calls every registered executor with array arguments and reports the ones that
// mutate an argument in place (the cached range arrays are shared between formulas).
// Usage: npx tsx mutation-scan.ts [--bare]
import {
  ArrayValueObject,
  BooleanValueObject,
  ErrorValueObject,
  IFunctionService,
  NullValueObject,
  NumberValueObject,
  StringValueObject,
  type BaseFunction,
  type BaseValueObject,
} from '@univerjs/engine-formula'
import { evaluate } from './engine'

type Raw = number | string | boolean | null

function value(v: Raw): BaseValueObject {
  if (v === null) return NullValueObject.create()
  if (typeof v === 'number') return NumberValueObject.create(v)
  if (typeof v === 'boolean') return BooleanValueObject.create(v)
  if (v.startsWith('#')) return ErrorValueObject.create(v as never) as never
  return StringValueObject.create(v)
}

function array(rows: Raw[][]): ArrayValueObject {
  return ArrayValueObject.create({
    calculateValueList: rows.map((row) => row.map(value)),
    rowCount: rows.length,
    columnCount: rows[0]!.length,
    unitId: '',
    sheetId: '',
    row: -1,
    column: -1,
  })
}

const snapshot = (a: ArrayValueObject) =>
  JSON.stringify(
    a.getArrayValue().map((row) => row.map((cell) => [cell?.getValue(), cell?.isNull()])),
  )

const shapes: Raw[][][] = [
  [[3], [1], ['#N/A'], [null], [2]],
  [[3, 'b', true, 1, '#DIV/0!']],
  [
    [5, 'z'],
    [4, 'y'],
    [9, 'x'],
    [1, 'w'],
    [7, 'v'],
  ],
  [
    [2, 1],
    [1, 2],
  ],
]

evaluate({ data: {}, cases: [] }, process.argv.includes('--bare')).then(({ univer }) => {
  const executors = univer.__getInjector().get(IFunctionService).getExecutors() as Map<
    string,
    BaseFunction
  >
  const guilty: string[] = []
  for (const [name, executor] of executors) {
    let bad = false
    for (const shape of shapes) {
      const extras: (() => BaseValueObject)[] = [
        () => NumberValueObject.create(1),
        () => NumberValueObject.create(2),
        () => StringValueObject.create('e'),
        () => array(shape),
      ]
      const combos: (() => BaseValueObject)[][] = [[]]
      for (const x of extras) {
        combos.push([x])
        for (const y of extras) combos.push([x, y])
      }
      for (const combo of combos) {
        const arrays = [array(shape), ...combo.map((make) => make())]
        const watched = arrays.filter((a) => a.isArray()) as ArrayValueObject[]
        const before = watched.map(snapshot)
        try {
          executor.setRefInfo('wb', 's1', 0, 0)
          ;(executor.calculate as (...a: BaseValueObject[]) => unknown).apply(executor, arrays)
        } catch {
          // many signatures reject these arguments
        }
        if (watched.some((a, i) => snapshot(a) !== before[i])) bad = true
        if (bad) break
      }
      if (bad) break
    }
    if (bad) guilty.push(name)
  }
  console.log('mutates its arguments:', guilty.join(' ') || 'none', `(${executors.size} scanned)`)
  process.exit(0)
})
