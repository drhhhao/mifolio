/**
 * Corrections to the formula engine outside the function executors: numeric
 * literals, number-to-text joins, odd roots of negatives, date text in
 * arithmetic, the value a formula cell ends up with, defined names after a
 * structural edit, circular references and the A1# operator.
 *
 * Prototype patches are process-wide and reference-counted; service patches
 * belong to one Univer instance.
 */
import { ICommandService } from '@univerjs/core'
import {
  ArrayValueObject,
  AstTreeBuilder,
  IFormulaDependencyGenerator,
  IFormulaRuntimeService,
  IFunctionService,
  LexerNode,
  NullValueObject,
  NumberValueObject,
  RemoveDefinedNameMutation,
  SetDefinedNameMutation,
  StringValueObject,
  SuffixNodeFactory,
  ValueNodeFactory,
} from '@univerjs/engine-formula'

import type { UniverRuntime } from '../univer-state'
import { excelNumberLiteral, excelNumberText } from './number-text'
import { parseExcelNumber } from './misc-functions'
import { num, rowsOf, str, valueError, type Value } from './values'

type Method = (this: Value, ...args: Value[]) => Value

function patch(proto: object, name: string, make: (original: Method) => Method): () => void {
  const target = proto as Record<string, Method>
  const original = target[name]!
  const own = Object.prototype.hasOwnProperty.call(target, name)
  target[name] = make(original)
  return () => {
    if (own) target[name] = original
    else delete target[name]
  }
}

/// -(8^(1/3)): a negative base has a real result under an odd root.
export function oddRoot(base: number, exponent: number): number | null {
  if (base >= 0 || Number.isInteger(exponent)) return null
  const degree = 1 / exponent
  const rounded = Math.round(degree)
  if (Math.abs(degree - rounded) > 1e-9 || Math.abs(rounded % 2) !== 1) return null
  return -((-base) ** exponent)
}

function installValuePatches(): () => void {
  const numberProto = NumberValueObject.prototype as unknown as object
  const stringProto = StringValueObject.prototype as unknown as object
  const asText = (value: Value): Value =>
    value.isNumber() ? str(excelNumberText(Number(value.getValue()))) : value
  const undo: (() => void)[] = []
  for (const name of ['concatenateFront', 'concatenateBack'] as const) {
    undo.push(
      patch(
        numberProto,
        name,
        (original) =>
          function (other) {
            if (other.isArray()) return original.call(this, other)
            const own = str(excelNumberText(Number(this.getValue())))
            return (own[name] as Method).call(own, asText(other))
          },
      ),
      patch(
        stringProto,
        name,
        (original) =>
          function (other) {
            return original.call(this, other.isArray() ? other : asText(other))
          },
      ),
    )
  }
  undo.push(
    patch(
      numberProto,
      'pow',
      (original) =>
        function (other) {
          if (!other.isArray() && !this.isError()) {
            const exponent = other.isString() ? other.convertToNumberObjectValue() : other
            if (!exponent.isError()) {
              const root = oddRoot(Number(this.getValue()), Number(exponent.getValue()))
              if (root !== null) return num(root)
            }
          }
          return original.call(this, other)
        },
    ),
    patch(
      stringProto,
      'convertToNumberObjectValue',
      (original) =>
        function () {
          const own = parseExcelNumber(String(this.getValue()))
          if (own === undefined) return original.call(this)
          return own === null ? valueError() : num(own)
        },
    ),
  )
  undo.push(
    // A one-cell reference compares as its cell: the column cache behind the
    // array form misses empty cells (=A10=FALSE).
    patch(
      ArrayValueObject.prototype as unknown as object,
      'compare',
      (original) =>
        function (...args) {
          const self = this as unknown as ArrayValueObject
          if (self.getRowCount() === 1 && self.getColumnCount() === 1 && !args[0]!.isArray()) {
            const cell = (self.get(0, 0) ?? NullValueObject.create()) as unknown as Value
            return (cell.compare as unknown as Method).apply(cell, args)
          }
          return original.apply(this, args)
        },
    ),
  )
  return () => undo.reverse().forEach((restore) => restore())
}

let valuePatchCount = 0
let removeValuePatches: (() => void) | null = null

function retainValuePatches(): () => void {
  if (valuePatchCount++ === 0) removeValuePatches = installValuePatches()
  return () => {
    if (--valuePatchCount === 0) removeValuePatches?.()
  }
}

const NUMERIC_LITERAL = /^-?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/
const SIGNED_LITERAL =
  /^(?:(-+)((?:TRUE|FALSE)|"(?:[^"]|"")*")|(-{2,})((?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?))$/i

interface NodeLike {
  execute(): void
  setValue(value: Value): void
  readonly value?: Value
}

/** -TRUE, --"1.5": the engine reads the leftover sign as part of a name. */
function signedLiteral(token: string): NodeLike | null {
  const match = SIGNED_LITERAL.exec(token.trim())
  if (!match) return null
  const signs = (match[1] ?? match[3])!
  const body = (match[2] ?? match[4])!
  const text = body.startsWith('"')
    ? body.slice(1, -1).replace(/""/g, '"')
    : /^(true|false)$/i.test(body)
      ? String(Number(body.toUpperCase() === 'TRUE'))
      : body
  const parsed = Number(text)
  const value =
    text.trim() === '' || !Number.isFinite(parsed)
      ? valueError()
      : num(signs.length % 2 ? -parsed : parsed)
  return { execute() {}, setValue() {}, value }
}

/** Numeric literals are numbers however they are written; --TRUE is 1. */
function patchLiterals(factory: ValueNodeFactory, builder: AstTreeBuilder): () => void {
  const values = factory as unknown as { create(token: string): NodeLike }
  const tree = builder as unknown as { _checkAstNode(item: unknown): unknown }
  const create = values.create
  const check = tree._checkAstNode
  values.create = function (token) {
    const node = create.call(this, token)
    const text = String(token).trim()
    if (NUMERIC_LITERAL.test(text)) {
      node.execute = () => node.setValue(num(excelNumberLiteral(text)))
    }
    return node
  }
  tree._checkAstNode = function (item) {
    const literal = typeof item === 'string' ? signedLiteral(item) : null
    if (!literal) return check.call(this, item)
    const node = create.call(values, '0')
    node.execute = () => node.setValue(literal.value!)
    return node
  }
  return () => {
    values.create = create
    tree._checkAstNode = check
  }
}

/** Formula results carry no number format: the cell keeps its own, as in Excel. */
function finalValue(variant: Value): Value {
  const value = variant as Value & {
    getRangePosition?(): {
      startRow: number
      endRow: number
      startColumn: number
      endColumn: number
    }
    toArrayValueObject?(): Value
  }
  const plain = (cell: Value): Value =>
    cell.isNumber() && (cell as unknown as NumberValueObject).getPattern()
      ? num(Number(cell.getValue()))
      : cell
  let array: Value | null = null
  if (value.isReferenceObject()) {
    const range = value.getRangePosition?.()
    if (!range || (range.startRow === range.endRow && range.startColumn === range.endColumn)) {
      return variant
    }
    array = value.toArrayValueObject!()
  } else if (value.isValueObject() && value.isArray()) array = value
  if (!array) return value.isValueObject() ? plain(variant) : variant
  const rows = rowsOf(array)
  const coerced = rows.map((row) => row.map((cell) => (cell.isNull() ? num(0) : plain(cell))))
  if (coerced.every((row, r) => row.every((cell, c) => cell === rows[r]![c]))) return variant
  if (coerced.length === 1 && coerced[0]!.length === 1) return coerced[0]![0]!
  return ArrayValueObject.create({
    calculateValueList: coerced,
    rowCount: coerced.length,
    columnCount: coerced[0]!.length,
    unitId: '',
    sheetId: '',
    row: 0,
    column: 0,
  })
}

export interface CircularCell {
  readonly unitId: string
  readonly sheetId: string
  readonly row: number
  readonly column: number
}

interface DependencyTreeLike {
  readonly treeId: number
  readonly unitId: string
  readonly subUnitId: string
  readonly row: number
  readonly column: number
  toRTreeItem(): unknown
}

/** Members of dependency cycles (Tarjan's strongly connected components). */
export function cycleMembers(
  ids: Iterable<number>,
  precedents: (id: number) => Iterable<number>,
): Set<number> {
  const index = new Map<number, number>()
  const low = new Map<number, number>()
  const stack: number[] = []
  const onStack = new Set<number>()
  const members = new Set<number>()
  for (const root of ids) {
    if (index.has(root)) continue
    const work: { id: number; next: number[]; self: boolean }[] = []
    const open = (id: number) => {
      index.set(id, index.size)
      low.set(id, index.get(id)!)
      stack.push(id)
      onStack.add(id)
      const next = [...precedents(id)]
      work.push({ id, next, self: next.includes(id) })
    }
    open(root)
    while (work.length > 0) {
      const frame = work[work.length - 1]!
      const next = frame.next.pop()
      if (next !== undefined) {
        if (!index.has(next)) open(next)
        else if (onStack.has(next)) {
          low.set(frame.id, Math.min(low.get(frame.id)!, index.get(next)!))
        }
        continue
      }
      work.pop()
      const parent = work[work.length - 1]
      if (parent) low.set(parent.id, Math.min(low.get(parent.id)!, low.get(frame.id)!))
      if (low.get(frame.id) !== index.get(frame.id)) continue
      const component: number[] = []
      let member: number
      do {
        member = stack.pop()!
        onStack.delete(member)
        component.push(member)
      } while (member !== frame.id)
      if (component.length > 1 || frame.self) component.forEach((id) => members.add(id))
    }
  }
  return members
}

export interface EnginePatchOptions {
  readonly isIterative: () => boolean
  readonly onCircularReference?: ((cells: CircularCell[]) => void) | undefined
}

export function installEnginePatches(
  runtime: UniverRuntime,
  options: EnginePatchOptions,
): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const undo: (() => void)[] = [retainValuePatches()]
  const functionService = injector.get(IFunctionService) as IFunctionService & {
    deleteFormulaAstCacheKey(...tokens: string[]): void
  }
  const clearAstCache = () => functionService.deleteFormulaAstCacheKey('')

  undo.push(patchLiterals(injector.get(ValueNodeFactory), injector.get(AstTreeBuilder)))

  // The engine caches parsed formulas with a name's old range baked in.
  const commands = injector.get(ICommandService)
  const nameWatch = commands.onCommandExecuted((command) => {
    if (command.id === SetDefinedNameMutation.id || command.id === RemoveDefinedNameMutation.id) {
      clearAstCache()
    }
  })
  undo.push(() => nameWatch.dispose())

  const runtimeService = injector.get(IFormulaRuntimeService)

  // Circular references: Excel shows 0 and warns unless iteration is on.
  const circular = new Set<string>()
  const key = (unitId: string, sheetId: string, row: number, column: number) =>
    `${unitId}\u0001${sheetId}\u0001${row}:${column}`
  const generator = injector.get(IFormulaDependencyGenerator) as unknown as {
    _checkIsCycleDependency(trees: DependencyTreeLike[]): boolean
    _dependencyTreeCache: Map<number, DependencyTreeLike>
    _dependencyManagerService: { searchDependency(item: unknown): Iterable<number> }
  }
  const checkCycle = generator._checkIsCycleDependency
  generator._checkIsCycleDependency = function (trees) {
    circular.clear()
    const hasCycle = checkCycle.call(this, trees)
    if (!hasCycle) return false
    const members = cycleMembers(
      trees.map((tree) => tree.treeId),
      (id) => {
        const node = this._dependencyTreeCache.get(id)
        if (!node) return []
        return [...this._dependencyManagerService.searchDependency(node.toRTreeItem())].filter(
          (parent) => this._dependencyTreeCache.has(parent),
        )
      },
    )
    if (options.isIterative()) return true
    const cells: CircularCell[] = []
    for (const tree of trees) {
      if (!members.has(tree.treeId) || tree.row < 0 || tree.column < 0) continue
      circular.add(key(tree.unitId, tree.subUnitId, tree.row, tree.column))
      cells.push({
        unitId: tree.unitId,
        sheetId: tree.subUnitId,
        row: tree.row,
        column: tree.column,
      })
    }
    if (cells.length > 0) options.onCircularReference?.(cells)
    return true
  }
  undo.push(() => {
    generator._checkIsCycleDependency = checkCycle
  })

  const setRuntimeData = runtimeService.setRuntimeData.bind(runtimeService)
  runtimeService.setRuntimeData = (variant) => {
    const current = runtimeService as unknown as {
      currentUnitId: string
      currentSubUnitId: string
      currentRow: number
      currentColumn: number
    }
    const inCycle =
      circular.size > 0 &&
      circular.has(
        key(
          current.currentUnitId,
          current.currentSubUnitId,
          current.currentRow,
          current.currentColumn,
        ),
      )
    setRuntimeData((inCycle ? num(0) : finalValue(variant as Value)) as typeof variant)
  }
  undo.push(() => {
    runtimeService.setRuntimeData = setRuntimeData
  })

  clearAstCache()
  return {
    dispose() {
      undo.reverse().forEach((restore) => restore())
    },
  }
}

interface SuffixNodeLike {
  _handlerPound(value: unknown): Value
}

const BARE_SPILL_REFERENCE = /^((?:'(?:[^']|'')*'!|[^'"#!()]*!)?\$?[A-Za-z]{1,3}\$?\d+)#$/

/** `A1#` reads the spill range of the formula in A1. */
export function installSpillReferenceOperator(
  runtime: UniverRuntime,
  spill: (anchor: unknown) => Value,
): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const factory = injector.get(SuffixNodeFactory) as unknown as {
    checkAndCreateNodeType(node: LexerNode): object | undefined
  }
  const suffixNode = () => {
    const token = new LexerNode()
    token.setToken('#')
    return factory.checkAndCreateNodeType(token)
  }
  const node = suffixNode()
  if (!node) return { dispose() {} }
  // A formula that is only `=A1#` reaches the reference parser as one token.
  const tree = injector.get(AstTreeBuilder) as unknown as {
    _checkAstNode(item: unknown): unknown
  }
  const check = tree._checkAstNode
  tree._checkAstNode = function (item) {
    const match = typeof item === 'string' ? BARE_SPILL_REFERENCE.exec(item.trim()) : null
    if (!match) return check.call(this, item)
    const reference = check.call(this, match[1]) as { setParent(parent: object): void }
    const spilled = suffixNode()!
    reference.setParent(spilled)
    return spilled
  }
  const proto = Object.getPrototypeOf(node) as SuffixNodeLike
  const original = proto._handlerPound
  const patched = (value: unknown) => spill(value)
  proto._handlerPound = patched
  return {
    dispose() {
      tree._checkAstNode = check
      if (proto._handlerPound === patched) proto._handlerPound = original
    },
  }
}
