import { afterEach, describe, expect, it, vi } from 'vitest'
import { Editor } from '@tiptap/core'
import { CellSelection } from '@tiptap/pm/tables'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { insertTableAt } from '../src/renderer/components/ribbon-tabs'
import {
  insertTableColumnAtIndex,
  insertTableRowAtIndex,
  selectTableCellAt,
  selectTableColumns,
} from '../src/renderer/editor/table-handle'

function makeTableEditor(rows = 2, cols = 3) {
  const host = document.createElement('div')
  document.body.appendChild(host)
  const editor = new Editor({
    element: host,
    extensions: editorExtensions,
    content: { type: 'doc', content: [{ type: 'docParagraph' }] },
  })
  insertTableAt(editor, rows, cols)
  let tablePos = -1
  const cells: number[] = []
  editor.state.doc.descendants((node, pos) => {
    if (tablePos < 0 && node.type.name === 'docTable') tablePos = pos
    if (node.type.name === 'docTableCell') cells.push(pos)
  })
  // Populate cells with R0C0, R0C1, ...
  let tr = editor.state.tr
  for (let i = cells.length - 1; i >= 0; i--) {
    const r = Math.floor(i / cols)
    const c = i % cols
    tr = tr.insertText(`R${r}C${c}`, cells[i]! + 2)
  }
  editor.view.dispatch(tr)
  cells.length = 0
  tablePos = -1
  editor.state.doc.descendants((node, pos) => {
    if (tablePos < 0 && node.type.name === 'docTable') tablePos = pos
    if (node.type.name === 'docTableCell') cells.push(pos)
  })
  return { editor, host, tablePos, cells }
}

function gridText(editor: Editor): string[][] {
  const out: string[][] = []
  editor.state.doc.descendants((node) => {
    if (node.type.name === 'docTableRow') {
      const row: string[] = []
      node.forEach((cell) => row.push(cell.textContent))
      out.push(row)
      return false
    }
    return true
  })
  return out
}

afterEach(() => {
  vi.restoreAllMocks()
  document.body.innerHTML = ''
})

describe('table-handle Word controls (P1-05)', () => {
  it('insertTableRowAtIndex inserts a row at exact index in a single undo step', () => {
    const { editor, tablePos } = makeTableEditor(2, 2)
    expect(gridText(editor)).toEqual([
      ['R0C0', 'R0C1'],
      ['R1C0', 'R1C1'],
    ])
    expect(insertTableRowAtIndex(editor.view, tablePos, 1)).toBe(true)
    expect(gridText(editor)).toEqual([
      ['R0C0', 'R0C1'],
      ['', ''],
      ['R1C0', 'R1C1'],
    ])
    // Single undo restores the original 2-row table
    expect(editor.commands.undo()).toBe(true)
    expect(gridText(editor)).toEqual([
      ['R0C0', 'R0C1'],
      ['R1C0', 'R1C1'],
    ])
    editor.destroy()
  })

  it('insertTableColumnAtIndex inserts a column at exact index in a single undo step', () => {
    const { editor, tablePos } = makeTableEditor(2, 2)
    expect(insertTableColumnAtIndex(editor.view, tablePos, 1, 624)).toBe(true)
    expect(gridText(editor)).toEqual([
      ['R0C0', '', 'R0C1'],
      ['R1C0', '', 'R1C1'],
    ])
    expect(editor.commands.undo()).toBe(true)
    expect(gridText(editor)).toEqual([
      ['R0C0', 'R0C1'],
      ['R1C0', 'R1C1'],
    ])
    editor.destroy()
  })

  it('selectTableColumns selects full columns as a CellSelection', () => {
    const { editor, tablePos } = makeTableEditor(2, 3)
    expect(selectTableColumns(editor.view, tablePos, 1, 1)).toBe(true)
    let sel = editor.state.selection
    expect(sel instanceof CellSelection).toBe(true)
    expect((sel as CellSelection).isColSelection()).toBe(true)
    expect((sel as CellSelection).ranges).toHaveLength(2)

    expect(selectTableColumns(editor.view, tablePos, 0, 2)).toBe(true)
    sel = editor.state.selection
    expect(sel instanceof CellSelection).toBe(true)
    expect((sel as CellSelection).ranges).toHaveLength(6)
    editor.destroy()
  })

  it('selectTableCellAt selects a single cell as a CellSelection', () => {
    const { editor, cells } = makeTableEditor(2, 2)
    expect(selectTableCellAt(editor.view, cells[2]!)).toBe(true)
    const sel = editor.state.selection
    expect(sel instanceof CellSelection).toBe(true)
    expect((sel as CellSelection).$anchorCell.pos).toBe(cells[2])
    expect((sel as CellSelection).$headCell.pos).toBe(cells[2])
    editor.destroy()
  })

  it('hovering edges reveals circular + insert row/col buttons, ↓ column selector, and ↗ cell selector', () => {
    const { editor, host, tablePos } = makeTableEditor(2, 2)

    const rect = (left: number, top: number, width: number, height: number): DOMRect =>
      ({
        left,
        top,
        width,
        height,
        right: left + width,
        bottom: top + height,
        x: left,
        y: top,
        toJSON: () => ({}),
      }) as DOMRect

    const stubRects = () => {
      const tableDom = editor.view.nodeDOM(tablePos) as HTMLTableElement
      const trs = Array.from(tableDom.querySelectorAll('tr'))
      const tds = Array.from(tableDom.querySelectorAll('td'))
      vi.spyOn(host, 'getBoundingClientRect').mockReturnValue(rect(0, 0, 800, 600))
      vi.spyOn(tableDom, 'getBoundingClientRect').mockReturnValue(rect(100, 100, 200, 80))
      vi.spyOn(trs[0]!, 'getBoundingClientRect').mockReturnValue(rect(100, 100, 200, 40))
      vi.spyOn(trs[1]!, 'getBoundingClientRect').mockReturnValue(rect(100, 140, 200, 40))
      vi.spyOn(tds[0]!, 'getBoundingClientRect').mockReturnValue(rect(100, 100, 100, 40))
      vi.spyOn(tds[1]!, 'getBoundingClientRect').mockReturnValue(rect(200, 100, 100, 40))
      vi.spyOn(tds[2]!, 'getBoundingClientRect').mockReturnValue(rect(100, 140, 100, 40))
      vi.spyOn(tds[3]!, 'getBoundingClientRect').mockReturnValue(rect(200, 140, 100, 40))
      return tableDom
    }

    // Hover between row 0 and row 1 along left edge -> circular + row button appears and inserts row 1
    let tableDom = stubRects()
    tableDom.dispatchEvent(
      new MouseEvent('mousemove', { bubbles: true, clientX: 100, clientY: 140 }),
    )
    const rowBtn = host.querySelector<HTMLButtonElement>('[data-testid="table-insert-row-btn"]')!
    expect(rowBtn.style.display).toBe('flex')
    rowBtn.click()
    expect(gridText(editor)).toHaveLength(3)
    editor.commands.undo()
    expect(gridText(editor)).toHaveLength(2)

    // Hover between col 0 and col 1 along top edge -> circular + col button appears and inserts col 1
    tableDom = stubRects()
    tableDom.dispatchEvent(
      new MouseEvent('mousemove', { bubbles: true, clientX: 200, clientY: 100 }),
    )
    const colBtn = host.querySelector<HTMLButtonElement>('[data-testid="table-insert-col-btn"]')!
    expect(colBtn.style.display).toBe('flex')
    colBtn.click()
    expect(gridText(editor)[0]).toHaveLength(3)
    editor.commands.undo()
    expect(gridText(editor)[0]).toHaveLength(2)

    // Hover over column 1 center near top edge -> ↓ column select button appears and selects col 1
    tableDom = stubRects()
    tableDom.dispatchEvent(
      new MouseEvent('mousemove', { bubbles: true, clientX: 250, clientY: 96 }),
    )
    const colSelBtn = host.querySelector<HTMLButtonElement>('[data-testid="table-col-select-btn"]')!
    expect(colSelBtn.style.display).toBe('flex')
    colSelBtn.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, button: 0, buttons: 1 }))
    window.dispatchEvent(new MouseEvent('mouseup', { bubbles: true, button: 0, buttons: 0 }))
    expect(editor.state.selection instanceof CellSelection).toBe(true)
    expect((editor.state.selection as CellSelection).isColSelection()).toBe(true)

    // Hover near bottom-left of cell 0 -> ↗ cell select button appears and selects cell 0
    tableDom = stubRects()
    tableDom.dispatchEvent(
      new MouseEvent('mousemove', { bubbles: true, clientX: 105, clientY: 135 }),
    )
    const cellSelBtn = host.querySelector<HTMLButtonElement>(
      '[data-testid="table-cell-select-btn"]',
    )!
    expect(cellSelBtn.style.display).toBe('flex')
    cellSelBtn.click()
    expect(editor.state.selection instanceof CellSelection).toBe(true)
    expect((editor.state.selection as CellSelection).ranges).toHaveLength(1)

    editor.destroy()
  })
})
