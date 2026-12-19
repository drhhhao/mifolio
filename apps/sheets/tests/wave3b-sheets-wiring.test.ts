import { readFileSync } from 'node:fs'
import { resolve } from 'node:path'

import { beforeEach, describe, expect, it, vi } from 'vitest'
import type { PivotDefinition } from '@genoffice/xlsx-gateway/gateway/xlsx-pivot'

import {
  workbookCalcOptionsSchema,
  workbookFileSchema,
  workbookSaveRequestSchema,
  workbookTemplateInfoSchema,
} from '../src/shared/desktop-api'
import {
  applyWorkbookCalcOptions,
  calculateFullRebuild,
  getCalculationMode,
  getIterativeCalcSettings,
  getWorkbookCalcOptionsForSave,
  setCalculationMode,
  setIterativeCalcSettings,
} from '../src/renderer/calc-options'
import {
  handlePivotDrillDown,
  syncPivotRegistryForSheet,
  type PivotActionContext,
} from '../src/renderer/pivot-actions'
import { clearRegisteredPivotTables, queryGetPivotData } from '../src/renderer/pivot-engine'
import { installSheetGroupEditing } from '../src/renderer/sheet-tab-actions'
import { installTableAutoExpand } from '../src/renderer/table-design-actions'
import {
  collectDependentsMultiLevel,
  collectPrecedentsMultiLevel,
  type DependentsSource,
} from '../src/renderer/trace-arrows'
import type { LazyWorkbookState, UniverRuntime } from '../src/renderer/univer-state'

const SRC_ROOT = resolve(__dirname, '../src')

function readSrc(relPath: string): string {
  return readFileSync(resolve(SRC_ROOT, relPath), 'utf8')
}

describe('Wave 3B: IPC schemas & calcOptions validation (P2-02 & P2-03)', () => {
  const sessionId = '11111111-1111-4111-8111-111111111111'

  it('validates workbookCalcOptionsSchema bounds and modes', () => {
    expect(
      workbookCalcOptionsSchema.parse({
        calcMode: 'autoNoTable',
        iterate: true,
        iterateCount: 250,
        iterateDelta: 0.0001,
        fullCalcOnLoad: true,
      }),
    ).toEqual({
      calcMode: 'autoNoTable',
      iterate: true,
      iterateCount: 250,
      iterateDelta: 0.0001,
      fullCalcOnLoad: true,
    })

    expect(() => workbookCalcOptionsSchema.parse({ iterateCount: 0 })).toThrow()
    expect(() => workbookCalcOptionsSchema.parse({ iterateCount: 40000 })).toThrow()
    expect(() => workbookCalcOptionsSchema.parse({ iterateDelta: 0 })).toThrow()
    expect(() => workbookCalcOptionsSchema.parse({ calcMode: 'invalid' })).toThrow()
  })

  it('accepts calcOptions-only save requests in workbookSaveRequestSchema', () => {
    const parsed = workbookSaveRequestSchema.parse({
      sessionId,
      mode: 'save',
      edits: [],
      structuralOps: [],
      chartEdits: [],
      visualEdits: [],
      visualAdditions: [],
      tableAdditions: [],
      pivotAdditions: [],
      sheetOps: [],
      sheetOrder: [],
      filterStates: [],
      hyperlinkEdits: [],
      cfStates: [],
      dvStates: [],
      pageSetupStates: [],
      noteStates: [],
      formulaValues: [],
      pivotCacheRefreshPaths: [],
      pivotRefreshUpdates: [],
      sheetProtections: [],
      definedNamesState: null,
      calcOptions: {
        calcMode: 'manual',
        iterate: true,
        iterateCount: 50,
        iterateDelta: 0.005,
      },
    })
    expect(parsed.calcOptions).toEqual({
      calcMode: 'manual',
      iterate: true,
      iterateCount: 50,
      iterateDelta: 0.005,
    })
  })

  it('accepts calcOptions on workbookFileSchema and validates template info', () => {
    const file = workbookFileSchema.parse({
      sessionId,
      name: 'Budget.xlsx',
      sha256: 'a'.repeat(64),
      entryCount: 5,
      sheets: [
        {
          id: 's1',
          name: 'Sheet1',
          rowCount: 100,
          columnCount: 26,
          columnWidths: [],
          defaultRowHeight: null,
          defaultColumnWidth: null,
          freeze: null,
          hidden: false,
          tabColor: null,
          showGridLines: true,
          tables: [],
          comments: [],
          pivotRanges: [],
        },
      ],
      calcOptions: {
        calcMode: 'autoNoTable',
        iterate: true,
        iterateCount: 200,
        iterateDelta: 0.01,
      },
      styles: [],
      dxfStyles: [],
      visuals: [],
      definedNames: [],
      readOnly: false,
    })
    expect(file.calcOptions?.calcMode).toBe('autoNoTable')

    expect(
      workbookTemplateInfoSchema.parse({
        id: 'monthly-budget',
        name: 'Monthly Budget',
        description: 'Track income and expenses.',
        category: 'finance',
        isBuiltin: true,
      }),
    ).toMatchObject({ id: 'monthly-budget', isBuiltin: true })
  })
})

describe('Wave 3B: Host wiring contracts across preload, main, App, and ExcelShell', () => {
  it('wires templates IPC and calcOptions through preload/index.ts and sheets-main.ts', () => {
    const preload = readSrc('preload/index.ts')
    expect(preload).toContain("ipcRenderer.invoke('sheets:list-templates')")
    expect(preload).toContain("ipcRenderer.invoke('sheets:create-from-template'")
    expect(preload).toContain("ipcRenderer.invoke('sheets:save-as-template'")
    expect(preload).toContain('setPendingCalcOptions(')
    expect(preload).toContain('parseCalcOptions(')

    const sheetsMain = readSrc('main/sheets-main.ts')
    expect(sheetsMain).toContain('calcOptions: request.calcOptions ?? null')
    expect(sheetsMain).toContain('readWorkbookCalcOptions')
  })

  it('wires Calculation Options, Evaluate Formula, Templates, Page Layout, and Sheet Groups in ExcelShell.tsx', () => {
    const shell = readSrc('renderer/ExcelShell.tsx')
    expect(shell).toContain("value: 'calc-mode:autoNoTable'")
    expect(shell).toContain("value: 'calc-iterative-open'")
    expect(shell).toContain('<IterativeCalcDialog')
    expect(shell).toContain("onCommand('evaluate-formula-open')")
    expect(shell).toContain('<EvaluateFormulaDialog')
    expect(shell).toContain('file-menu-new-from-template')
    expect(shell).toContain('file-menu-save-as-template')
    expect(shell).toContain('<TemplateGalleryDialog')
    expect(shell).toContain('onCommitCell: onPageLayoutCommitCell')
    expect(shell).toContain('getCellEditValue: onPageLayoutGetCellEditValue')
    expect(shell).toContain('headerFooter={pageLayoutHeaderFooter}')
    expect(shell).toContain('onCommitHeaderFooter: onPageLayoutCommitHeaderFooter')
    expect(shell).toContain('onGroupChange: onSheetGroupChange')
  })

  it('wires all Wave 3A modules cleanly in App.tsx', () => {
    const app = readSrc('renderer/App.tsx')
    expect(app).toContain('applyWorkbookCalcOptions(')
    expect(app).toContain('calculateFullRebuild(')
    expect(app).toContain('getWorkbookCalcOptionsForSave(')
    expect(app).toContain('collectPrecedentsMultiLevel(')
    expect(app).toContain('collectDependentsMultiLevel(')
    expect(app).toContain('<CrossSheetTracePicker')
    expect(app).toContain('installTableAutoExpand(')
    expect(app).toContain('installSheetGroupEditing(')
    expect(app).toContain('syncPivotRegistryForSheetImpl(')
    expect(app).toContain('handlePivotDrillDownImpl(')
    expect(app).toContain('DeviceInputEventType.Dblclick')
    expect(app).toContain('onPageLayoutCommitCell={commitPageLayoutCell}')
    expect(app).toContain('onPageLayoutCommitHeaderFooter={commitPageLayoutHeaderFooter}')
    expect(app).toContain('onListTemplates={() => window.desktopApi.listTemplates()}')
    expect(app).toContain('onCreateFromTemplate={handleCreateFromTemplate}')
    expect(app).toContain('onSaveAsTemplate={handleSaveAsTemplate}')
    expect(app).toContain('visualId={chartDialogTarget.visualId}')
  })
})

describe('Wave 3B: Live runtime integration checks (P2-03 & P2-04)', () => {
  beforeEach(() => {
    clearRegisteredPivotTables()
  })

  it('hydrates calc options on open, updates modes & iterative calc, and runs full rebuild', () => {
    type Cmd = { id: string; params?: Record<string, unknown> | undefined }
    const listeners: ((command: Cmd) => void)[] = []
    const executed: Cmd[] = []
    const stack: Cmd[] = []
    const setMaxIteration = vi.fn()
    const commandService = {
      _commandExecutionStack: stack,
      beforeCommandExecuted: (fn: (command: Cmd) => void) => listeners.push(fn),
      syncExecuteCommand: (id: string, params?: Record<string, unknown>) => {
        const cmd: Cmd = { id, params }
        stack.push(cmd)
        try {
          for (const listener of listeners) listener(cmd)
        } catch {
          return false
        }
        executed.push(cmd)
        stack.splice(stack.indexOf(cmd), 1)
        return true
      },
    }
    const sheet = {
      getSheet: () => ({ getRowCount: () => 20, getColumnCount: () => 10 }),
      getSheetId: () => 's1',
      getSheetName: () => 'Sheet1',
    }
    const runtime = {
      univer: { __getInjector: () => ({ get: () => commandService }) },
      univerAPI: {
        getActiveWorkbook: () => ({
          getId: () => 'wb1',
          getActiveSheet: () => sheet,
          getSheets: () => [sheet],
        }),
        getFormula: () => ({ setMaxIteration, executeCalculation: vi.fn() }),
      },
    } as unknown as UniverRuntime

    applyWorkbookCalcOptions(runtime, {
      calcMode: 'autoNoTable',
      iterate: true,
      iterateCount: 120,
      iterateDelta: 0.005,
    })
    expect(getCalculationMode(runtime)).toBe('autoNoTable')
    expect(getIterativeCalcSettings(runtime)).toEqual({
      enabled: true,
      maxIterations: 120,
      maxChange: 0.005,
    })
    expect(setMaxIteration).toHaveBeenLastCalledWith(120)

    setCalculationMode(runtime, 'manual')
    setIterativeCalcSettings(runtime, { maxIterations: 80 })
    expect(getWorkbookCalcOptionsForSave(runtime)).toEqual({
      calcMode: 'manual',
      iterate: true,
      iterateCount: 80,
      iterateDelta: 0.005,
    })

    calculateFullRebuild(runtime, true)
    expect(executed).toHaveLength(1)
    expect(executed[0]?.params).toMatchObject({
      forceCalculation: true,
      forceRebuildDependencyTree: true,
    })
  })

  it('syncs PivotTable registry for GETPIVOTDATA and drills down on double-click into a detail sheet', () => {
    const sourceGrid = [
      ['Region', 'Sales'],
      ['North', 100],
      ['North', 150],
      ['South', 200],
    ]
    const definition: PivotDefinition = {
      sourceSheet: 'Data',
      sourceRef: 'A1:B4',
      outputRef: 'D1:E4',
      firstDataRow: 1,
      firstDataCol: 1,
      fields: [
        { name: 'Region', sharedItems: ['North', 'South'] },
        { name: 'Sales', sharedItems: [] },
      ],
      fieldItems: [
        [
          { x: 0, hidden: false },
          { x: 1, hidden: false },
        ],
        [],
      ],
      rowFields: [0],
      colFields: [],
      pageFields: [],
      dataFields: [{ name: 'Sum of Sales', field: 1, subtotal: 'sum' }],
      rowLines: [
        { t: 'data', depth: 1, members: [0], dataField: 0 },
        { t: 'data', depth: 1, members: [1], dataField: 0 },
        { t: 'grand', depth: 0, members: [], dataField: 0 },
      ],
      colLines: [{ t: 'grand', depth: 0, members: [], dataField: 0 }],
      filters: [],
      unsupported: [],
    }

    const insertedSheets: { name: string; values: unknown[][] | null; activated: boolean }[] = []
    const makeSourceRange = () => ({
      getValues: () => sourceGrid,
      getRawValues: () => sourceGrid,
      getNumberFormats: () => sourceGrid.map((row) => row.map(() => 'General')),
    })
    const dataSheet = {
      getSheetId: () => 's-data',
      getSheetName: () => 'Data',
      getRange: () => makeSourceRange(),
    }
    const pivotSheet = {
      getSheetId: () => 's-pivot',
      getSheetName: () => 'Summary',
    }
    const workbook = {
      getActiveSheet: () => pivotSheet,
      getSheets: () => [dataSheet, pivotSheet],
      insertSheet: (name: string) => {
        const record = { name, values: null as unknown[][] | null, activated: false }
        insertedSheets.push(record)
        return {
          getRange: () => ({
            setValues: (vals: unknown[][]) => {
              record.values = vals
            },
            setFontWeight: vi.fn(),
          }),
          activate: () => {
            record.activated = true
          },
        }
      },
    }
    const lazyState = {
      file: {
        date1904: false,
        sheets: [
          { id: 's-data', name: 'Data', pivotTables: [], pivotRanges: [] },
          {
            id: 's-pivot',
            name: 'Summary',
            pivotTables: [
              {
                path: 'xl/pivotTables/pivotTable1.xml',
                cachePath: 'xl/pivotCache/pivotCacheDefinition1.xml',
                outputRef: 'D1:E4',
              },
            ],
            pivotRanges: [{ startRow: 0, endRow: 3, startColumn: 3, endColumn: 4 }],
          },
        ],
      },
      pivotDefinitions: new Map([['xl/pivotTables/pivotTable1.xml', definition]]),
    } as unknown as LazyWorkbookState

    const ctx = {
      univerRef: {
        current: { univerAPI: { getActiveWorkbook: () => workbook } } as unknown as UniverRuntime,
      },
      lazyWorkbookRef: { current: lazyState },
      pivotEditContextRef: { current: null },
      slicers: [],
      slicerPicker: null,
      setSlicers: vi.fn(),
      setSlicerPicker: vi.fn(),
      timelines: [],
      timelinePicker: null,
      setTimelines: vi.fn(),
      setTimelinePicker: vi.fn(),
      markSlicersChanged: vi.fn(),
      recordSlicerRemoval: vi.fn(),
      setMessage: vi.fn(),
      setPendingEdits: vi.fn(),
    } as unknown as PivotActionContext

    expect(syncPivotRegistryForSheet(ctx, 's-pivot')).toBe(1)
    expect(
      queryGetPivotData('Sum of Sales', { sheetName: 'Summary', row: 1, column: 4 }, [
        { field: 'Region', item: 'North' },
      ]),
    ).toEqual({ ok: true, value: 250 })

    // Double-clicking row 1, col 4 (E2 = North's sales value cell) creates a detail sheet.
    const drilled = handlePivotDrillDown(ctx, 1, 4)
    expect(drilled).not.toBeNull()
    expect(drilled?.matchCount).toBe(2)
    expect(insertedSheets).toHaveLength(1)
    expect(insertedSheets[0]?.activated).toBe(true)
    expect(insertedSheets[0]?.values).toEqual([
      ['Region', 'Sales'],
      ['North', 100],
      ['North', 150],
    ])
  })

  it('wires installTableAutoExpand, installSheetGroupEditing, and multi-level cross-sheet tracing', () => {
    // 1. Table auto-expand listener
    const tableListeners: ((cmd: { id?: string; params?: unknown }) => void)[] = []
    const resized: unknown[] = []
    const mockApi = {
      onCommandExecuted: (fn: (cmd: { id?: string; params?: unknown }) => void) => {
        tableListeners.push(fn)
        return { dispose: vi.fn() }
      },
      getActiveWorkbook: () => ({
        getSheetBySheetId: () => ({ getSheetId: () => 's1' }),
        getActiveSheet: () => ({ getSheetId: () => 's1' }),
      }),
    } as unknown as UniverRuntime['univerAPI']
    const tableDispose = installTableAutoExpand(
      mockApi,
      () => [
        {
          id: 't1',
          name: 'Table1',
          area: { startRow: 0, endRow: 2, startColumn: 0, endColumn: 1 },
          headerRow: true,
          totalsRow: false,
        },
      ],
      (table, nextArea, dir) => {
        resized.push({ id: table.id, nextArea, dir })
      },
    )
    tableListeners.forEach((fn) =>
      fn({
        id: 'sheet.mutation.set-range-values',
        params: { subUnitId: 's1', cellValue: { 3: { 0: { v: 'New Row' } } } },
      }),
    )
    expect(resized).toEqual([
      { id: 't1', nextArea: { startRow: 0, endRow: 3, startColumn: 0, endColumn: 1 }, dir: 'row' },
    ])
    tableDispose.dispose()

    // 2. Sheet group editing listener
    const mirrored: { id: string; params: Record<string, unknown> }[] = []
    const groupListeners: ((cmd: { id?: string; params?: unknown }) => void)[] = []
    let groupIds: readonly string[] = ['s1', 's2']
    const groupApi = {
      onCommandExecuted: (fn: (cmd: { id?: string; params?: unknown }) => void) => {
        groupListeners.push(fn)
        return { dispose: vi.fn() }
      },
      getActiveWorkbook: () => ({
        getSheetBySheetId: (id: string) => (id === 's1' || id === 's2' ? { id } : null),
      }),
      syncExecuteCommand: (id: string, params: Record<string, unknown>) => {
        mirrored.push({ id, params })
      },
    } as unknown as UniverRuntime['univerAPI']
    const groupDispose = installSheetGroupEditing(groupApi, () => groupIds)
    groupListeners.forEach((fn) =>
      fn({
        id: 'sheet.mutation.set-range-values',
        params: { unitId: 'wb', subUnitId: 's1', cellValue: { 0: { 0: { v: 42 } } } },
      }),
    )
    expect(mirrored).toHaveLength(1)
    expect(mirrored[0]?.params.subUnitId).toBe('s2')
    groupIds = []
    groupListeners.forEach((fn) =>
      fn({
        id: 'sheet.mutation.set-range-values',
        params: { unitId: 'wb', subUnitId: 's1', cellValue: { 0: { 1: { v: 99 } } } },
      }),
    )
    expect(mirrored).toHaveLength(1)
    groupDispose.dispose()

    // 3. Multi-level trace depth increment + cross-sheet refs
    const source: DependentsSource = {
      sheets: {
        s1: {
          name: 'Sheet1',
          cellData: {
            0: {
              0: { f: '=Sheet2!A1+1' },
              1: { f: '=A1*2' },
              2: { f: '=B1+5' },
            },
          },
        },
        s2: {
          name: 'Sheet2',
          cellData: { 0: { 0: { f: '=10' }, 1: { f: '=Sheet1!C1*3' } } },
        },
      },
    }
    const bounds = { lastRow: 10, lastColumn: 10, maxRows: 100, maxColumns: 26 }
    const d1 = collectPrecedentsMultiLevel(source, 'Sheet1', { row: 0, column: 2 }, bounds, 1)
    const d3 = collectPrecedentsMultiLevel(source, 'Sheet1', { row: 0, column: 2 }, bounds, 3)
    expect(d1.arrows).toHaveLength(1)
    expect(d3.arrows).toHaveLength(2)
    expect(d3.crossSheetRefs.map((r) => r.displayRef)).toContain('Sheet2!A1')

    const dep = collectDependentsMultiLevel(source, 'Sheet1', { row: 0, column: 1 }, 2)
    expect(dep.arrows).toHaveLength(1)
    expect(dep.crossSheetRefs.map((r) => r.displayRef)).toContain('Sheet2!B1')
  })
})
