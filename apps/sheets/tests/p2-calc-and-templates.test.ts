import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'

import JSZip from 'jszip'
import { describe, expect, it, vi } from 'vitest'

import { readBasicWorkbook } from '@genoffice/xlsx-gateway/gateway/xlsx-gateway'
import {
  readArchiveEntryText,
  saveWorkbookViaSidecar,
} from '@genoffice/xlsx-gateway/gateway/xlsx-package-io'
import { XlsxSidecarClient } from '../src/main/xlsx-sidecar-client'
import {
  acquireOfficeLockfile,
  BUILTIN_TEMPLATES,
  buildBuiltinTemplateXlsx,
  checkOfficeLockfile,
  convertXlsxBufferToXltx,
  convertXltxBufferToXlsx,
  listWorkbookTemplates,
  officeLockfilePath,
  releaseOfficeLockfile,
} from '../src/main/builtin-templates'
import {
  applyWorkbookCalcOptions,
  calculateFullRebuild,
  DEFAULT_ITERATIVE_CALC,
  getCalculationMode,
  getIterativeCalcSettings,
  getWorkbookCalcOptionsForSave,
  setCalculationMode,
  setIterativeCalcSettings,
} from '../src/renderer/calc-options'
import { resolveGlobalShortcut, type GlobalShortcutGuards } from '../src/renderer/global-shortcuts'
import { validateIterativeCalcDraft } from '../src/renderer/IterativeCalcDialog'
import {
  formulaCellKeepsCache,
  isSingleCellArrayRef,
  setLiveDynamicArrayRecalc,
} from '../src/renderer/univer-sync'
import type { UniverRuntime } from '../src/renderer/univer-state'

const START = 'formula.mutation.set-formula-calculation-start'

interface MockCommandInfo {
  id: string
  params?: Record<string, unknown> | undefined
}

function makeCalcRuntime() {
  const listeners: ((command: MockCommandInfo) => void)[] = []
  const executed: MockCommandInfo[] = []
  const stack: MockCommandInfo[] = []
  const setMaxIteration = vi.fn()

  const commandService = {
    _commandExecutionStack: stack,
    beforeCommandExecuted: (listener: (command: MockCommandInfo) => void) => {
      listeners.push(listener)
    },
    syncExecuteCommand: (id: string, params?: Record<string, unknown>) => {
      const info: MockCommandInfo = { id, params }
      stack.push(info)
      try {
        for (const listener of listeners) listener(info)
      } catch {
        return false
      }
      executed.push(info)
      stack.splice(stack.indexOf(info), 1)
      return true
    },
  }
  const makeSheet = (id: string, name: string) => ({
    getSheet: () => ({ getRowCount: () => 50, getColumnCount: () => 10 }),
    getSheetId: () => id,
    getSheetName: () => name,
  })
  const sheets = [makeSheet('s1', 'Sheet1'), makeSheet('s2', 'Sheet2')]
  const workbook = {
    getActiveSheet: () => sheets[0],
    getSheets: () => sheets,
    getId: () => 'wb',
  }
  const runtime = {
    univer: { __getInjector: () => ({ get: () => commandService }) },
    univerAPI: {
      getActiveWorkbook: () => workbook,
      getFormula: () => ({ setMaxIteration, executeCalculation: vi.fn() }),
    },
  } as unknown as UniverRuntime
  return {
    runtime,
    executed,
    setMaxIteration,
    engineRecalc: (params: Record<string, unknown>) =>
      commandService.syncExecuteCommand(START, params),
  }
}

describe('P2-03c calc-options modes, iterative calc, and full rebuild', () => {
  it('supports auto, autoNoTable, and manual modes with persistence payload', () => {
    const { runtime, engineRecalc, executed } = makeCalcRuntime()
    expect(getCalculationMode(runtime)).toBe('auto')

    setCalculationMode(runtime, 'autoNoTable')
    expect(getCalculationMode(runtime)).toBe('autoNoTable')
    // Ordinary edits still recalculate in autoNoTable mode.
    expect(engineRecalc({ commands: [{ id: 'sheet.command.set-range-values' }] })).toBe(true)
    // Data-table-only triggers are vetoed in autoNoTable mode.
    expect(engineRecalc({ commands: [{ id: 'sheet.command.what-if-table-update' }] })).toBe(false)

    setCalculationMode(runtime, 'manual')
    expect(engineRecalc({ commands: [] })).toBe(false)
    expect(executed).toHaveLength(1)

    expect(getWorkbookCalcOptionsForSave(runtime)).toEqual({
      calcMode: 'manual',
      iterate: false,
      iterateCount: 100,
      iterateDelta: 0.001,
    })
  })

  it('syncs iterative calculation maxIterations to Univer formulaEngine', () => {
    const { runtime, setMaxIteration } = makeCalcRuntime()
    expect(getIterativeCalcSettings(runtime)).toEqual(DEFAULT_ITERATIVE_CALC)

    setIterativeCalcSettings(runtime, { enabled: true, maxIterations: 250, maxChange: 0.0001 })
    expect(setMaxIteration).toHaveBeenLastCalledWith(250)
    expect(getWorkbookCalcOptionsForSave(runtime)).toMatchObject({
      iterate: true,
      iterateCount: 250,
      iterateDelta: 0.0001,
    })

    setIterativeCalcSettings(runtime, { enabled: false })
    expect(setMaxIteration).toHaveBeenLastCalledWith(1)

    applyWorkbookCalcOptions(runtime, {
      calcMode: 'autoNoTable',
      iterate: true,
      iterateCount: 75,
      iterateDelta: 0.002,
    })
    expect(getCalculationMode(runtime)).toBe('autoNoTable')
    expect(getIterativeCalcSettings(runtime)).toEqual({
      enabled: true,
      maxIterations: 75,
      maxChange: 0.002,
    })
    expect(setMaxIteration).toHaveBeenLastCalledWith(75)
  })

  it('calculateFullRebuild marks every worksheet dirty and bypasses manual veto', () => {
    const { runtime, executed } = makeCalcRuntime()
    setCalculationMode(runtime, 'manual')
    calculateFullRebuild(runtime, true)
    expect(executed).toHaveLength(1)
    expect(executed[0]?.params).toMatchObject({
      forceCalculation: true,
      forceRebuildDependencyTree: true,
      dirtyNameMap: { wb: { s1: 'Sheet1', s2: 'Sheet2' } },
    })
  })

  it('validates IterativeCalcDialog inputs cleanly', () => {
    const copy = { errIterations: 'bad iter', errChange: 'bad change' }
    expect(validateIterativeCalcDraft(true, '100', '0.001', copy)).toEqual({
      ok: true,
      settings: { enabled: true, maxIterations: 100, maxChange: 0.001 },
    })
    expect(validateIterativeCalcDraft(true, '0', '0.001', copy)).toEqual({
      ok: false,
      error: 'bad iter',
    })
    expect(validateIterativeCalcDraft(true, '100', '0', copy)).toEqual({
      ok: false,
      error: 'bad change',
    })
    expect(validateIterativeCalcDraft(false, '0', '0', copy)).toEqual({
      ok: true,
      settings: DEFAULT_ITERATIVE_CALC,
    })
  })
})

describe('P2-03c global-shortcuts Ctrl+Alt+F9 and Ctrl+Alt+Shift+F9', () => {
  const idleGuards: GlobalShortcutGuards = {
    isMac: false,
    modalOpen: false,
    cellEditing: false,
    gridTarget: true,
    formulaBarTarget: false,
  }

  it('maps Ctrl+Alt+F9 and Ctrl+Alt+Shift+F9 alongside F9 and Shift+F9', () => {
    const key = (mods: Partial<{ ctrlKey: boolean; altKey: boolean; shiftKey: boolean }>) =>
      resolveGlobalShortcut(
        {
          code: 'F9',
          metaKey: false,
          ctrlKey: Boolean(mods.ctrlKey),
          altKey: Boolean(mods.altKey),
          shiftKey: Boolean(mods.shiftKey),
          defaultPrevented: false,
        },
        idleGuards,
      )

    expect(key({})).toEqual({ kind: 'command', command: 'calculate-now' })
    expect(key({ shiftKey: true })).toEqual({ kind: 'command', command: 'calculate-sheet' })
    expect(key({ ctrlKey: true, altKey: true })).toEqual({
      kind: 'command',
      command: 'calculate-full-rebuild',
    })
    expect(key({ ctrlKey: true, altKey: true, shiftKey: true })).toEqual({
      kind: 'command',
      command: 'calculate-full-rebuild-dependencies',
    })
  })
})

describe('P2-03c smart live recalculation for single-cell dynamic arrays', () => {
  it('enables live recalc when spill targets are unblocked and freezes when blocked', () => {
    expect(isSingleCellArrayRef('C1')).toBe(true)
    expect(isSingleCellArrayRef('C1:C1')).toBe(true)
    expect(isSingleCellArrayRef('C1:C5')).toBe(false)

    const dynamicCell = {
      row: 0,
      column: 2,
      formula: '=UNIQUE(A1:A5)',
      arrayRef: 'C1',
      value: 'Alpha',
    }
    // Unblocked spill neighbors -> live recalc (does NOT keep cache).
    expect(
      formulaCellKeepsCache(dynamicCell, {
        enableLiveDynamicArrays: true,
        isCellOccupied: () => false,
      }),
    ).toBe(false)

    // Occupied neighbor below anchor -> keeps cache to avoid false #SPILL!.
    expect(
      formulaCellKeepsCache(dynamicCell, {
        enableLiveDynamicArrays: true,
        isCellOccupied: (row, col) => row === 1 && col === 2,
      }),
    ).toBe(true)

    // Multi-cell CSE array formula stays frozen on its usable cache.
    expect(
      formulaCellKeepsCache(
        { row: 0, column: 2, formula: '=UNIQUE(A1:A5)', arrayRef: 'C1:C5', value: 'Alpha' },
        { enableLiveDynamicArrays: true, isCellOccupied: () => false },
      ),
    ).toBe(true)

    // Global opt-out toggle works cleanly.
    setLiveDynamicArrayRecalc(false)
    try {
      expect(formulaCellKeepsCache(dynamicCell)).toBe(true)
    } finally {
      setLiveDynamicArrayRecalc(true)
    }
  })
})

describe('P2-02 built-in templates, .xltx conversion, and MS Office ~$ lockfile', () => {
  it('builds all 5 starter templates as valid readable .xlsx workbooks', async () => {
    expect(BUILTIN_TEMPLATES).toHaveLength(5)
    for (const template of BUILTIN_TEMPLATES) {
      const buffer = await buildBuiltinTemplateXlsx(template.id)
      const imported = await readBasicWorkbook(buffer)
      expect(imported.snapshot.sheets.length).toBeGreaterThanOrEqual(1)
    }
    const budget = await readBasicWorkbook(await buildBuiltinTemplateXlsx('monthly-budget'))
    expect(budget.snapshot.sheets[0]?.cells.C11?.formula).toBe('=SUM(C5:C9)')
  })

  it('round-trips .xlsx <-> .xltx template content types and lists user templates', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'sheets-tpl-'))
    try {
      const xlsx = await buildBuiltinTemplateXlsx('invoice')
      const xltx = await convertXlsxBufferToXltx(xlsx)
      const xltxZip = await JSZip.loadAsync(xltx)
      const xltxTypes = await xltxZip.file('[Content_Types].xml')!.async('string')
      expect(xltxTypes).toContain('spreadsheetml.template.main+xml')

      const backToXlsx = await convertXltxBufferToXlsx(xltx)
      const xlsxZip = await JSZip.loadAsync(backToXlsx)
      const xlsxTypes = await xlsxZip.file('[Content_Types].xml')!.async('string')
      expect(xlsxTypes).toContain('spreadsheetml.sheet.main+xml')

      writeFileSync(join(dir, 'Quarterly.xltx'), xltx)
      writeFileSync(join(dir, '~$Ignored.xltx'), xltx)
      const list = await listWorkbookTemplates(dir)
      expect(list.map((t) => t.id)).toContain('invoice')
      expect(list.map((t) => t.id)).toContain('user:Quarterly.xltx')
      expect(list.some((t) => t.id.includes('~$Ignored'))).toBe(false)
    } finally {
      rmSync(dir, { recursive: true, force: true })
    }
  })

  it('acquires, detects external owner, and releases MS Office ~$ lockfiles cleanly', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'sheets-lock-'))
    try {
      const workbookPath = join(dir, 'Budget.xlsx')
      writeFileSync(workbookPath, await buildBuiltinTemplateXlsx('blank'))
      const expectedLock = officeLockfilePath(workbookPath)
      expect(expectedLock).toBe(join(dir, '~$Budget.xlsx'))

      const first = await acquireOfficeLockfile(workbookPath, 'Alice')
      expect(first.externallyLocked).toBe(false)
      expect(first.lockPath).toBe(expectedLock)

      const status = await checkOfficeLockfile(workbookPath)
      expect(status).toEqual({ locked: true, lockPath: expectedLock, owner: 'Alice' })

      // Second opener detects external lock without clobbering the file.
      const second = await acquireOfficeLockfile(workbookPath, 'Bob')
      expect(second.externallyLocked).toBe(true)
      expect(second.externalOwner).toBe('Alice')
      expect(second.lockPath).toBeNull()
      expect(readFileSync(expectedLock!).length).toBeGreaterThan(0)

      await releaseOfficeLockfile(first.lockPath)
      const afterRelease = await checkOfficeLockfile(workbookPath)
      expect(afterRelease.locked).toBe(false)
    } finally {
      rmSync(dir, { recursive: true, force: true })
    }
  })
})

describe('P2-03a end-to-end Rust sidecar stream_patches round-trip', () => {
  const binaryName = process.platform === 'win32' ? 'xlsx-sidecar.exe' : 'xlsx-sidecar'
  const binaryPath = resolve(__dirname, '../native/xlsx-engine/target/release', binaryName)

  it.skipIf(!existsSync(binaryPath))(
    'streams cell edits through XlsxSidecarClient save_archive stream_patches with CRC verification',
    async () => {
      const dir = mkdtempSync(join(tmpdir(), 'sheets-sidecar-stream-'))
      const client = new XlsxSidecarClient(binaryPath)
      try {
        const sourcePath = join(dir, 'budget.xlsx')
        const targetPath = join(dir, 'budget-patched.xlsx')
        writeFileSync(sourcePath, await buildBuiltinTemplateXlsx('monthly-budget'))

        // Monthly Budget sheet1.xml is ~2.5KB (while metadata parts are <1KB);
        // set threshold to 1500 bytes so sheet1 routes via Rust stream_patches.
        const saved = await saveWorkbookViaSidecar({
          client,
          sourcePath,
          targetPath,
          maxPatchEntryBytes: 1500,
          edits: [
            {
              sheetName: 'Monthly Budget',
              row: 3,
              column: 2,
              writeValue: true,
              cell: { value: 8000 },
            },
            {
              sheetName: 'Monthly Budget',
              row: 14,
              column: 0,
              writeValue: true,
              cell: { value: 'Bonus Note' },
            },
          ],
          calcOptions: {
            calcMode: 'manual',
            iterate: true,
            iterateCount: 150,
            iterateDelta: 0.0005,
          },
        })
        expect(saved.touchedEntries).toContain('xl/worksheets/sheet1.xml')
        expect(saved.touchedEntries).toContain('xl/workbook.xml')

        // Stream-patched entries use ZIP64 (large_file(true) in archive.rs);
        // read back through the Rust sidecar extractor to verify patched XML.
        const patchedSheetXml = await readArchiveEntryText(
          client,
          targetPath,
          'xl/worksheets/sheet1.xml',
        )
        expect(patchedSheetXml).toContain('<c r="C4"><v>8000</v></c>')
        expect(patchedSheetXml).toContain('Bonus Note')
        expect(patchedSheetXml).toContain('<c r="C5" s="3"><v>2100</v></c>')
        const patchedWbXml = await readArchiveEntryText(client, targetPath, 'xl/workbook.xml')
        expect(patchedWbXml).toContain('calcMode="manual"')
        expect(patchedWbXml).toContain('iterate="1"')
        expect(patchedWbXml).toContain('iterateCount="150"')
        expect(patchedWbXml).toContain('iterateDelta="0.0005"')
      } finally {
        client.stop()
        rmSync(dir, { recursive: true, force: true })
      }
    },
  )
})
