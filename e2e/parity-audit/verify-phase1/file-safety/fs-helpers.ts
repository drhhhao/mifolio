import type { ElectronApplication, Page } from '@playwright/test'
import { execFileSync, spawn } from 'node:child_process'
import { readdir, readFile } from 'node:fs/promises'
import { join } from 'node:path'

export const TEMP_ROOT =
  'C:\\Users\\Administrator\\AppData\\Local\\Temp\\parity\\verify-phase1\\file-safety'
const HOLD_PS1 = join(TEMP_ROOT, 'office-hold.ps1')
const OPS_PS1 = join(TEMP_ROOT, 'office-ops.ps1')

export interface RecordedDialog {
  kind: 'messageBox' | 'saveDialog' | 'openDialog' | 'errorBox' | 'messageBoxSync'
  type?: string
  title?: string
  message?: string
  detail?: string
  buttons?: string[]
  defaultId?: number
  cancelId?: number
  defaultPath?: string
  returned?: unknown
  ts: number
}

export function runOfficeOp(
  op:
    | 'create-docx'
    | 'read-docx'
    | 'modify-docx'
    | 'create-xlsx'
    | 'read-xlsx'
    | 'modify-xlsx'
    | 'create-pptx'
    | 'read-pptx'
    | 'modify-pptx',
  filePath: string,
  text = '',
  cell = 'A1',
): string {
  const args = [
    '-NoProfile',
    '-ExecutionPolicy',
    'Bypass',
    '-File',
    OPS_PS1,
    '-Op',
    op,
    '-FilePath',
    filePath,
  ]
  if (text !== '') args.push('-Text', text)
  if (cell !== 'A1') args.push('-Cell', cell)
  return execFileSync('powershell.exe', args, {
    encoding: 'utf8',
    timeout: 60_000,
    windowsHide: true,
  })
}

export interface FileHolder {
  release(): Promise<void>
}

export async function startHolder(
  appKind: 'word' | 'excel' | 'powerpoint' | 'exclusive',
  filePath: string,
): Promise<FileHolder> {
  const child = spawn(
    'powershell.exe',
    [
      '-NoProfile',
      '-ExecutionPolicy',
      'Bypass',
      '-File',
      HOLD_PS1,
      '-App',
      appKind,
      '-FilePath',
      filePath,
    ],
    {
      stdio: ['pipe', 'pipe', 'pipe'],
      windowsHide: true,
    },
  )

  let stderr = ''
  child.stderr.on('data', (chunk) => {
    stderr += chunk.toString()
  })

  await new Promise<void>((resolve, reject) => {
    let stdout = ''
    const timer = setTimeout(() => {
      reject(new Error(`Holder (${appKind}) timed out waiting for READY. stderr=${stderr}`))
    }, 45_000)

    child.stdout.on('data', (chunk) => {
      stdout += chunk.toString()
      if (stdout.includes('READY')) {
        clearTimeout(timer)
        resolve()
      }
    })
    child.once('exit', (code) => {
      if (!stdout.includes('READY')) {
        clearTimeout(timer)
        reject(new Error(`Holder (${appKind}) exited early (${code}). stderr=${stderr}`))
      }
    })
  })

  let released = false
  return {
    async release() {
      if (released) return
      released = true
      await new Promise<void>((resolve) => {
        if (child.exitCode !== null || child.signalCode !== null) {
          resolve()
          return
        }
        const killTimer = setTimeout(() => {
          try {
            child.kill('SIGKILL')
          } catch {}
          resolve()
        }, 15_000)
        child.once('exit', () => {
          clearTimeout(killTimer)
          resolve()
        })
        try {
          child.stdin.write('RELEASE\n')
          child.stdin.end()
        } catch {
          try {
            child.kill()
          } catch {}
        }
      })
    },
  }
}

export function setReadOnlyAttr(filePath: string, readOnly: boolean): void {
  execFileSync('attrib', [readOnly ? '+R' : '-R', filePath], { windowsHide: true })
}

export async function listTmpFiles(dir: string): Promise<string[]> {
  const entries = await readdir(dir)
  return entries.filter((f) => /\.tmp$/i.test(f) || /\.unsaved\.tmp$/i.test(f))
}

export async function installDialogSpy(app: ElectronApplication): Promise<void> {
  await app.evaluate(({ dialog }) => {
    const g = globalThis as unknown as {
      __e2eDialogLog?: unknown[]
      __e2eMsgBoxQueue?: number[]
      __e2eSaveQueue?: Array<string | null>
      __e2eOpenQueue?: Array<string | null>
      __e2eDialogSpyInstalled?: boolean
    }
    g.__e2eDialogLog = []
    g.__e2eMsgBoxQueue = []
    g.__e2eSaveQueue = []
    g.__e2eOpenQueue = []
    if (g.__e2eDialogSpyInstalled) return
    g.__e2eDialogSpyInstalled = true

    dialog.showMessageBox = (async (...args: unknown[]) => {
      const opts = (args.length >= 2 ? args[1] : args[0]) as Record<string, unknown> | undefined
      const queued = g.__e2eMsgBoxQueue?.shift()
      const response =
        typeof queued === 'number'
          ? queued
          : typeof opts?.cancelId === 'number'
            ? opts.cancelId
            : 0
      g.__e2eDialogLog!.push({
        kind: 'messageBox',
        type: opts?.type,
        title: opts?.title,
        message: opts?.message,
        detail: opts?.detail,
        buttons: opts?.buttons,
        defaultId: opts?.defaultId,
        cancelId: opts?.cancelId,
        returned: { response },
        ts: Date.now(),
      })
      return { response, checkboxChecked: false }
    }) as typeof dialog.showMessageBox

    dialog.showMessageBoxSync = ((...args: unknown[]) => {
      const opts = (args.length >= 2 ? args[1] : args[0]) as Record<string, unknown> | undefined
      const queued = g.__e2eMsgBoxQueue?.shift()
      const response =
        typeof queued === 'number'
          ? queued
          : typeof opts?.cancelId === 'number'
            ? opts.cancelId
            : 0
      g.__e2eDialogLog!.push({
        kind: 'messageBoxSync',
        type: opts?.type,
        title: opts?.title,
        message: opts?.message,
        detail: opts?.detail,
        buttons: opts?.buttons,
        defaultId: opts?.defaultId,
        cancelId: opts?.cancelId,
        returned: { response },
        ts: Date.now(),
      })
      return response
    }) as typeof dialog.showMessageBoxSync

    dialog.showSaveDialog = (async (...args: unknown[]) => {
      const opts = (args.length >= 2 ? args[1] : args[0]) as Record<string, unknown> | undefined
      const next = g.__e2eSaveQueue?.length ? g.__e2eSaveQueue.shift() : null
      const result = next ? { canceled: false, filePath: next } : { canceled: true, filePath: '' }
      g.__e2eDialogLog!.push({
        kind: 'saveDialog',
        title: opts?.title,
        message: opts?.message,
        defaultPath: opts?.defaultPath,
        returned: result,
        ts: Date.now(),
      })
      return result
    }) as typeof dialog.showSaveDialog

    dialog.showOpenDialog = (async (...args: unknown[]) => {
      const opts = (args.length >= 2 ? args[1] : args[0]) as Record<string, unknown> | undefined
      const next = g.__e2eOpenQueue?.length ? g.__e2eOpenQueue.shift() : null
      const result = next
        ? { canceled: false, filePaths: [next] }
        : { canceled: true, filePaths: [] }
      g.__e2eDialogLog!.push({
        kind: 'openDialog',
        title: opts?.title,
        defaultPath: opts?.defaultPath,
        returned: result,
        ts: Date.now(),
      })
      return result
    }) as typeof dialog.showOpenDialog

    dialog.showErrorBox = ((title: string, content: string) => {
      g.__e2eDialogLog!.push({
        kind: 'errorBox',
        title,
        message: content,
        ts: Date.now(),
      })
    }) as typeof dialog.showErrorBox
  })
}

export async function getDialogLog(app: ElectronApplication): Promise<RecordedDialog[]> {
  return app.evaluate(() => {
    const g = globalThis as unknown as { __e2eDialogLog?: RecordedDialog[] }
    return (g.__e2eDialogLog ?? []).slice()
  })
}

export async function clearDialogLog(app: ElectronApplication): Promise<void> {
  await app.evaluate(() => {
    const g = globalThis as unknown as {
      __e2eDialogLog?: unknown[]
      __e2eMsgBoxQueue?: number[]
      __e2eSaveQueue?: Array<string | null>
      __e2eOpenQueue?: Array<string | null>
    }
    g.__e2eDialogLog = []
    g.__e2eMsgBoxQueue = []
    g.__e2eSaveQueue = []
    g.__e2eOpenQueue = []
  })
}

export async function queueMsgBoxResponses(
  app: ElectronApplication,
  responses: number[],
): Promise<void> {
  await app.evaluate((_e, list: number[]) => {
    const g = globalThis as unknown as { __e2eMsgBoxQueue?: number[] }
    g.__e2eMsgBoxQueue = (g.__e2eMsgBoxQueue ?? []).concat(list)
  }, responses)
}

export async function queueSaveDialogPaths(
  app: ElectronApplication,
  paths: Array<string | null>,
): Promise<void> {
  await app.evaluate((_e, list: Array<string | null>) => {
    const g = globalThis as unknown as { __e2eSaveQueue?: Array<string | null> }
    g.__e2eSaveQueue = (g.__e2eSaveQueue ?? []).concat(list)
  }, paths)
}

export async function queueOpenDialogPaths(
  app: ElectronApplication,
  paths: Array<string | null>,
): Promise<void> {
  await app.evaluate((_e, list: Array<string | null>) => {
    const g = globalThis as unknown as { __e2eOpenQueue?: Array<string | null> }
    g.__e2eOpenQueue = (g.__e2eOpenQueue ?? []).concat(list)
  }, paths)
}

export async function waitForDialog(
  app: ElectronApplication,
  predicate: (d: RecordedDialog) => boolean,
  timeoutMs = 15_000,
): Promise<RecordedDialog> {
  const deadline = Date.now() + timeoutMs
  while (Date.now() < deadline) {
    const log = await getDialogLog(app)
    const found = log.find(predicate)
    if (found) return found
    await new Promise((r) => setTimeout(r, 150))
  }
  const log = await getDialogLog(app)
  throw new Error(`Timed out waiting for dialog. Captured: ${JSON.stringify(log, null, 2)}`)
}

export async function getTabSummary(
  page: Page,
): Promise<Array<{ text: string; dirty: boolean }>> {
  return page.evaluate(() => {
    const items = Array.from(document.querySelectorAll('.tab-item'))
    return items.map((el) => ({
      text: (el.textContent ?? '').trim(),
      dirty:
        el.classList.contains('dirty') ||
        el.querySelector('.tab-dirty, .dirty-dot, [data-dirty="true"]') !== null,
    }))
  })
}

export async function readSheetA1(sheetsView: Page): Promise<unknown> {
  return sheetsView.evaluate(() => {
    const dbg = (
      window as unknown as Record<
        string,
        {
          univerAPI?: {
            getActiveWorkbook: () => {
              getActiveSheet: () => {
                getRange: (r: number, c: number) => { getValue: () => unknown }
              }
            } | null
          }
        }
      >
    ).__mifolioDebug
    return dbg?.univerAPI?.getActiveWorkbook()?.getActiveSheet()?.getRange(0, 0)?.getValue()
  })
}

export async function waitForSheetsGridBox(
  sheetsView: Page,
  timeoutMs = 30_000,
): Promise<{ x: number; y: number; width: number; height: number }> {
  const deadline = Date.now() + timeoutMs
  while (Date.now() < deadline) {
    const box = await sheetsView
      .evaluate(() => {
        for (const canvas of document.querySelectorAll('#univer-container canvas')) {
          const rect = canvas.getBoundingClientRect()
          if (rect.width > 300 && rect.height > 150) {
            return { x: rect.x, y: rect.y, width: rect.width, height: rect.height }
          }
        }
        for (const canvas of document.querySelectorAll('canvas')) {
          const rect = canvas.getBoundingClientRect()
          if (rect.width > 300 && rect.height > 150) {
            return { x: rect.x, y: rect.y, width: rect.width, height: rect.height }
          }
        }
        return null
      })
      .catch(() => null)
    if (box) return box
    await new Promise((r) => setTimeout(r, 200))
  }
  throw new Error('Timed out waiting for Sheets Univer grid canvas')
}

export async function clickSheetsA1(sheetsView: Page, dbl = false): Promise<void> {
  const box = await waitForSheetsGridBox(sheetsView)
  const x = box.x + 46 + 40
  const y = box.y + 24 + 12
  if (dbl) await sheetsView.mouse.dblclick(x, y)
  else await sheetsView.mouse.click(x, y)
  await sheetsView.waitForTimeout(250)
}

export async function readDirtyPaths(userDataDir: string): Promise<string[]> {
  try {
    const raw = await readFile(join(userDataDir, 'open-documents.json'), 'utf8')
    const data = JSON.parse(raw) as { dirtyPaths?: string[] }
    return data.dirtyPaths ?? []
  } catch {
    return []
  }
}
