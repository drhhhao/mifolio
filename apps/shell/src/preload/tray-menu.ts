import { contextBridge, ipcRenderer } from 'electron'
import type { IpcRendererEvent } from 'electron'
import type { TrayMenuAction, TrayMenuState, TrayMenuWindowApi } from '../shared/tray-menu-api'
import { TRAY_MENU_CHANNELS } from '../shared/tray-menu-api'

const api: TrayMenuWindowApi = {
  async getState() {
    const result: unknown = await ipcRenderer.invoke(TRAY_MENU_CHANNELS.getState)
    return (result ?? null) as TrayMenuState | null
  },
  async runAction(action: TrayMenuAction) {
    await ipcRenderer.invoke(TRAY_MENU_CHANNELS.action, action)
  },
  dismiss() {
    void ipcRenderer.invoke(TRAY_MENU_CHANNELS.dismiss)
  },
  onState(handler) {
    const listener = (_event: IpcRendererEvent, state: TrayMenuState) => handler(state)
    ipcRenderer.on(TRAY_MENU_CHANNELS.changed, listener)
    return () => ipcRenderer.removeListener(TRAY_MENU_CHANNELS.changed, listener)
  },
}

contextBridge.exposeInMainWorld('aiOfficeTrayMenu', api)
