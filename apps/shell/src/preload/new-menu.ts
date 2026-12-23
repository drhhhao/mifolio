import { contextBridge, ipcRenderer } from 'electron'
import type { IpcRendererEvent } from 'electron'
import type { NewMenuState, NewMenuWindowApi } from '../shared/new-menu-api'
import { NEW_MENU_CHANNELS } from '../shared/new-menu-api'

const api: NewMenuWindowApi = {
  async getState() {
    const result: unknown = await ipcRenderer.invoke(NEW_MENU_CHANNELS.getState)
    return (result ?? null) as NewMenuState | null
  },
  select(id) {
    void ipcRenderer.invoke(NEW_MENU_CHANNELS.select, id)
  },
  dismiss() {
    void ipcRenderer.invoke(NEW_MENU_CHANNELS.dismiss)
  },
  onState(handler) {
    const listener = (_event: IpcRendererEvent, state: NewMenuState) => handler(state)
    ipcRenderer.on(NEW_MENU_CHANNELS.changed, listener)
    return () => ipcRenderer.removeListener(NEW_MENU_CHANNELS.changed, listener)
  },
}

contextBridge.exposeInMainWorld('aiOfficeNewMenu', api)
