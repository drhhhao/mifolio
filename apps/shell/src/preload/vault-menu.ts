import { contextBridge, ipcRenderer, webFrame } from 'electron'
import type { IpcRendererEvent } from 'electron'
import type { VaultMenuState, VaultMenuWindowApi } from '../shared/vault-menu-api'
import { VAULT_MENU_CHANNELS } from '../shared/vault-menu-api'

const api: VaultMenuWindowApi = {
  async getState() {
    const result: unknown = await ipcRenderer.invoke(VAULT_MENU_CHANNELS.getState)
    return (result ?? null) as VaultMenuState | null
  },
  selectRoot(rootPath) {
    void ipcRenderer.invoke(VAULT_MENU_CHANNELS.selectRoot, rootPath)
  },
  addRoot() {
    void ipcRenderer.invoke(VAULT_MENU_CHANNELS.addRoot)
  },
  openContextMenu(request) {
    // native menus are placed in window DIPs; this page is zoomed
    const zoom = webFrame.getZoomFactor()
    void ipcRenderer.invoke(VAULT_MENU_CHANNELS.contextMenu, {
      ...request,
      x: Math.round(request.x * zoom),
      y: Math.round(request.y * zoom),
    })
  },
  dismiss() {
    void ipcRenderer.invoke(VAULT_MENU_CHANNELS.dismiss)
  },
  onState(handler) {
    const listener = (_event: IpcRendererEvent, state: VaultMenuState) => handler(state)
    ipcRenderer.on(VAULT_MENU_CHANNELS.changed, listener)
    return () => ipcRenderer.removeListener(VAULT_MENU_CHANNELS.changed, listener)
  },
  onContextClosed(handler) {
    const listener = () => handler()
    ipcRenderer.on(VAULT_MENU_CHANNELS.contextClosed, listener)
    return () => ipcRenderer.removeListener(VAULT_MENU_CHANNELS.contextClosed, listener)
  },
}

contextBridge.exposeInMainWorld('aiOfficeVaultMenu', api)
