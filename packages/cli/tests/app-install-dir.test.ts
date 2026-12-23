import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { appBinaryForResources } from '../src/resources'

describe('appBinaryForResources', () => {
  it('finds the app in a custom Windows install directory', () => {
    expect(appBinaryForResources(join('D:\\Apps\\Mifolio', 'resources'), 'win32')).toBe(
      join('D:\\Apps\\Mifolio', 'Mifolio.exe'),
    )
  })

  it('resolves the same binary for the default Windows install directory', () => {
    const localAppData = 'C:\\Users\\test\\AppData\\Local'
    const resources = join(localAppData, 'Programs', 'Mifolio', 'resources')
    expect(appBinaryForResources(resources, 'win32')).toBe(
      join(localAppData, 'Programs', 'Mifolio', 'Mifolio.exe'),
    )
  })

  it('finds the app in a custom macOS bundle location', () => {
    expect(
      appBinaryForResources(join('/Volumes/Work/Mifolio.app/Contents/Resources'), 'darwin'),
    ).toBe(join('/Volumes/Work/Mifolio.app/Contents/MacOS/Mifolio'))
  })

  it('finds the app in a custom Linux prefix', () => {
    expect(appBinaryForResources(join('/opt/mifolio-custom/resources'), 'linux')).toBe(
      join('/opt/mifolio-custom/mifolio'),
    )
  })
})
