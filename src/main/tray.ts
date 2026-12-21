import { Menu, Tray, nativeImage, type BrowserWindow } from 'electron'
import { join } from 'node:path'

let tray: Tray | null = null

export function createTray(
  iconPath: string,
  getWindow: () => BrowserWindow | null,
  actions: { syncNow: () => void; quit: () => void }
): Tray {
  const image = nativeImage.createFromPath(iconPath)
  tray = new Tray(image.isEmpty() ? nativeImage.createEmpty() : image.resize({ width: 16, height: 16 }))
  tray.setToolTip('ExcelSync Pro')
  const menu = Menu.buildFromTemplate([
    {
      label: 'Открыть',
      click: () => {
        const win = getWindow()
        win?.show()
        win?.focus()
      }
    },
    { label: 'Синхронизировать сейчас', click: () => actions.syncNow() },
    { type: 'separator' },
    { label: 'Выход', click: () => actions.quit() }
  ])
  tray.setContextMenu(menu)
  tray.on('double-click', () => {
    const win = getWindow()
    win?.show()
    win?.focus()
  })
  return tray
}

export function trayIconCandidates(appPath: string, resourcesPath: string): string[] {
  return [
    join(resourcesPath, 'tray.png'),
    join(appPath, 'build', 'tray.png'),
    join(appPath, 'assets', 'tray.png'),
    join(__dirname, '../../build/tray.png')
  ]
}
