import { app, BrowserWindow, nativeTheme } from 'electron'
import { existsSync } from 'node:fs'
import { join } from 'node:path'
import { registerIpc, refreshWatch, runSync } from './ipc'
import { createTray, trayIconCandidates } from './tray'
import { setupUpdater } from './updater'
import { startInternetSync, stopInternetSync } from './internet'
import { stopWatch } from './watcher'

nativeTheme.themeSource = 'dark'

let mainWindow: BrowserWindow | null = null
let quitting = false

function resolveAsset(file: string): string {
  const candidates = [
    join(process.resourcesPath, file),
    join(app.getAppPath(), 'build', file),
    join(app.getAppPath(), 'assets', file),
    join(__dirname, '../../build', file)
  ]
  return candidates.find((p) => existsSync(p)) ?? candidates[0]
}

function createWindow(): void {
  mainWindow = new BrowserWindow({
    width: 1320,
    height: 860,
    minWidth: 1080,
    minHeight: 700,
    frame: false,
    backgroundColor: '#07090F',
    show: false,
    title: 'ExcelSync Pro',
    icon: resolveAsset('icon.png'),
    webPreferences: {
      preload: join(__dirname, '../preload/index.mjs'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: false
    }
  })

  mainWindow.on('ready-to-show', () => mainWindow?.show())
  mainWindow.on('close', (event) => {
    if (!quitting) {
      event.preventDefault()
      mainWindow?.hide()
    }
  })
  mainWindow.on('maximize', () => mainWindow?.webContents.send('window:maximized', true))
  mainWindow.on('unmaximize', () => mainWindow?.webContents.send('window:maximized', false))

  if (process.env.ELECTRON_RENDERER_URL) {
    void mainWindow.loadURL(process.env.ELECTRON_RENDERER_URL)
  } else {
    void mainWindow.loadFile(join(__dirname, '../renderer/index.html'))
  }
}

app.setName('ExcelSync Pro')
app.setAppUserModelId('tech.arach.excelsyncpro')

const gotLock = app.requestSingleInstanceLock()
if (!gotLock) {
  app.quit()
} else {
  app.on('second-instance', () => {
    mainWindow?.show()
    mainWindow?.focus()
  })

  app.whenReady().then(async () => {
    registerIpc(() => mainWindow)
    setupUpdater(() => mainWindow)
    createWindow()
    const trayIcon =
      trayIconCandidates(app.getAppPath(), process.resourcesPath).find((p) => existsSync(p)) ?? resolveAsset('tray.png')
    createTray(trayIcon, () => mainWindow, {
      syncNow: () => {
        void runSync(() => mainWindow, { trigger: 'manual' })
      },
      quit: () => {
        quitting = true
        app.quit()
      }
    })
    await refreshWatch(() => mainWindow)
    await startInternetSync(mainWindow)
  })
}

app.on('before-quit', () => {
  quitting = true
  void stopWatch()
  void stopInternetSync()
})

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') {
    // Keep running in tray on Windows.
  }
})
