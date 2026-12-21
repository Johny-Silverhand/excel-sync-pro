import { randomUUID } from 'node:crypto'
import { copyFile, mkdir, readFile, readdir, unlink } from 'node:fs/promises'
import { basename, extname, join } from 'node:path'
import { BrowserWindow, dialog, ipcMain, shell } from 'electron'
import { createDemoWorkspace } from '../shared/excel/demo'
import { applySync, dryRunSync } from '../shared/excel/engine'
import { inspectWorkbook, previewSheet } from '../shared/excel/inspect'
import { loadCentralSheet, saveCentralSheet } from '../shared/excel/central-edit'
import type { CentralSaveRequest } from '../shared/types'
import { restoreBackup } from '../shared/excel/backup'
import { excelDialogFilters, isReadableWorkbook } from '../shared/excel/formats'
import { randomPassphrase, randomRoomId } from '../shared/crypto'
import type { AppSettings, AppState, SyncRequest, SyncRule, TargetWorkbook } from '../shared/types'
import { applyDemoProject, createProject, deleteProject, renameProject, switchProject } from '../shared/projects'
import { backupsDir, demoDir, wallpapersDir } from './paths'
import { normalizeAppearance } from '../shared/appearance'
import { loadState, updateState } from './store'
import { startWatch, stopWatch } from './watcher'
import {
  broadcastLocalWrites,
  getInternetStatus,
  startInternetSync,
  testInternetConnection
} from './internet'
import { checkForUpdates, downloadUpdate, getUpdateStatus, installUpdate } from './updater'

export function registerIpc(getWindow: () => BrowserWindow | null): void {
  ipcMain.handle('state:get', async () => loadState())

  ipcMain.handle('dialog:openWorkbook', async (_e, kind: 'read' | 'write' = 'read') => {
    const win = getWindow()
    const options = {
      title: 'Выберите книгу Excel',
      properties: ['openFile'] as Array<'openFile'>,
      filters: excelDialogFilters(kind)
    }
    const result = win ? await dialog.showOpenDialog(win, options) : await dialog.showOpenDialog(options)
    return result.canceled ? null : result.filePaths[0] ?? null
  })

  ipcMain.handle('workbook:inspect', async (_e, filePath: string) => inspectWorkbook(filePath))
  ipcMain.handle('workbook:preview', async (_e, filePath: string, sheet: string) => previewSheet(filePath, sheet))
  ipcMain.handle('central:loadSheet', async (_e, filePath: string, sheet: string, maxRows?: number) =>
    loadCentralSheet(filePath, sheet, maxRows ?? 200, 30)
  )
  ipcMain.handle('central:save', async (_e, request: CentralSaveRequest) => {
    const state = await loadState()
    if (!state.central?.path) {
      return { ok: false, message: 'Сначала выберите центральную таблицу.', warnings: [] }
    }
    const result = await saveCentralSheet(state.central.path, request, {
      backupsDir: backupsDir(),
      backupRetention: state.settings.backupRetention
    })
    if (result.ok) {
      getWindow()?.webContents.send('central:changed')
    }
    return result
  })

  ipcMain.handle('central:set', async (_e, filePath: string) => {
    if (!isReadableWorkbook(filePath)) {
      throw new Error('Поддерживаются файлы .xlsx, .xlsm и .xls')
    }
    const meta = await inspectWorkbook(filePath)
    const state = await updateState((s) => {
      s.central = { path: filePath }
    })
    await refreshWatch(getWindow)
    getWindow()?.webContents.send('state:changed')
    return { state, meta }
  })

  ipcMain.handle('target:add', async (_e, filePath: string, displayName?: string) => {
    if (!isReadableWorkbook(filePath)) {
      throw new Error('Поддерживаются файлы .xlsx, .xlsm и .xls')
    }
    await inspectWorkbook(filePath)
    const target: TargetWorkbook = {
      id: randomUUID(),
      path: filePath,
      displayName: displayName?.trim() || basename(filePath).replace(/\.(xlsx|xlsm|xls)$/i, ''),
      enabled: true,
      alias: slugAlias(basename(filePath))
    }
    const state = await updateState((s) => {
      if (!s.targets.some((t) => t.path === filePath)) s.targets.push(target)
    })
    getWindow()?.webContents.send('state:changed')
    return state
  })

  ipcMain.handle('target:update', async (_e, id: string, patch: Partial<TargetWorkbook>) => {
    const state = await updateState((s) => {
      s.targets = s.targets.map((t) => (t.id === id ? { ...t, ...patch, id: t.id } : t))
    })
    getWindow()?.webContents.send('state:changed')
    return state
  })

  ipcMain.handle('target:remove', async (_e, id: string) => {
    const state = await updateState((s) => {
      s.targets = s.targets.filter((t) => t.id !== id)
      s.rules = s.rules.filter((r) => r.targetId !== id)
    })
    getWindow()?.webContents.send('state:changed')
    return state
  })

  ipcMain.handle('rule:save', async (_e, rule: SyncRule) => {
    const state = await updateState((s) => {
      const idx = s.rules.findIndex((r) => r.id === rule.id)
      if (idx >= 0) s.rules[idx] = rule
      else s.rules.push({ ...rule, id: rule.id || randomUUID() })
    })
    getWindow()?.webContents.send('state:changed')
    return state
  })

  ipcMain.handle('rule:delete', async (_e, id: string) => {
    const state = await updateState((s) => {
      s.rules = s.rules.filter((r) => r.id !== id)
    })
    getWindow()?.webContents.send('state:changed')
    return state
  })

  ipcMain.handle('sync:dryRun', async (_e, request: SyncRequest) => {
    const state = await loadState()
    return dryRunSync(state, request)
  })

  ipcMain.handle('sync:run', async (_e, request: SyncRequest = {}) => {
    return runSync(getWindow, request)
  })

  ipcMain.handle('history:restore', async (_e, backupPath: string, targetPath: string) => {
    await restoreBackup(backupPath, targetPath)
    await updateState((s) => {
      s.history.unshift({
        id: randomUUID(),
        at: new Date().toISOString(),
        trigger: 'manual',
        ok: true,
        message: `Восстановлена резервная копия файла «${basename(targetPath)}».`,
        writesApplied: 0,
        backups: [],
        errors: []
      })
    })
    getWindow()?.webContents.send('state:changed')
    return loadState()
  })

  ipcMain.handle('demo:create', async () => {
    const demo = await createDemoWorkspace(demoDir())
    const next = await updateState((state) =>
      applyDemoProject(
        state,
        {
          central: demo.state.central!,
          targets: demo.state.targets,
          rules: demo.state.rules
        },
        randomUUID()
      )
    )
    await refreshWatch(getWindow)
    getWindow()?.webContents.send('state:changed')
    return next
  })

  ipcMain.handle('project:create', async (_e, name: string) => {
    const state = await updateState((s) => createProject(s, name, randomUUID()))
    await refreshWatch(getWindow)
    getWindow()?.webContents.send('state:changed')
    return state
  })

  ipcMain.handle('project:switch', async (_e, projectId: string) => {
    const state = await updateState((s) => switchProject(s, projectId))
    await refreshWatch(getWindow)
    getWindow()?.webContents.send('state:changed')
    return state
  })

  ipcMain.handle('project:rename', async (_e, projectId: string, name: string) => {
    const state = await updateState((s) => renameProject(s, projectId, name))
    getWindow()?.webContents.send('state:changed')
    return state
  })

  ipcMain.handle('project:delete', async (_e, projectId: string) => {
    const state = await updateState((s) => deleteProject(s, projectId))
    await refreshWatch(getWindow)
    getWindow()?.webContents.send('state:changed')
    return state
  })

  ipcMain.handle('settings:save', async (_e, settings: AppSettings) => {
    const state = await updateState((s) => {
      s.settings = {
        ...settings,
        appearance: normalizeAppearance(settings.appearance)
      }
    })
    await refreshWatch(getWindow)
    await startInternetSync(getWindow())
    getWindow()?.webContents.send('state:changed')
    return state
  })

  ipcMain.handle('appearance:pickWallpaper', async () => {
    const win = getWindow()
    const options = {
      title: 'Выберите обои',
      properties: ['openFile'] as Array<'openFile'>,
      filters: [{ name: 'Изображения', extensions: ['png', 'jpg', 'jpeg', 'webp'] }]
    }
    const result = win ? await dialog.showOpenDialog(win, options) : await dialog.showOpenDialog(options)
    const source = result.canceled ? null : result.filePaths[0]
    if (!source) return null
    const ext = extname(source).toLowerCase()
    if (!['.png', '.jpg', '.jpeg', '.webp'].includes(ext)) {
      throw new Error('Поддерживаются изображения PNG, JPG и WEBP')
    }
    await mkdir(wallpapersDir(), { recursive: true })
    for (const name of await readdir(wallpapersDir()).catch(() => [])) {
      if (name.startsWith('custom.')) await unlink(join(wallpapersDir(), name)).catch(() => undefined)
    }
    const dest = join(wallpapersDir(), `custom${ext}`)
    await copyFile(source, dest)
    const dataUrl = await fileToDataUrl(dest)
    const state = await updateState((s) => {
      s.settings.appearance = normalizeAppearance({
        ...s.settings.appearance,
        wallpaper: 'custom',
        customWallpaperPath: dest,
        customWallpaperDataUrl: ''
      })
    })
    getWindow()?.webContents.send('state:changed')
    return { state, dataUrl, path: dest }
  })

  ipcMain.handle('appearance:loadWallpaper', async () => {
    const state = await loadState()
    const path = state.settings.appearance.customWallpaperPath
    if (!path) return null
    try {
      return await fileToDataUrl(path)
    } catch {
      return null
    }
  })

  ipcMain.handle('appearance:clearWallpaper', async () => {
    const state = await loadState()
    const path = state.settings.appearance.customWallpaperPath
    if (path) await unlink(path).catch(() => undefined)
    const next = await updateState((s) => {
      s.settings.appearance = normalizeAppearance({
        ...s.settings.appearance,
        wallpaper: s.settings.appearance.wallpaper === 'custom' ? 'none' : s.settings.appearance.wallpaper,
        customWallpaperPath: '',
        customWallpaperDataUrl: ''
      })
    })
    getWindow()?.webContents.send('state:changed')
    return next
  })

  ipcMain.handle('fs:openPath', async (_e, filePath: string) => shell.openPath(filePath))
  ipcMain.handle('fs:showInFolder', async (_e, filePath: string) => {
    shell.showItemInFolder(filePath)
  })

  ipcMain.handle('internet:status', async () => getInternetStatus())
  ipcMain.handle('internet:test', async () => testInternetConnection())
  ipcMain.handle('internet:randomRoom', async () => ({ roomId: randomRoomId(), passphrase: randomPassphrase() }))

  ipcMain.handle('updates:status', async () => getUpdateStatus())
  ipcMain.handle('updates:check', async () => checkForUpdates())
  ipcMain.handle('updates:download', async () => downloadUpdate())
  ipcMain.handle('updates:install', async () => installUpdate())

  ipcMain.handle('window:minimize', async () => getWindow()?.minimize())
  ipcMain.handle('window:maximize', async () => {
    const win = getWindow()
    if (!win) return false
    if (win.isMaximized()) win.unmaximize()
    else win.maximize()
    return win.isMaximized()
  })
  ipcMain.handle('window:close', async () => getWindow()?.hide())
  ipcMain.handle('window:isMaximized', async () => getWindow()?.isMaximized() ?? false)
}

export async function runSync(getWindow: () => BrowserWindow | null, request: SyncRequest = {}) {
  const state = await loadState()
  const result = await applySync(state, { trigger: 'manual', ...request }, {
    backupsDir: backupsDir(),
    backupRetention: state.settings.backupRetention
  })
  if (result.log) {
    await updateState((s) => {
      s.history.unshift(result.log!)
      s.history = s.history.slice(0, 200)
    })
  }
  if (result.ok && result.writes.length) {
    await broadcastLocalWrites(result.writes, await loadState())
  }
  getWindow()?.webContents.send('state:changed')
  getWindow()?.webContents.send('sync:finished', result)
  return result
}

export async function refreshWatch(getWindow: () => BrowserWindow | null): Promise<void> {
  const state = await loadState()
  if (state.central?.path) {
    await startWatch(state.central.path, () => {
      getWindow()?.webContents.send('central:changed')
      void loadState().then((latest) => {
        if (latest.settings.autoWatch) void runSync(getWindow, { trigger: 'watch' })
      })
    })
  } else {
    await stopWatch()
  }
}

async function fileToDataUrl(filePath: string): Promise<string> {
  const buf = await readFile(filePath)
  const ext = extname(filePath).toLowerCase()
  const mime = ext === '.png' ? 'image/png' : ext === '.webp' ? 'image/webp' : 'image/jpeg'
  return `data:${mime};base64,${buf.toString('base64')}`
}

function slugAlias(fileName: string): string {
  return fileName
    .replace(/\.(xlsx|xlsm|xls)$/i, '')
    .toLowerCase()
    .replace(/[^a-z0-9а-яё]+/gi, '-')
    .replace(/^-|-$/g, '')
    .slice(0, 40) || 'target'
}
