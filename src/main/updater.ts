import { app, type BrowserWindow } from 'electron'
import electronUpdater from 'electron-updater'
import type { UpdateStatus } from '../shared/types'
import { loadState } from './store'

const { autoUpdater } = electronUpdater

let status: UpdateStatus = { state: 'idle', message: 'Обновления ещё не проверялись' }

export function getUpdateStatus(): UpdateStatus {
  return status
}

export function setupUpdater(getWindow: () => BrowserWindow | null): void {
  autoUpdater.autoDownload = false
  autoUpdater.autoInstallOnAppQuit = true
  autoUpdater.logger = null

  autoUpdater.on('checking-for-update', () => setStatus(getWindow, { state: 'checking', message: 'Проверка обновлений…' }))
  autoUpdater.on('update-available', (info) =>
    setStatus(getWindow, { state: 'available', version: info.version, message: `Доступна версия ${info.version}` })
  )
  autoUpdater.on('update-not-available', () =>
    setStatus(getWindow, { state: 'not-available', message: 'Установлена актуальная версия' })
  )
  autoUpdater.on('download-progress', (p) =>
    setStatus(getWindow, {
      state: 'downloading',
      progress: Math.round(p.percent),
      message: `Загрузка обновления: ${Math.round(p.percent)}%`
    })
  )
  autoUpdater.on('update-downloaded', (info) =>
    setStatus(getWindow, {
      state: 'downloaded',
      version: info.version,
      progress: 100,
      message: 'Обновление загружено. Можно установить и перезапустить.'
    })
  )
  autoUpdater.on('error', (err) =>
    setStatus(getWindow, { state: 'error', message: redactSecrets(err?.message || 'Ошибка проверки обновлений') })
  )
}

export async function checkForUpdates(): Promise<UpdateStatus> {
  if (!app.isPackaged) {
    status = { state: 'not-available', message: 'Проверка обновлений доступна в установленной версии приложения.' }
    return status
  }
  await applyFeedUrl()
  try {
    await autoUpdater.checkForUpdates()
  } catch (err) {
    status = {
      state: 'error',
      message: redactSecrets(err instanceof Error ? err.message : 'Не удалось проверить обновления')
    }
  }
  return status
}

export async function downloadUpdate(): Promise<UpdateStatus> {
  if (!app.isPackaged) return status
  await applyFeedUrl()
  await autoUpdater.downloadUpdate()
  return status
}

export function installUpdate(): void {
  if (!app.isPackaged) return
  autoUpdater.quitAndInstall(false, true)
}

export async function applyFeedUrl(): Promise<void> {
  const state = await loadState()
  const custom = state.settings.customUpdateFeedUrl.trim()
  const token = state.settings.githubUpdateToken.trim()

  if (token) {
    autoUpdater.requestHeaders = {
      ...(autoUpdater.requestHeaders ?? {}),
      Authorization: `token ${token}`
    }
  } else if (autoUpdater.requestHeaders) {
    const next = { ...autoUpdater.requestHeaders }
    delete next.Authorization
    autoUpdater.requestHeaders = next
  }

  if (custom) {
    autoUpdater.setFeedURL({
      provider: 'generic',
      url: custom,
      ...(token ? { requestHeaders: { Authorization: `token ${token}` } } : {})
    })
  } else {
    autoUpdater.setFeedURL({
      provider: 'github',
      owner: 'Johny-Silverhand',
      repo: 'excel-sync-pro',
      private: Boolean(token),
      ...(token ? { token } : {})
    })
  }
}

function redactSecrets(message: string): string {
  return message.replace(/gh[pousr]_[A-Za-z0-9_]+/g, '[скрыто]').replace(/token\s+\S+/gi, 'token [скрыто]')
}

function setStatus(getWindow: () => BrowserWindow | null, next: UpdateStatus): void {
  status = { ...next, message: next.message ? redactSecrets(next.message) : next.message }
  getWindow()?.webContents.send('updates:status', status)
}
