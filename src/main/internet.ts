import type { BrowserWindow } from 'electron'
import { InternetSyncClient } from '../shared/sync-client'
import { writesToDelta, type SyncDeltaPayload } from '../shared/protocol'
import { applyRemoteWrites } from '../shared/excel/engine'
import type { AppState, InternetRuntimeStatus, PlannedWrite } from '../shared/types'
import { backupsDir } from './paths'
import { loadState, updateState } from './store'

let client: InternetSyncClient | null = null
let runtime: InternetRuntimeStatus = { status: 'disabled', message: 'Интернет-синхронизация выключена', peers: 0 }

export function getInternetStatus(): InternetRuntimeStatus {
  return runtime
}

export async function stopInternetSync(): Promise<void> {
  client?.disconnect()
  client = null
  runtime = { status: 'disabled', message: 'Интернет-синхронизация выключена', peers: 0 }
}

export async function startInternetSync(win: BrowserWindow | null): Promise<InternetRuntimeStatus> {
  const state = await loadState()
  const cfg = state.settings.internet
  await stopInternetSync()
  if (!cfg.enabled) {
    broadcast(win)
    return runtime
  }
  if (!cfg.serverUrl || !cfg.roomId || !cfg.passphrase) {
    runtime = { status: 'error', message: 'Укажите URL сервера, код комнаты и пароль.', peers: 0 }
    broadcast(win)
    return runtime
  }

  runtime = { status: 'connecting', message: 'Подключение…', peers: 0 }
  broadcast(win)

  client = new InternetSyncClient({
    serverUrl: cfg.serverUrl,
    roomId: cfg.roomId,
    passphrase: cfg.passphrase,
    role: cfg.role,
    deviceName: cfg.deviceName || 'ExcelSync Pro',
    onStatus: (status, message, peers) => {
      runtime = {
        status,
        message,
        peers: peers ?? runtime.peers,
        lastError: status === 'error' ? message : undefined
      }
      broadcast(win)
    },
    onDelta: async (delta) => {
      if (cfg.role !== 'receiver') return
      await applyIncomingDelta(delta, win)
    }
  })
  client.connect()
  return runtime
}

export async function testInternetConnection(): Promise<{ ok: boolean; message: string }> {
  const state = await loadState()
  const cfg = state.settings.internet
  if (!cfg.serverUrl || !cfg.roomId || !cfg.passphrase) {
    return { ok: false, message: 'Укажите URL сервера, код комнаты и пароль.' }
  }
  const probe = new InternetSyncClient({
    serverUrl: cfg.serverUrl,
    roomId: cfg.roomId,
    passphrase: cfg.passphrase,
    role: cfg.role,
    deviceName: cfg.deviceName || 'Проверка'
  })
  return probe.testConnection()
}

export async function broadcastLocalWrites(writes: PlannedWrite[], state: AppState): Promise<void> {
  if (!client?.isConnected()) return
  if (state.settings.internet.role !== 'master') return
  const aliasByTargetId: Record<string, string> = {}
  for (const target of state.targets) aliasByTargetId[target.id] = target.alias
  const delta = writesToDelta(writes, aliasByTargetId, state.settings.internet.deviceName || 'Главный ПК')
  if (delta.writes.length === 0) return
  await client.sendDelta(delta)
}

async function applyIncomingDelta(delta: SyncDeltaPayload, win: BrowserWindow | null): Promise<void> {
  const state = await loadState()
  const grouped = new Map<string, SyncDeltaPayload['writes']>()
  for (const write of delta.writes) {
    const list = grouped.get(write.alias) ?? []
    list.push(write)
    grouped.set(write.alias, list)
  }

  const errors: string[] = []
  let applied = 0
  for (const [alias, writes] of grouped) {
    const localPath = state.settings.internet.aliasBindings[alias]
    const target = state.targets.find((t) => t.path === localPath || t.alias === alias)
    const path = localPath || target?.path
    if (!path) {
      errors.push(`Нет локальной привязки для удалённой таблицы «${alias}».`)
      continue
    }
    try {
      const result = await applyRemoteWrites(
        path,
        writes.map((w) => ({ sheet: w.sheet, address: w.address, newValue: w.newValue, valueKind: w.valueKind })),
        {
          backupsDir: backupsDir(),
          backupRetention: state.settings.backupRetention,
          targetId: target?.id ?? alias
        }
      )
      applied += result.applied
    } catch (err) {
      errors.push(err instanceof Error ? err.message : String(err))
    }
  }

  await updateState((s) => {
    s.history.unshift({
      id: crypto.randomUUID(),
      at: new Date().toISOString(),
      trigger: 'internet',
      ok: errors.length === 0,
      message:
        errors.length === 0
          ? `Получены обновления с устройства «${delta.sourceDevice}»: записано ячеек — ${applied}.`
          : `Интернет-синхронизация завершена с ошибками. Записано ячеек — ${applied}.`,
      writesApplied: applied,
      backups: [],
      errors
    })
    s.history = s.history.slice(0, 200)
  })

  win?.webContents.send('state:changed')
  win?.webContents.send('toast', {
    kind: errors.length ? 'error' : 'success',
    message: errors.length ? errors[0] : `Применены удалённые обновления: ${applied} яч.`
  })
}

function broadcast(win: BrowserWindow | null): void {
  win?.webContents.send('internet:status', runtime)
}
