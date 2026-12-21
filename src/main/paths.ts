import { join } from 'node:path'
import { app } from 'electron'

export function userDataDir(): string {
  return app.getPath('userData')
}

export function stateFile(): string {
  return join(userDataDir(), 'state.json')
}

export function backupsDir(): string {
  return join(userDataDir(), 'backups')
}

export function demoDir(): string {
  return join(userDataDir(), 'demo-workspace')
}

export function logsDir(): string {
  return join(userDataDir(), 'logs')
}

export function wallpapersDir(): string {
  return join(userDataDir(), 'wallpapers')
}
