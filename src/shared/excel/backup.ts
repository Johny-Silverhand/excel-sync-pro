import { copyFile, mkdir, readdir, rm, stat } from 'node:fs/promises'
import { basename, join } from 'node:path'
import { randomUUID } from 'node:crypto'
import type { BackupRecord } from '../types'

export async function createBackup(
  targetPath: string,
  targetId: string,
  backupsDir: string,
  retention: number
): Promise<BackupRecord> {
  await mkdir(backupsDir, { recursive: true })
  const fileName = basename(targetPath)
  const stamp = new Date().toISOString().replace(/[:.]/g, '-')
  const backupName = `${targetId}__${stamp}__${fileName}`
  const backupPath = join(backupsDir, backupName)
  await copyFile(targetPath, backupPath)
  await enforceRetention(backupsDir, targetId, retention)
  return {
    id: randomUUID(),
    targetId,
    targetPath,
    backupPath,
    createdAt: new Date().toISOString(),
    fileName
  }
}

export async function restoreBackup(backupPath: string, targetPath: string): Promise<void> {
  await stat(backupPath)
  await copyFile(backupPath, targetPath)
}

export async function listBackups(backupsDir: string): Promise<string[]> {
  try {
    const names = await readdir(backupsDir)
    return names.filter((n) => n.toLowerCase().endsWith('.xlsx') || n.toLowerCase().endsWith('.xlsm'))
  } catch {
    return []
  }
}

async function enforceRetention(backupsDir: string, targetId: string, retention: number): Promise<void> {
  const limit = Math.max(1, retention || 20)
  const names = (await readdir(backupsDir))
    .filter((n) => n.startsWith(`${targetId}__`))
    .sort()
  const extra = names.length - limit
  if (extra <= 0) return
  for (const name of names.slice(0, extra)) {
    await rm(join(backupsDir, name), { force: true })
  }
}
