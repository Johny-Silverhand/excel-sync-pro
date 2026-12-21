import { access, constants, open, stat } from 'node:fs/promises'
import { basename, dirname, join } from 'node:path'

export const LOCKED_FILE_MESSAGE = 'Файл открыт в Excel — закройте его и нажмите Повторить'

export class LockedFileError extends Error {
  readonly code = 'FILE_LOCKED'
  readonly filePath: string
  constructor(filePath: string) {
    super(`${LOCKED_FILE_MESSAGE} («${basename(filePath)}».)`)
    this.name = 'LockedFileError'
    this.filePath = filePath
  }
}

export function isExcelLockFile(filePath: string): boolean {
  return basename(filePath).startsWith('~$')
}

export async function assertWritableWorkbook(filePath: string): Promise<void> {
  try {
    await stat(filePath)
  } catch {
    throw new Error(`Файл не найден: ${filePath}`)
  }

  const lockName = `~$${basename(filePath)}`
  const lockPath = join(dirname(filePath), lockName)
  try {
    await access(lockPath, constants.F_OK)
    throw new LockedFileError(filePath)
  } catch (err) {
    if (err instanceof LockedFileError) throw err
  }

  try {
    await access(filePath, constants.R_OK | constants.W_OK)
  } catch {
    throw new LockedFileError(filePath)
  }

  let handle
  try {
    handle = await open(filePath, 'r+')
  } catch (err) {
    const code = (err as NodeJS.ErrnoException).code
    if (code === 'EBUSY' || code === 'EPERM' || code === 'EACCES' || code === 'EAGAIN') {
      throw new LockedFileError(filePath)
    }
    throw err
  } finally {
    await handle?.close()
  }
}

export function isLockedError(err: unknown): boolean {
  if (err instanceof LockedFileError) return true
  const code = (err as NodeJS.ErrnoException | undefined)?.code
  if (code === 'EBUSY' || code === 'EPERM' || code === 'EACCES') return true
  const message = err instanceof Error ? err.message : String(err)
  return /EBUSY|EPERM|EACCES|открыт в Excel/i.test(message)
}

export function lockedMessage(filePath: string): string {
  return new LockedFileError(filePath).message
}
