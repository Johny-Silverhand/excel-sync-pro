import { basename } from 'node:path'
import { watch, type FSWatcher } from 'chokidar'
import { isExcelLockFile } from '../shared/excel/lock'

let watcher: FSWatcher | null = null
let timer: NodeJS.Timeout | null = null

export async function startWatch(filePath: string, onChange: () => void): Promise<void> {
  await stopWatch()
  watcher = watch(filePath, {
    ignoreInitial: true,
    awaitWriteFinish: { stabilityThreshold: 400, pollInterval: 100 },
    ignored: (watched) => isExcelLockFile(watched) || basename(watched).startsWith('.~')
  })
  const trigger = (changed?: string) => {
    if (changed && isExcelLockFile(changed)) return
    if (timer) clearTimeout(timer)
    timer = setTimeout(() => onChange(), 800)
  }
  watcher.on('change', (changed) => trigger(changed))
  watcher.on('add', (changed) => trigger(changed))
}

export async function stopWatch(): Promise<void> {
  if (timer) clearTimeout(timer)
  timer = null
  if (watcher) {
    await watcher.close()
    watcher = null
  }
}
