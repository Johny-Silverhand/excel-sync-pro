import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { startSyncServer } from '../sync-server/src/index.js'
import { applyRemoteWrites, applySync } from '../src/shared/excel/engine'
import { InternetSyncClient } from '../src/shared/sync-client'
import { writesToDelta } from '../src/shared/protocol'
import { decryptJson, deriveRoomKey, encryptJson } from '../src/shared/crypto'
import { makeState, readCell, tempDir, writeWorkbook } from './helpers'

function waitFor(check: () => boolean, timeoutMs = 5000): Promise<void> {
  return new Promise((resolve, reject) => {
    const started = Date.now()
    const timer = setInterval(() => {
      if (check()) {
        clearInterval(timer)
        resolve()
      } else if (Date.now() - started > timeoutMs) {
        clearInterval(timer)
        reject(new Error('timeout'))
      }
    }, 25)
  })
}

describe('encrypted internet sync', () => {
  it('relays encrypted deltas and updates the receiver workbook', async () => {
    const dir = await tempDir()
    const server = await startSyncServer({ port: 0, host: '127.0.0.1' })
    const url = `ws://127.0.0.1:${server.port}`
    const roomId = 'ROOMTEST'
    const passphrase = 'correct horse battery'

    const masterCentral = join(dir, 'central.xlsx')
    const masterTarget = join(dir, 'master-target.xlsx')
    const receiverTarget = join(dir, 'receiver-target.xlsx')

    await writeWorkbook(masterCentral, (wb) => {
      wb.addWorksheet('Итоги').getCell('B5').value = 321
    })
    await writeWorkbook(masterTarget, (wb) => {
      wb.addWorksheet('Отчёт').getCell('C12').value = 0
    })
    await writeWorkbook(receiverTarget, (wb) => {
      wb.addWorksheet('Отчёт').getCell('C12').value = 0
    })

    let masterReady = false
    let receiverReady = false
    let applied = false

    const receiverClient = new InternetSyncClient({
      serverUrl: url,
      roomId,
      passphrase,
      role: 'receiver',
      deviceName: 'Ведомый',
      onStatus: (status) => {
        if (status === 'connected') receiverReady = true
      },
      onDelta: async (delta) => {
        await applyRemoteWrites(
          receiverTarget,
          delta.writes.map((w) => ({
            sheet: w.sheet,
            address: w.address,
            newValue: w.newValue,
            valueKind: w.valueKind
          })),
          { backupsDir: join(dir, 'backups'), backupRetention: 5, targetId: 'recv' }
        )
        applied = true
      }
    })
    const masterClient = new InternetSyncClient({
      serverUrl: url,
      roomId,
      passphrase,
      role: 'master',
      deviceName: 'Главный',
      onStatus: (status) => {
        if (status === 'connected') masterReady = true
      }
    })

    receiverClient.connect()
    masterClient.connect()
    await waitFor(() => masterReady && receiverReady)

    const state = makeState(
      masterCentral,
      [{ id: 't1', path: masterTarget, displayName: 'Отчёт', enabled: true, alias: 'report' }],
      [
        {
          id: 'r1',
          name: 'cell',
          enabled: true,
          targetId: 't1',
          mode: 'cell',
          cell: { mappings: [{ source: 'Итоги!B5', target: 'Отчёт!C12' }] }
        }
      ]
    )
    const local = await applySync(state, {}, { backupsDir: join(dir, 'backups'), backupRetention: 5 })
    expect(local.ok).toBe(true)
    await masterClient.sendDelta(writesToDelta(local.writes, { t1: 'report' }, 'Главный'))
    await waitFor(() => applied)

    expect(await readCell(receiverTarget, 'Отчёт', 'C12')).toBe(321)

    const key = deriveRoomKey(passphrase, roomId)
    const packed = encryptJson({ hello: 'мир' }, key)
    expect(JSON.stringify(packed)).not.toContain('мир')
    expect(decryptJson<{ hello: string }>(packed, key).hello).toBe('мир')

    masterClient.disconnect()
    receiverClient.disconnect()
    await server.close()
  })
})
