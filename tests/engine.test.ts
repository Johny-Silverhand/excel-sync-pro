import { chmod, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import ExcelJS from 'exceljs'
import { describe, expect, it } from 'vitest'
import { applySync, dryRunSync } from '../src/shared/excel/engine'
import { inspectWorkbook, previewSheet } from '../src/shared/excel/inspect'
import { createBackup, restoreBackup } from '../src/shared/excel/backup'
import { LOCKED_FILE_MESSAGE } from '../src/shared/excel/lock'
import { createDemoWorkspace } from '../src/shared/excel/demo'
import { makeState, readCell, tempDir, writeWorkbook } from './helpers'

describe('Excel sync engine', () => {
  it('syncs cell mappings using evaluated formula values', async () => {
    const dir = await tempDir()
    const central = join(dir, 'central.xlsx')
    const target = join(dir, 'target.xlsx')
    await writeWorkbook(central, (wb) => {
      const ws = wb.addWorksheet('Итоги')
      ws.getCell('B5').value = { formula: 'SUM(B1:B2)', result: 150 }
      ws.getCell('B1').value = 70
      ws.getCell('B2').value = 80
    })
    await writeWorkbook(target, (wb) => {
      const ws = wb.addWorksheet('Отчёт')
      ws.getCell('C12').value = 0
      ws.getCell('C12').numFmt = '#,##0.00'
      ws.getCell('C12').font = { name: 'Calibri', bold: true, color: { argb: 'FF1F4E79' } }
      ws.getCell('D12').value = { formula: 'C12*2', result: 0 }
      ws.getColumn(3).width = 22
    })

    const state = makeState(
      central,
      [{ id: 't1', path: target, displayName: 'Отчёт', enabled: true, alias: 'report' }],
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

    const preview = await dryRunSync(state)
    expect(preview.errors).toEqual([])
    expect(preview.writes[0]?.newValue).toBe(150)
    expect(String(preview.writes[0]?.newValue)).not.toContain('[object Object]')

    const result = await applySync(state, {}, { backupsDir: join(dir, 'backups'), backupRetention: 5 })
    expect(result.ok).toBe(true)
    expect(await readCell(target, 'Отчёт', 'C12')).toBe(150)

    const wb = new ExcelJS.Workbook()
    await wb.xlsx.readFile(target)
    const sheet = wb.getWorksheet('Отчёт')!
    expect(sheet.getCell('C12').numFmt).toBe('#,##0.00')
    expect(sheet.getCell('C12').font?.bold).toBe(true)
    expect(sheet.getColumn(3).width).toBe(22)
    const untouched = sheet.getCell('D12').value as ExcelJS.CellFormulaValue
    expect(untouched.formula).toBe('C12*2')
  })

  it('syncs ranges with filters and append mode', async () => {
    const dir = await tempDir()
    const central = join(dir, 'central.xlsx')
    const target = join(dir, 'target.xlsx')
    await writeWorkbook(central, (wb) => {
      const ws = wb.addWorksheet('Учёт')
      ws.addRow(['Артикул', 'Имя', 'Остаток'])
      ws.addRow(['A-1', 'Кабель', 5])
      ws.addRow(['A-2', 'Пусто', 0])
      ws.addRow(['A-3', 'Лампа', 9])
    })
    await writeWorkbook(target, (wb) => {
      const ws = wb.addWorksheet('Склад')
      ws.addRow(['Артикул', 'Имя'])
    })

    const overwrite = makeState(
      central,
      [{ id: 't1', path: target, displayName: 'Склад', enabled: true, alias: 'wh' }],
      [
        {
          id: 'r1',
          name: 'range',
          enabled: true,
          targetId: 't1',
          mode: 'range',
          range: {
            sourceSheet: 'Учёт',
            targetSheet: 'Склад',
            sourceRange: 'A2:B10',
            columnPairs: [
              { source: 'A', target: 'A' },
              { source: 'B', target: 'B' }
            ],
            targetStart: 'A2',
            filter: { column: 'C', op: 'gt', value: '0' },
            writeMode: 'overwrite'
          }
        }
      ]
    )
    const first = await applySync(overwrite, {}, { backupsDir: join(dir, 'backups'), backupRetention: 5 })
    expect(first.ok).toBe(true)
    expect(await readCell(target, 'Склад', 'A2')).toBe('A-1')
    expect(await readCell(target, 'Склад', 'A3')).toBe('A-3')

    const appendState = structuredClone(overwrite)
    appendState.rules[0].range!.writeMode = 'append'
    appendState.rules[0].range!.filter = { column: 'A', op: 'equals', value: 'A-2' }
    const second = await applySync(appendState, {}, { backupsDir: join(dir, 'backups'), backupRetention: 5 })
    expect(second.ok).toBe(true)
    expect(await readCell(target, 'Склад', 'A4')).toBe('A-2')
  })

  it('upserts and appends rows by key', async () => {
    const dir = await tempDir()
    const central = join(dir, 'central.xlsx')
    const target = join(dir, 'target.xlsx')
    await writeWorkbook(central, (wb) => {
      const ws = wb.addWorksheet('Учёт')
      ws.addRow(['Артикул', 'Имя', 'Остаток'])
      ws.addRow(['A-100', 'Кабель', 42])
      ws.addRow(['A-200', 'Новый', 7])
    })
    await writeWorkbook(target, (wb) => {
      const ws = wb.addWorksheet('Остатки')
      ws.addRow(['Артикул', 'Имя', 'Количество'])
      ws.addRow(['A-100', 'Кабель', 1])
    })

    const state = makeState(
      central,
      [{ id: 't1', path: target, displayName: 'Склад', enabled: true, alias: 'wh' }],
      [
        {
          id: 'r1',
          name: 'key',
          enabled: true,
          targetId: 't1',
          mode: 'key_sync',
          keySync: {
            sourceSheet: 'Учёт',
            targetSheet: 'Остатки',
            sourceKeyColumn: 'A',
            targetKeyColumn: 'A',
            columnMappings: [
              { source: 'B', target: 'B' },
              { source: 'C', target: 'C' }
            ],
            appendUnmatched: true,
            sourceHeaderRow: 1,
            targetHeaderRow: 1
          }
        }
      ]
    )
    const result = await applySync(state, {}, { backupsDir: join(dir, 'backups'), backupRetention: 5 })
    expect(result.ok).toBe(true)
    expect(await readCell(target, 'Остатки', 'C2')).toBe(42)
    expect(await readCell(target, 'Остатки', 'A3')).toBe('A-200')
    expect(await readCell(target, 'Остатки', 'C3')).toBe(7)
  })

  it('creates backups and restores them', async () => {
    const dir = await tempDir()
    const target = join(dir, 'target.xlsx')
    await writeWorkbook(target, (wb) => {
      wb.addWorksheet('Лист1').getCell('A1').value = 'оригинал'
    })
    const backup = await createBackup(target, 't1', join(dir, 'backups'), 3)
    await writeWorkbook(target, (wb) => {
      wb.addWorksheet('Лист1').getCell('A1').value = 'изменено'
    })
    await restoreBackup(backup.backupPath, target)
    expect(await readCell(target, 'Лист1', 'A1')).toBe('оригинал')
  })

  it('returns a Russian locked-file error', async () => {
    const dir = await tempDir()
    const central = join(dir, 'central.xlsx')
    const target = join(dir, 'target.xlsx')
    await writeWorkbook(central, (wb) => {
      wb.addWorksheet('Итоги').getCell('B5').value = 10
    })
    await writeWorkbook(target, (wb) => {
      wb.addWorksheet('Отчёт').getCell('C12').value = 0
    })
    await writeFile(join(dir, '~$target.xlsx'), 'lock')
    const state = makeState(
      central,
      [{ id: 't1', path: target, displayName: 'Отчёт', enabled: true, alias: 'report' }],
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
    const result = await applySync(state, {}, { backupsDir: join(dir, 'backups'), backupRetention: 5 })
    expect(result.ok).toBe(false)
    expect(result.locked).toBe(true)
    expect(result.errors.join(' ')).toContain(LOCKED_FILE_MESSAGE)
    expect(await readCell(target, 'Отчёт', 'C12')).toBe(0)
  })

  it('creates a demo workspace with all three rule types', async () => {
    const dir = await tempDir()
    const demo = await createDemoWorkspace(dir)
    expect(demo.state.rules.map((r) => r.mode).sort()).toEqual(['cell', 'key_sync', 'range'])
    const meta = await inspectWorkbook(demo.centralPath)
    expect(meta.sheets.map((s) => s.name)).toEqual(expect.arrayContaining(['Учёт', 'Итоги']))
    const preview = await previewSheet(demo.centralPath, 'Учёт')
    expect(preview.rows[1]?.[0]).toBe('A-100')
    const result = await applySync(demo.state, {}, { backupsDir: join(dir, 'backups'), backupRetention: 5 })
    expect(result.errors).toEqual([])
    expect(result.ok).toBe(true)
    expect(await readCell(demo.warehousePath, 'Остатки', 'C2')).toBe(42)
  })
})

describe('locked chmod fallback', () => {
  it('detects EACCES when the target is not writable', async () => {
    if (process.platform === 'win32') return
    const dir = await tempDir()
    const central = join(dir, 'central.xlsx')
    const target = join(dir, 'target.xlsx')
    await writeWorkbook(central, (wb) => {
      wb.addWorksheet('Итоги').getCell('B5').value = 3
    })
    await writeWorkbook(target, (wb) => {
      wb.addWorksheet('Отчёт').getCell('C12').value = 0
    })
    await chmod(target, 0o444)
    const state = makeState(
      central,
      [{ id: 't1', path: target, displayName: 'Отчёт', enabled: true, alias: 'report' }],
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
    const result = await applySync(state, {}, { backupsDir: join(dir, 'backups'), backupRetention: 5 })
    await chmod(target, 0o644)
    expect(result.ok).toBe(false)
    expect(result.errors.join(' ')).toMatch(/Excel|открыт/i)
  })
})
