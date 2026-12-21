import { join } from 'node:path'
import ExcelJS from 'exceljs'
import { describe, expect, it } from 'vitest'
import { applySync, dryRunSync } from '../src/shared/excel/engine'
import { inspectWorkbook } from '../src/shared/excel/inspect'
import { extractEvaluatedValue, loadCachedValues } from '../src/shared/excel/values'
import { makeMacroXlsm, makeState, readCell, tempDir, writeLegacyXls, writeWorkbook, zipHasVba } from './helpers'

describe('Microsoft Excel compatibility', () => {
  it('supports Cyrillic sheet names, spaces and special characters', async () => {
    const dir = await tempDir()
    const central = join(dir, 'central.xlsx')
    const target = join(dir, 'target.xlsx')
    await writeWorkbook(central, (wb) => {
      const ws = wb.addWorksheet('Итоги 2026 (склад) & учёт')
      ws.getCell('B5').value = 777
    })
    await writeWorkbook(target, (wb) => {
      const ws = wb.addWorksheet('Отчёт (рук.)')
      ws.getCell('C12').value = 0
    })
    const state = makeState(
      central,
      [{ id: 't1', path: target, displayName: 'Сводка', enabled: true, alias: 'sum' }],
      [
        {
          id: 'r1',
          name: 'cyr',
          enabled: true,
          targetId: 't1',
          mode: 'cell',
          cell: { mappings: [{ source: "'Итоги 2026 (склад) & учёт'!B5", target: "'Отчёт (рук.)'!C12" }] }
        }
      ]
    )
    const result = await applySync(state, {}, { backupsDir: join(dir, 'backups'), backupRetention: 5 })
    expect(result.ok).toBe(true)
    expect(await readCell(target, 'Отчёт (рук.)', 'C12')).toBe(777)
  })

  it('writes into the master cell of a merged range without breaking the merge', async () => {
    const dir = await tempDir()
    const central = join(dir, 'central.xlsx')
    const target = join(dir, 'target.xlsx')
    await writeWorkbook(central, (wb) => {
      wb.addWorksheet('Итоги').getCell('B5').value = 55
    })
    await writeWorkbook(target, (wb) => {
      const ws = wb.addWorksheet('Отчёт')
      ws.mergeCells('C12:D13')
      ws.getCell('C12').value = 0
      ws.getCell('C12').font = { bold: true, name: 'Calibri' }
    })
    const state = makeState(
      central,
      [{ id: 't1', path: target, displayName: 'Сводка', enabled: true, alias: 'sum' }],
      [
        {
          id: 'r1',
          name: 'merge',
          enabled: true,
          targetId: 't1',
          mode: 'cell',
          cell: { mappings: [{ source: 'Итоги!B5', target: 'Отчёт!D13' }] }
        }
      ]
    )
    const preview = await dryRunSync(state)
    expect(preview.writes[0]?.address).toBe('C12')
    const result = await applySync(state, {}, { backupsDir: join(dir, 'backups'), backupRetention: 5 })
    expect(result.ok).toBe(true)
    const wb = new ExcelJS.Workbook()
    await wb.xlsx.readFile(target)
    const sheet = wb.getWorksheet('Отчёт')!
    expect(sheet.getCell('C12').value).toBe(55)
    expect(sheet.getCell('D13').isMerged).toBe(true)
    expect(sheet.getCell('D13').master.address).toBe('C12')
    expect(sheet.getCell('C12').font?.bold).toBe(true)
  })

  it('reads cached formula values for numbers, dates, strings and booleans', async () => {
    const dir = await tempDir()
    const central = join(dir, 'Формулы.xlsx')
    await writeWorkbook(central, (wb) => {
      const ws = wb.addWorksheet('Данные')
      ws.getCell('A1').value = { formula: '1+2', result: 3 }
      ws.getCell('A2').value = { formula: '"склад"', result: 'склад' }
      ws.getCell('A3').value = { formula: 'TRUE', result: true }
      ws.getCell('A4').value = { formula: 'DATE(2026,12,21)', result: new Date(Date.UTC(2026, 11, 21)) }
    })
    const cached = loadCachedValues(central)
    const wb = new ExcelJS.Workbook()
    await wb.xlsx.readFile(central)
    const sheet = wb.getWorksheet('Данные')!
    expect(extractEvaluatedValue(sheet.getCell('A1'), cached.get('Данные'))).toBe(3)
    expect(extractEvaluatedValue(sheet.getCell('A2'), cached.get('Данные'))).toBe('склад')
    expect(extractEvaluatedValue(sheet.getCell('A3'), cached.get('Данные'))).toBe(true)
    const dateValue = extractEvaluatedValue(sheet.getCell('A4'), cached.get('Данные'))
    expect(dateValue instanceof Date || typeof dateValue === 'number' || typeof dateValue === 'string').toBe(true)
    expect(String(extractEvaluatedValue(sheet.getCell('A1'), cached.get('Данные')))).not.toBe('[object Object]')
  })

  it('reads legacy .xls central workbooks', async () => {
    const dir = await tempDir()
    const central = join(dir, 'legacy.xls')
    const target = join(dir, 'target.xlsx')
    await writeLegacyXls(central)
    await writeWorkbook(target, (wb) => {
      const ws = wb.addWorksheet('Склад')
      ws.getCell('A1').value = ''
    })
    const meta = await inspectWorkbook(central)
    expect(meta.format).toBe('xls')
    expect(meta.sheets[0]?.name).toBe('Учёт остатков')
    const state = makeState(
      central,
      [{ id: 't1', path: target, displayName: 'Склад', enabled: true, alias: 'wh' }],
      [
        {
          id: 'r1',
          name: 'xls',
          enabled: true,
          targetId: 't1',
          mode: 'cell',
          cell: { mappings: [{ source: "'Учёт остатков'!B2", target: 'Склад!A1' }] }
        }
      ]
    )
    const result = await applySync(state, {}, { backupsDir: join(dir, 'backups'), backupRetention: 5 })
    expect(result.ok).toBe(true)
    expect(await readCell(target, 'Склад', 'A1')).toBe(42)
  })

  it('preserves VBA parts when writing .xlsm targets', async () => {
    const dir = await tempDir()
    const central = join(dir, 'central.xlsx')
    const xlsx = join(dir, 'plain.xlsx')
    const xlsm = join(dir, 'macro.xlsm')
    await writeWorkbook(central, (wb) => {
      wb.addWorksheet('Итоги').getCell('B5').value = 9
    })
    await writeWorkbook(xlsx, (wb) => {
      wb.addWorksheet('Отчёт').getCell('C12').value = 0
    })
    await makeMacroXlsm(xlsx, xlsm)
    expect(await zipHasVba(xlsm)).toBe(true)
    const state = makeState(
      central,
      [{ id: 't1', path: xlsm, displayName: 'Макросы', enabled: true, alias: 'macro' }],
      [
        {
          id: 'r1',
          name: 'xlsm',
          enabled: true,
          targetId: 't1',
          mode: 'cell',
          cell: { mappings: [{ source: 'Итоги!B5', target: 'Отчёт!C12' }] }
        }
      ]
    )
    const result = await applySync(state, {}, { backupsDir: join(dir, 'backups'), backupRetention: 5 })
    expect(result.ok).toBe(true)
    expect(await readCell(xlsm, 'Отчёт', 'C12')).toBe(9)
    expect(await zipHasVba(xlsm)).toBe(true)
  })
})
