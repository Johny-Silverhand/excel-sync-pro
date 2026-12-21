import { chmod, mkdir, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import ExcelJS from 'exceljs'
import { describe, expect, it } from 'vitest'
import {
  CENTRAL_LOCKED_MESSAGE,
  loadCentralSheet,
  parseCentralInput,
  saveCentralSheet
} from '../src/shared/excel/central-edit'
import { makeMacroXlsm, readCell, tempDir, writeWorkbook, zipHasVba } from './helpers'

async function styledWorkbook(filePath: string): Promise<void> {
  await writeWorkbook(filePath, (wb) => {
    const ws = wb.addWorksheet('Учёт')
    ws.getColumn(1).width = 18
    ws.getColumn(2).width = 24
    ws.mergeCells('A1:B1')
    ws.getCell('A1').value = 'Склад'
    ws.getCell('A1').font = { name: 'Calibri', bold: true, color: { argb: 'FFFFFFFF' } }
    ws.getCell('A1').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F766E' } }
    ws.getCell('A2').value = 'A-100'
    ws.getCell('B2').value = 10
    ws.getCell('B2').numFmt = '#,##0.00'
    ws.getCell('B2').font = { name: 'Calibri', size: 11, color: { argb: 'FF1F4E79' } }
    ws.getCell('C2').value = { formula: 'B2*2', result: 20 }
    ws.getCell('A3').value = 'A-110'
    ws.getCell('B3').value = 4
    ws.getCell('C3').value = { formula: 'B3*2', result: 8 }
    ws.getCell('A4').value = 'A-120'
    ws.getCell('B4').value = 7
    ws.getCell('C4').value = { formula: 'B4*2', result: 14 }
  })
}

async function readSheet(filePath: string) {
  const wb = new ExcelJS.Workbook()
  await wb.xlsx.readFile(filePath)
  return wb.getWorksheet('Учёт')!
}

describe('central inline editor', () => {
  it('parses formulas, numbers and empty values', () => {
    expect(parseCentralInput('=SUM(B2:B10)')).toEqual({ formula: 'SUM(B2:B10)' })
    expect(parseCentralInput('42')).toBe(42)
    expect(parseCentralInput('86,5')).toBe(86.5)
    expect(parseCentralInput('')).toBeNull()
    expect(parseCentralInput('Кабель')).toBe('Кабель')
  })

  it('loads raw formulas and display values for the central sheet', async () => {
    const dir = await tempDir()
    const file = join(dir, 'central.xlsx')
    await styledWorkbook(file)
    const view = await loadCentralSheet(file, 'Учёт', 200, 30)
    expect(view.rawRows[1]?.[2]).toBe('=B2*2')
    expect(view.displayRows[1]?.[2]).toBe(20)
    expect(view.loadedRows).toBeGreaterThanOrEqual(4)
  })

  it('saves edited cells, added and deleted rows to xlsx while preserving styles and formulas', async () => {
    const dir = await tempDir()
    const file = join(dir, 'central.xlsx')
    const backups = join(dir, 'backups')
    await mkdir(backups, { recursive: true })
    await styledWorkbook(file)

    const result = await saveCentralSheet(
      file,
      {
        sheet: 'Учёт',
        cells: [
          { row: 2, col: 2, raw: '15' },
          { row: 3, col: 1, raw: '' }
        ],
        addedRows: [['A-200', '9', '=B5*2']],
        deletedRows: [4]
      },
      { backupsDir: backups, backupRetention: 5 }
    )

    expect(result.ok).toBe(true)
    expect(result.backupPath).toBeTruthy()
    const sheet = await readSheet(file)
    expect(sheet.getCell('B2').value).toBe(15)
    expect(sheet.getCell('B2').numFmt).toBe('#,##0.00')
    expect(sheet.getCell('B2').font?.color?.argb).toBe('FF1F4E79')
    expect(sheet.getCell('A3').value).toBeNull()
    expect(sheet.getCell('C2').value).toMatchObject({ formula: 'B2*2' })
    expect(sheet.getCell('C3').value).toMatchObject({ formula: 'B3*2' })
    expect(sheet.getCell('A4').value).toBe('A-200')
    expect(sheet.getCell('B4').value).toBe(9)
    expect(sheet.getCell('C4').value).toMatchObject({ formula: 'B5*2' })
    expect(sheet.getCell('A1').isMerged).toBe(true)
    expect(sheet.getCell('B1').master.address).toBe('A1')
    expect(sheet.getColumn(1).width).toBe(18)
    expect(sheet.getCell('A1').font?.bold).toBe(true)
  })

  it('saves central edits to xlsm and keeps vbaProject.bin, styles and untouched formulas', async () => {
    const dir = await tempDir()
    const xlsx = join(dir, 'central.xlsx')
    const xlsm = join(dir, 'central.xlsm')
    const backups = join(dir, 'backups')
    await mkdir(backups, { recursive: true })
    await styledWorkbook(xlsx)
    await makeMacroXlsm(xlsx, xlsm)

    const result = await saveCentralSheet(
      xlsm,
      {
        sheet: 'Учёт',
        cells: [{ row: 2, col: 1, raw: 'A-101' }],
        addedRows: [['A-300', '3', '=B5*2']],
        deletedRows: [4]
      },
      { backupsDir: backups, backupRetention: 5 }
    )

    expect(result.ok).toBe(true)
    expect(await zipHasVba(xlsm)).toBe(true)
    expect(await readCell(xlsm, 'Учёт', 'A2')).toBe('A-101')
    const sheet = await readSheet(xlsm)
    expect(sheet.getCell('C2').value).toMatchObject({ formula: 'B2*2' })
    expect(sheet.getCell('B2').numFmt).toBe('#,##0.00')
    expect(sheet.getCell('A4').value).toBe('A-300')
    expect(sheet.getColumn(2).width).toBe(24)
    expect(sheet.getCell('A1').fill).toMatchObject({ fgColor: { argb: 'FF0F766E' } })
  })

  it('returns a locked-file message without throwing when the workbook cannot be written', async () => {
    if (process.platform === 'win32') return
    const dir = await tempDir()
    const file = join(dir, 'central.xlsx')
    await styledWorkbook(file)
    await chmod(file, 0o444)
    const result = await saveCentralSheet(
      file,
      { sheet: 'Учёт', cells: [{ row: 2, col: 2, raw: '99' }], addedRows: [], deletedRows: [] },
      { backupsDir: join(dir, 'backups'), backupRetention: 3 }
    )
    await chmod(file, 0o644)
    expect(result.ok).toBe(false)
    expect(result.locked).toBe(true)
    expect(result.message).toBe(CENTRAL_LOCKED_MESSAGE)
    expect(await readCell(file, 'Учёт', 'B2')).toBe(10)
  })

  it('refuses to save a legacy .xls central workbook', async () => {
    const dir = await tempDir()
    const file = join(dir, 'central.xls')
    await writeFile(file, 'not-a-real-xls')
    const result = await saveCentralSheet(
      file,
      { sheet: 'Учёт', cells: [], addedRows: [], deletedRows: [] },
      { backupsDir: join(dir, 'backups'), backupRetention: 3 }
    )
    expect(result.ok).toBe(false)
    expect(result.message).toMatch(/\.xls/)
  })
})
