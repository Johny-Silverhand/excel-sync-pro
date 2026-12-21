import { mkdir } from 'node:fs/promises'
import { join } from 'node:path'
import { randomUUID } from 'node:crypto'
import ExcelJS from 'exceljs'
import type { AppState, SyncRule, TargetWorkbook } from '../types'
import { DEFAULT_SETTINGS } from '../types'
import { migrateState } from '../projects'

export interface DemoWorkspace {
  dir: string
  centralPath: string
  warehousePath: string
  summaryPath: string
  state: AppState
}

export async function createDemoWorkspace(baseDir: string): Promise<DemoWorkspace> {
  const dir = join(baseDir, 'demo')
  await mkdir(dir, { recursive: true })
  const centralPath = join(dir, 'Центральный_учёт.xlsx')
  const warehousePath = join(dir, 'Склад_остатки.xlsx')
  const summaryPath = join(dir, 'Сводка_руководителю.xlsx')

  await writeCentral(centralPath)
  await writeWarehouse(warehousePath)
  await writeSummary(summaryPath)

  const warehouse: TargetWorkbook = {
    id: randomUUID(),
    path: warehousePath,
    displayName: 'Склад — остатки',
    enabled: true,
    alias: 'warehouse'
  }
  const summary: TargetWorkbook = {
    id: randomUUID(),
    path: summaryPath,
    displayName: 'Сводка руководителю',
    enabled: true,
    alias: 'summary'
  }

  const rules: SyncRule[] = [
    {
      id: randomUUID(),
      name: 'Итоги → сводка (ячейки)',
      enabled: true,
      targetId: summary.id,
      mode: 'cell',
      cell: {
        mappings: [
          { source: 'Итоги!B3', target: 'Отчёт!C5' },
          { source: 'Итоги!B4', target: 'Отчёт!C6' },
          { source: 'Итоги!B5', target: 'Отчёт!C7' }
        ]
      }
    },
    {
      id: randomUUID(),
      name: 'Прайс в сводку (диапазон)',
      enabled: true,
      targetId: summary.id,
      mode: 'range',
      range: {
        sourceSheet: 'Учёт',
        targetSheet: 'Прайс',
        sourceRange: 'A2:D20',
        columnPairs: [
          { source: 'A', target: 'A' },
          { source: 'B', target: 'B' },
          { source: 'D', target: 'C' }
        ],
        targetStart: 'A2',
        filter: { column: 'C', op: 'gt', value: '0' },
        writeMode: 'overwrite'
      }
    },
    {
      id: randomUUID(),
      name: 'Остатки по артикулу (ключ)',
      enabled: true,
      targetId: warehouse.id,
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

  const state: AppState = migrateState({
    central: { path: centralPath },
    targets: [warehouse, summary],
    rules,
    settings: structuredClone(DEFAULT_SETTINGS),
    history: []
  })

  return { dir, centralPath, warehousePath, summaryPath, state }
}

async function writeCentral(path: string): Promise<void> {
  const wb = new ExcelJS.Workbook()
  wb.creator = 'ExcelSync Pro'
  const sheet = wb.addWorksheet('Учёт')
  sheet.columns = [
    { header: 'Артикул', key: 'sku', width: 14 },
    { header: 'Наименование', key: 'name', width: 28 },
    { header: 'Остаток', key: 'qty', width: 12 },
    { header: 'Цена', key: 'price', width: 12 },
    { header: 'Сумма', key: 'sum', width: 14 }
  ]
  const rows = [
    ['A-100', 'Кабель ВВГ 3×2.5', 42, 86.5],
    ['A-110', 'Автомат 16А', 18, 240],
    ['A-120', 'Розетка двойная', 0, 175],
    ['A-130', 'Светильник LED 36Вт', 11, 1290],
    ['A-140', 'Гофра 20 мм', 75, 18.4]
  ]
  rows.forEach((r, i) => {
    const row = sheet.addRow(r)
    const excelRow = i + 2
    row.getCell(5).value = { formula: `C${excelRow}*D${excelRow}`, result: Number(r[2]) * Number(r[3]) }
    row.getCell(4).numFmt = '#,##0.00'
    row.getCell(5).numFmt = '#,##0.00'
  })
  styleHeader(sheet)

  const totals = wb.addWorksheet('Итоги')
  totals.getCell('A1').value = 'Показатель'
  totals.getCell('B1').value = 'Значение'
  totals.getCell('A3').value = 'Позиций'
  totals.getCell('B3').value = { formula: 'COUNTA(Учёт!A2:A20)', result: 5 }
  totals.getCell('A4').value = 'Суммарный остаток'
  totals.getCell('B4').value = { formula: 'SUM(Учёт!C2:C20)', result: 146 }
  totals.getCell('A5').value = 'Стоимость склада'
  totals.getCell('B5').value = { formula: 'SUM(Учёт!E2:E20)', result: 42 * 86.5 + 18 * 240 + 0 * 175 + 11 * 1290 + 75 * 18.4 }
  totals.getCell('B5').numFmt = '#,##0.00'
  totals.getColumn(1).width = 24
  totals.getColumn(2).width = 16
  styleHeader(totals)
  await wb.xlsx.writeFile(path)
}

async function writeWarehouse(path: string): Promise<void> {
  const wb = new ExcelJS.Workbook()
  const sheet = wb.addWorksheet('Остатки')
  sheet.columns = [
    { header: 'Артикул', key: 'sku', width: 14 },
    { header: 'Наименование', key: 'name', width: 28 },
    { header: 'Количество', key: 'qty', width: 14 },
    { header: 'Склад', key: 'wh', width: 16 }
  ]
  sheet.addRow(['A-100', 'Кабель ВВГ 3×2.5', 10, 'Основной'])
  sheet.addRow(['A-110', 'Автомат 16А', 4, 'Основной'])
  sheet.addRow(['A-130', 'Светильник LED 36Вт', 2, 'Основной'])
  sheet.getColumn(3).eachCell((cell, row) => {
    if (row > 1) {
      cell.font = { name: 'Calibri', size: 11, color: { argb: 'FF1F4E79' } }
      cell.border = {
        top: { style: 'thin', color: { argb: 'FFBDD7EE' } },
        left: { style: 'thin', color: { argb: 'FFBDD7EE' } },
        bottom: { style: 'thin', color: { argb: 'FFBDD7EE' } },
        right: { style: 'thin', color: { argb: 'FFBDD7EE' } }
      }
    }
  })
  styleHeader(sheet)
  await wb.xlsx.writeFile(path)
}

async function writeSummary(path: string): Promise<void> {
  const wb = new ExcelJS.Workbook()
  const report = wb.addWorksheet('Отчёт')
  report.getCell('B2').value = 'Сводка для руководителя'
  report.getCell('B2').font = { name: 'Calibri', size: 16, bold: true, color: { argb: 'FF0F172A' } }
  report.getCell('B5').value = 'Позиций на складе'
  report.getCell('C5').value = 0
  report.getCell('B6').value = 'Суммарный остаток'
  report.getCell('C6').value = 0
  report.getCell('B7').value = 'Стоимость склада'
  report.getCell('C7').value = 0
  report.getCell('C7').numFmt = '#,##0.00'
  report.getCell('C5').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF2CC' } }
  report.getCell('C6').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF2CC' } }
  report.getCell('C7').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF2CC' } }
  report.getCell('D5').value = { formula: 'C5', result: 0 }
  report.getColumn(2).width = 26
  report.getColumn(3).width = 16

  const price = wb.addWorksheet('Прайс')
  price.columns = [
    { header: 'Артикул', key: 'sku', width: 14 },
    { header: 'Наименование', key: 'name', width: 28 },
    { header: 'Цена', key: 'price', width: 12 }
  ]
  styleHeader(price)
  await wb.xlsx.writeFile(path)
}

function styleHeader(sheet: ExcelJS.Worksheet): void {
  const row = sheet.getRow(1)
  row.font = { name: 'Calibri', bold: true, color: { argb: 'FFFFFFFF' } }
  row.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F766E' } }
  row.alignment = { vertical: 'middle' }
  row.height = 20
}
