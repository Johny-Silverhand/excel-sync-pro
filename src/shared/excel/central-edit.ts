import ExcelJS from 'exceljs'
import { colIndexToLetters } from './address'
import { createBackup } from './backup'
import { isLegacyXls, isWritableWorkbook } from './formats'
import { assertWritableWorkbook, isLockedError } from './lock'
import { applyStyle, cloneStyle, extractEvaluatedValue, toScalar } from './values'
import { findWorksheet, loadWorkbook, resolveMasterCell, writeWorkbook } from './workbook-io'
import type { CentralSaveRequest, CentralSaveResult, CentralSheetView } from '../types'

export const CENTRAL_LOCKED_MESSAGE =
  'Файл открыт в Microsoft Excel. Закройте книгу или сохраните её в Excel и нажмите «Сохранить» ещё раз. Несохранённые правки в приложении не потеряны.'

export async function loadCentralSheet(
  filePath: string,
  sheetName: string,
  maxRows = 200,
  maxCols = 30
): Promise<CentralSheetView> {
  const loaded = await loadWorkbook(filePath)
  const ws = findWorksheet(loaded.wb, sheetName)
  if (!ws) throw new Error(`Лист «${sheetName}» не найден`)
  const cached = loaded.cached.get(ws.name)
  const rowCount = Math.max(ws.actualRowCount || ws.rowCount || 1, 1)
  const colCount = Math.max(ws.actualColumnCount || ws.columnCount || 1, 1)
  const loadedRows = Math.min(rowCount, Math.max(1, maxRows))
  const loadedCols = Math.min(Math.max(colCount, 1), Math.max(1, maxCols))
  const headers = Array.from({ length: loadedCols }, (_, i) => colIndexToLetters(i + 1))
  const displayRows: CentralSheetView['displayRows'] = []
  const rawRows: string[][] = []

  for (let r = 1; r <= loadedRows; r++) {
    const displayRow: Array<string | number | boolean | null> = []
    const rawRow: string[] = []
    for (let c = 1; c <= loadedCols; c++) {
      const cell = resolveMasterCell(ws, `${colIndexToLetters(c)}${r}`)
      const evaluated = extractEvaluatedValue(cell, cached)
      displayRow.push(serializeDisplay(evaluated))
      rawRow.push(readRawCell(cell, evaluated))
    }
    displayRows.push(displayRow)
    rawRows.push(rawRow)
  }

  return {
    sheet: ws.name,
    headers,
    displayRows,
    rawRows,
    rowCount,
    colCount,
    loadedRows,
    loadedCols
  }
}

export async function saveCentralSheet(
  filePath: string,
  request: CentralSaveRequest,
  options: { backupsDir: string; backupRetention: number }
): Promise<CentralSaveResult> {
  if (isLegacyXls(filePath) || !isWritableWorkbook(filePath)) {
    return {
      ok: false,
      message:
        'Центральную книгу .xls нельзя сохранить из приложения. Откройте её в Excel и сохраните как .xlsx или .xlsm.',
      warnings: []
    }
  }

  try {
    await assertWritableWorkbook(filePath)
  } catch (err) {
    if (isLockedError(err)) {
      return { ok: false, locked: true, message: CENTRAL_LOCKED_MESSAGE, warnings: [] }
    }
    throw err
  }

  const backup = await createBackup(filePath, 'central', options.backupsDir, options.backupRetention)
  const loaded = await loadWorkbook(filePath)
  const ws = findWorksheet(loaded.wb, request.sheet)
  if (!ws) {
    return { ok: false, message: `Лист «${request.sheet}» не найден`, warnings: [] }
  }

  const deleted = new Set(request.deletedRows.filter((row) => row >= 1))
  for (const cell of request.cells) {
    if (deleted.has(cell.row)) continue
    writeRawCell(ws, cell.row, cell.col, cell.raw)
  }

  const rowsToDelete = [...deleted].sort((a, b) => b - a)
  for (const row of rowsToDelete) {
    ws.spliceRows(row, 1)
  }

  const colCount = Math.max(
    ws.actualColumnCount || ws.columnCount || 1,
    ...request.addedRows.map((row) => row.length),
    1
  )
  for (const added of request.addedRows) {
    const nextRow = Math.max(ws.actualRowCount || ws.rowCount || 0, 0) + 1
    const sourceRow = Math.max(1, nextRow - 1)
    for (let c = 1; c <= colCount; c++) {
      const dest = ws.getCell(nextRow, c)
      const src = ws.getCell(sourceRow, c)
      applyStyle(dest, cloneStyle(src))
      writeRawCell(ws, nextRow, c, added[c - 1] ?? '')
    }
    const sourceHeight = ws.getRow(sourceRow).height
    if (sourceHeight) ws.getRow(nextRow).height = sourceHeight
  }

  try {
    const written = await writeWorkbook(filePath, loaded.wb)
    return {
      ok: true,
      message: 'Центральная таблица сохранена.',
      warnings: written.warnings,
      backupPath: backup.backupPath
    }
  } catch (err) {
    if (isLockedError(err)) {
      return { ok: false, locked: true, message: CENTRAL_LOCKED_MESSAGE, warnings: [] }
    }
    throw err
  }
}

export function parseCentralInput(raw: string): ExcelJS.CellValue {
  if (raw === '') return null
  if (raw.startsWith('=')) return { formula: raw.slice(1) }
  const trimmed = raw.trim()
  const normalized = trimmed.replace(',', '.')
  if (/^-?(?:0|[1-9]\d*)(?:\.\d+)?$/.test(normalized)) return Number(normalized)
  return raw
}

function writeRawCell(ws: ExcelJS.Worksheet, row: number, col: number, raw: string): void {
  const address = `${colIndexToLetters(col)}${row}`
  const cell = resolveMasterCell(ws, address)
  const style = cloneStyle(cell)
  const mergesBefore = ws.model.merges ? [...ws.model.merges] : []
  cell.value = parseCentralInput(raw)
  applyStyle(cell, style)
  if (mergesBefore.length && (!ws.model.merges || ws.model.merges.length < mergesBefore.length)) {
    for (const merge of mergesBefore) {
      try {
        ws.mergeCells(merge)
      } catch {
        // Merge already present.
      }
    }
  }
}

function readRawCell(cell: ExcelJS.Cell, evaluated: unknown): string {
  const value = cell.value
  if (value && typeof value === 'object') {
    const obj = value as { formula?: string; sharedFormula?: string }
    if (obj.formula) return `=${obj.formula}`
    if (obj.sharedFormula && cell.formula) return `=${cell.formula}`
  }
  if (evaluated === null || evaluated === undefined) return ''
  if (evaluated instanceof Date) return evaluated.toISOString()
  return String(evaluated)
}

function serializeDisplay(value: unknown): string | number | boolean | null {
  if (value instanceof Date) return value.toLocaleString('ru-RU')
  return toScalar(value)
}
