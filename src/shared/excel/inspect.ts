import { stat } from 'node:fs/promises'
import { basename } from 'node:path'
import type { SheetPreview, WorkbookMeta } from '../types'
import { colIndexToLetters } from './address'
import { isLegacyXls, isMacroWorkbook } from './formats'
import { extractEvaluatedValue, toScalar } from './values'
import { findWorksheet, loadWorkbook } from './workbook-io'
import { workbookHasMacros } from './xlsm'

export async function inspectWorkbook(filePath: string): Promise<WorkbookMeta> {
  const info = await stat(filePath)
  const loaded = await loadWorkbook(filePath)
  const hasMacros = isMacroWorkbook(filePath) ? await workbookHasMacros(filePath) : false
  return {
    path: filePath,
    name: basename(filePath),
    lastModified: info.mtime.toISOString(),
    size: info.size,
    format: isLegacyXls(filePath) ? 'xls' : isMacroWorkbook(filePath) ? 'xlsm' : 'xlsx',
    hasMacros,
    sheets: loaded.wb.worksheets.map((ws) => ({
      name: ws.name,
      rowCount: ws.actualRowCount || ws.rowCount || 0,
      colCount: ws.actualColumnCount || ws.columnCount || 0
    }))
  }
}

export async function previewSheet(
  filePath: string,
  sheetName: string,
  maxRows = 200,
  maxCols = 30
): Promise<SheetPreview> {
  const loaded = await loadWorkbook(filePath)
  const ws = findWorksheet(loaded.wb, sheetName)
  if (!ws) {
    throw new Error(`Лист «${sheetName}» не найден`)
  }
  const cached = loaded.cached.get(ws.name)
  const rowCount = Math.min(Math.max(ws.actualRowCount || ws.rowCount || 1, 1), maxRows)
  const colCount = Math.min(Math.max(ws.actualColumnCount || ws.columnCount || 1, 1), maxCols)
  const headers = Array.from({ length: colCount }, (_, i) => colIndexToLetters(i + 1))
  const rows: SheetPreview['rows'] = []
  for (let r = 1; r <= rowCount; r++) {
    const row: Array<string | number | boolean | null> = []
    for (let c = 1; c <= colCount; c++) {
      const cell = ws.getCell(r, c)
      const master = cell.isMerged && cell.master ? cell.master : cell
      const value = extractEvaluatedValue(master, cached)
      row.push(serializePreview(value))
    }
    rows.push(row)
  }
  return {
    sheet: ws.name,
    headers,
    rows,
    startRow: 1,
    startCol: 1,
    rowCount: ws.actualRowCount || ws.rowCount || 0,
    colCount: ws.actualColumnCount || ws.columnCount || 0
  }
}

function serializePreview(value: unknown): string | number | boolean | null {
  if (value instanceof Date) return value.toLocaleString('ru-RU')
  const scalar = toScalar(value)
  return scalar
}
