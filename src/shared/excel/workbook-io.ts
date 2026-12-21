import ExcelJS from 'exceljs'
import * as XLSX from 'xlsx'
import { isLegacyXls, isMacroWorkbook, isWritableWorkbook } from './formats'
import { loadCachedValues, sheetJsEvaluatedValue, type CachedSheetMap } from './values'
import { restoreMacros, snapshotMacros, type MacroSnapshot } from './xlsm'
import { MACRO_STRIP_WARNING } from './formats'

export interface LoadedWorkbook {
  path: string
  wb: ExcelJS.Workbook
  cached: CachedSheetMap
  readOnlySource: boolean
}

export async function loadWorkbook(filePath: string): Promise<LoadedWorkbook> {
  if (isLegacyXls(filePath)) {
    return loadLegacyXls(filePath)
  }
  const wb = new ExcelJS.Workbook()
  await wb.xlsx.readFile(filePath)
  return {
    path: filePath,
    wb,
    cached: loadCachedValues(filePath),
    readOnlySource: false
  }
}

export async function writeWorkbook(
  filePath: string,
  wb: ExcelJS.Workbook
): Promise<{ warnings: string[] }> {
  if (!isWritableWorkbook(filePath)) {
    throw new Error(
      'Запись в устаревший формат .xls не поддерживается. Сохраните целевую книгу как .xlsx или .xlsm в Microsoft Excel.'
    )
  }

  const warnings: string[] = []
  let snapshot: MacroSnapshot = { hadMacros: false }
  if (isMacroWorkbook(filePath)) {
    snapshot = await snapshotMacros(filePath)
  }

  await wb.xlsx.writeFile(filePath)

  if (snapshot.hadMacros) {
    const preserved = await restoreMacros(filePath, snapshot)
    if (!preserved) {
      warnings.push(MACRO_STRIP_WARNING)
    }
  }

  return { warnings }
}

export function findWorksheet(wb: ExcelJS.Workbook, name: string): ExcelJS.Worksheet | undefined {
  const exact = wb.getWorksheet(name)
  if (exact) return exact
  const trimmed = name.trim()
  const byTrim = wb.worksheets.find((ws) => ws.name === trimmed)
  if (byTrim) return byTrim
  const lower = trimmed.toLocaleLowerCase('ru-RU')
  return wb.worksheets.find((ws) => ws.name.toLocaleLowerCase('ru-RU') === lower)
}

export function resolveMasterCell(sheet: ExcelJS.Worksheet, address: string): ExcelJS.Cell {
  const cell = sheet.getCell(address)
  if (cell.isMerged && cell.master) {
    return cell.master
  }
  return cell
}

async function loadLegacyXls(filePath: string): Promise<LoadedWorkbook> {
  const parsed = XLSX.readFile(filePath, {
    cellFormula: true,
    cellDates: true,
    raw: true,
    WTF: false
  })
  const wb = new ExcelJS.Workbook()
  const cached: CachedSheetMap = new Map()

  for (const name of parsed.SheetNames) {
    const sheet = parsed.Sheets[name]
    const ws = wb.addWorksheet(name)
    const cellMap = new Map<string, unknown>()
    cached.set(name, cellMap)
    if (!sheet) continue

    const ref = sheet['!ref']
    if (ref) {
      const range = XLSX.utils.decode_range(ref)
      for (let r = range.s.r; r <= range.e.r; r++) {
        for (let c = range.s.c; c <= range.e.c; c++) {
          const addr = XLSX.utils.encode_cell({ r, c })
          const cell = sheet[addr] as XLSX.CellObject | undefined
          if (!cell) continue
          const value = sheetJsEvaluatedValue(cell)
          if (value !== undefined) {
            ws.getCell(r + 1, c + 1).value = value as ExcelJS.CellValue
            cellMap.set(addr.toUpperCase(), value)
          }
        }
      }
    }

    const merges = sheet['!merges'] ?? []
    for (const merge of merges) {
      const start = XLSX.utils.encode_cell(merge.s)
      const end = XLSX.utils.encode_cell(merge.e)
      try {
        ws.mergeCells(`${start}:${end}`)
      } catch {
        // Ignore invalid merge metadata from legacy files.
      }
    }

    const cols = sheet['!cols']
    if (cols) {
      cols.forEach((col, idx) => {
        if (col?.wch) ws.getColumn(idx + 1).width = col.wch
      })
    }
  }

  return { path: filePath, wb, cached, readOnlySource: true }
}
