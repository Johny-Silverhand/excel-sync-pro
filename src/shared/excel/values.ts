import ExcelJS from 'exceljs'
import * as XLSX from 'xlsx'

export type CachedSheetMap = Map<string, Map<string, unknown>>
export type ScalarValue = string | number | boolean | null

export function loadCachedValues(filePath: string): CachedSheetMap {
  const map: CachedSheetMap = new Map()
  try {
    const wb = XLSX.readFile(filePath, { cellFormula: true, cellDates: true, raw: true, WTF: false })
    for (const name of wb.SheetNames) {
      const sheet = wb.Sheets[name]
      const cells = new Map<string, unknown>()
      if (!sheet) {
        map.set(name, cells)
        continue
      }
      for (const addr of Object.keys(sheet)) {
        if (addr.startsWith('!')) continue
        const cell = sheet[addr] as XLSX.CellObject | undefined
        if (!cell) continue
        const evaluated = sheetJsEvaluatedValue(cell)
        if (evaluated !== undefined) cells.set(addr.toUpperCase(), evaluated)
      }
      map.set(name, cells)
    }
  } catch {
    // Cached values are a fallback; exceljs results still apply.
  }
  return map
}

export function sheetJsEvaluatedValue(cell: XLSX.CellObject): unknown {
  if (cell.t === 'e') return cell.w ?? cell.v ?? null
  if (cell.t === 'b') return Boolean(cell.v)
  if (cell.t === 'd' && cell.v instanceof Date) return cell.v
  if (cell.v !== undefined) return cell.v
  if (cell.w !== undefined) return cell.w
  return undefined
}

export function extractEvaluatedValue(cell: ExcelJS.Cell, cached?: Map<string, unknown>): unknown {
  const raw = cell.value
  if (raw === null || raw === undefined) {
    return sanitizeEvaluated(cached?.get(normalizeAddr(cell.address)) ?? null)
  }

  if (typeof raw === 'object') {
    const obj = raw as ExcelJS.CellFormulaValue &
      ExcelJS.CellSharedFormulaValue &
      ExcelJS.CellHyperlinkValue &
      ExcelJS.CellRichTextValue &
      ExcelJS.CellErrorValue & { result?: unknown }

    if ('formula' in obj || 'sharedFormula' in obj) {
      if (obj.result !== undefined && obj.result !== null) {
        return sanitizeEvaluated(unwrapResult(obj.result))
      }
      const fallback = cached?.get(normalizeAddr(cell.address))
      if (fallback !== undefined) return sanitizeEvaluated(fallback)
      return null
    }

    const loose = raw as { richText?: Array<{ text: string }>; text?: string; hyperlink?: string; error?: string }
    if (Array.isArray(loose.richText)) {
      return loose.richText.map((p) => p.text).join('')
    }
    if (typeof loose.text === 'string' && loose.hyperlink) {
      return loose.text
    }
    if (typeof loose.error === 'string') {
      return loose.error
    }
    if (raw instanceof Date) return raw
  }

  return sanitizeEvaluated(raw)
}

export function sanitizeEvaluated(value: unknown): unknown {
  if (value === undefined) return null
  if (value === null) return null
  if (typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean') return value
  if (value instanceof Date) return value
  if (typeof value === 'object') {
    const obj = value as { result?: unknown; text?: string; richText?: Array<{ text: string }>; error?: string; formula?: string }
    if (obj.result !== undefined) return sanitizeEvaluated(obj.result)
    if (Array.isArray(obj.richText)) return obj.richText.map((p) => p.text).join('')
    if (typeof obj.text === 'string') return obj.text
    if (typeof obj.error === 'string') return obj.error
    if (typeof obj.formula === 'string') return null
  }
  return null
}

export function toScalar(value: unknown): ScalarValue {
  const clean = sanitizeEvaluated(value)
  if (clean === null || clean === undefined || clean === '') return clean === '' ? '' : null
  if (typeof clean === 'string' || typeof clean === 'number' || typeof clean === 'boolean') return clean
  if (clean instanceof Date) return clean.toISOString()
  return null
}

export function valueKindOf(value: unknown): 'date' | 'number' | 'boolean' | 'string' | 'empty' {
  const clean = sanitizeEvaluated(value)
  if (clean === null || clean === undefined || clean === '') return 'empty'
  if (clean instanceof Date) return 'date'
  if (typeof clean === 'number') return 'number'
  if (typeof clean === 'boolean') return 'boolean'
  return 'string'
}

function unwrapResult(result: unknown): unknown {
  if (result && typeof result === 'object' && 'error' in (result as { error?: string })) {
    return (result as { error: string }).error
  }
  if (result instanceof Date) return result
  return result
}

export function toWritableValue(value: unknown, kind?: string): ExcelJS.CellValue {
  if (value === undefined || value === null) return null
  if (kind === 'date' && typeof value === 'string') {
    const date = new Date(value)
    if (!Number.isNaN(date.getTime())) return date
  }
  if (typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean') {
    if (value === '[object Object]') return null
    return value
  }
  if (value instanceof Date) return value
  const clean = sanitizeEvaluated(value)
  if (clean === null || clean === undefined) return null
  if (typeof clean === 'string' || typeof clean === 'number' || typeof clean === 'boolean') return clean
  if (clean instanceof Date) return clean
  return null
}

export function cloneStyle(cell: ExcelJS.Cell): Partial<ExcelJS.Style> {
  return {
    numFmt: cell.numFmt,
    font: cell.font ? structuredClone(cell.font) : undefined,
    alignment: cell.alignment ? structuredClone(cell.alignment) : undefined,
    border: cell.border ? structuredClone(cell.border) : undefined,
    fill: cell.fill ? structuredClone(cell.fill) : undefined,
    protection: cell.protection ? structuredClone(cell.protection) : undefined
  }
}

export function applyStyle(cell: ExcelJS.Cell, style: Partial<ExcelJS.Style>): void {
  if (style.numFmt) cell.numFmt = style.numFmt
  if (style.font) cell.font = style.font
  if (style.alignment) cell.alignment = style.alignment
  if (style.border) cell.border = style.border
  if (style.fill) cell.fill = style.fill
  if (style.protection) cell.protection = style.protection
}

function normalizeAddr(address: string): string {
  return address.replace(/\$/g, '').toUpperCase()
}
