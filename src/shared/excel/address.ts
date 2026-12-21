const COL_RE = /^[A-Za-z]+$/
const CELL_RE = /^\$?([A-Za-z]+)\$?(\d+)$/
const RANGE_RE = /^\$?([A-Za-z]+)\$?(\d+):\$?([A-Za-z]+)\$?(\d+)$/
const COL_RANGE_RE = /^\$?([A-Za-z]+):\$?([A-Za-z]+)$/

export function colLettersToIndex(letters: string): number {
  const s = letters.trim().toUpperCase()
  if (!COL_RE.test(s)) {
    throw new Error(`Некорректная колонка: ${letters}`)
  }
  let n = 0
  for (let i = 0; i < s.length; i++) {
    n = n * 26 + (s.charCodeAt(i) - 64)
  }
  return n
}

export function colIndexToLetters(index: number): string {
  if (!Number.isInteger(index) || index < 1) {
    throw new Error(`Некорректный индекс колонки: ${index}`)
  }
  let n = index
  let out = ''
  while (n > 0) {
    const rem = (n - 1) % 26
    out = String.fromCharCode(65 + rem) + out
    n = Math.floor((n - 1) / 26)
  }
  return out
}

export function parseCellRef(ref: string): { col: number; row: number; address: string } {
  const m = CELL_RE.exec(ref.trim())
  if (!m) {
    throw new Error(`Некорректный адрес ячейки: ${ref}`)
  }
  const col = colLettersToIndex(m[1])
  const row = Number(m[2])
  return { col, row, address: `${colIndexToLetters(col)}${row}` }
}

export interface SheetCellRef {
  sheet?: string
  col: number
  row: number
  address: string
}

export function parseSheetCell(ref: string, defaultSheet?: string): SheetCellRef {
  const raw = ref.trim()
  const bang = splitSheetBang(raw)
  if (bang) {
    const cell = parseCellRef(bang.rest)
    return { sheet: bang.sheet, ...cell }
  }
  const cell = parseCellRef(raw)
  return { sheet: defaultSheet, ...cell }
}

export function splitSheetBang(ref: string): { sheet: string; rest: string } | null {
  const raw = ref.trim()
  if (raw.startsWith("'")) {
    const end = raw.indexOf("'!")
    if (end > 1) {
      return { sheet: raw.slice(1, end).replace(/''/g, "'"), rest: raw.slice(end + 2) }
    }
  }
  const idx = raw.lastIndexOf('!')
  if (idx > 0) {
    return { sheet: raw.slice(0, idx), rest: raw.slice(idx + 1) }
  }
  return null
}

export interface ParsedRange {
  startCol: number
  startRow: number
  endCol: number
  endRow: number
  wholeColumns: boolean
}

export function parseRange(range: string): ParsedRange {
  const raw = range.trim()
  const cellRange = RANGE_RE.exec(raw)
  if (cellRange) {
    const startCol = colLettersToIndex(cellRange[1])
    const startRow = Number(cellRange[2])
    const endCol = colLettersToIndex(cellRange[3])
    const endRow = Number(cellRange[4])
    return {
      startCol: Math.min(startCol, endCol),
      startRow: Math.min(startRow, endRow),
      endCol: Math.max(startCol, endCol),
      endRow: Math.max(startRow, endRow),
      wholeColumns: false
    }
  }
  const colRange = COL_RANGE_RE.exec(raw)
  if (colRange) {
    const startCol = colLettersToIndex(colRange[1])
    const endCol = colLettersToIndex(colRange[2])
    return {
      startCol: Math.min(startCol, endCol),
      startRow: 1,
      endCol: Math.max(startCol, endCol),
      endRow: Number.MAX_SAFE_INTEGER,
      wholeColumns: true
    }
  }
  if (COL_RE.test(raw)) {
    const col = colLettersToIndex(raw)
    return { startCol: col, startRow: 1, endCol: col, endRow: Number.MAX_SAFE_INTEGER, wholeColumns: true }
  }
  const cell = parseCellRef(raw)
  return {
    startCol: cell.col,
    startRow: cell.row,
    endCol: cell.col,
    endRow: cell.row,
    wholeColumns: false
  }
}

export function parseTargetStart(start: string): { col: number; row: number } {
  const raw = start.trim()
  if (/^\d+$/.test(raw)) {
    return { col: 1, row: Number(raw) }
  }
  if (COL_RE.test(raw)) {
    return { col: colLettersToIndex(raw), row: 1 }
  }
  const cell = parseCellRef(raw)
  return { col: cell.col, row: cell.row }
}

export function formatSheetCell(sheet: string, address: string): string {
  if (/[^A-Za-z0-9_]/.test(sheet)) {
    return `'${sheet.replace(/'/g, "''")}'!${address}`
  }
  return `${sheet}!${address}`
}

export function normalizeKey(value: unknown): string {
  if (value === null || value === undefined) return ''
  if (value instanceof Date) return value.toISOString()
  return String(value).trim()
}

export function valuesEqual(a: unknown, b: unknown): boolean {
  if (a === b) return true
  if (a == null && b == null) return true
  if (a instanceof Date && b instanceof Date) return a.getTime() === b.getTime()
  if (typeof a === 'number' && typeof b === 'number') return a === b
  return String(a ?? '') === String(b ?? '')
}

export function displayValue(value: unknown): string | number | boolean | null {
  if (value === null || value === undefined) return null
  if (value === '') return ''
  if (typeof value === 'string') return value === '[object Object]' ? null : value
  if (typeof value === 'number' || typeof value === 'boolean') return value
  if (value instanceof Date) return value.toISOString()
  if (typeof value === 'object' && value) {
    const obj = value as { result?: unknown; text?: string; richText?: Array<{ text: string }>; error?: string }
    if (obj.result !== undefined) return displayValue(obj.result)
    if (Array.isArray(obj.richText)) return obj.richText.map((p) => p.text).join('')
    if (typeof obj.text === 'string') return obj.text
    if (typeof obj.error === 'string') return obj.error
  }
  return null
}
