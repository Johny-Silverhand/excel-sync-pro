import ExcelJS from 'exceljs'
import { randomUUID } from 'node:crypto'
import type {
  AppState,
  DryRunResult,
  PlannedWrite,
  RowFilter,
  SyncRequest,
  SyncResult,
  SyncRule,
  TargetWorkbook
} from '../types'
import {
  colIndexToLetters,
  colLettersToIndex,
  displayValue,
  normalizeKey,
  parseRange,
  parseSheetCell,
  parseTargetStart,
  valuesEqual
} from './address'
import { createBackup } from './backup'
import { inspectWorkbook } from './inspect'
import { isMacroWorkbook, isWritableWorkbook, MACRO_STRIP_WARNING } from './formats'
import { assertWritableWorkbook, isLockedError, lockedMessage } from './lock'
import {
  applyStyle,
  cloneStyle,
  extractEvaluatedValue,
  toScalar,
  toWritableValue,
  valueKindOf,
  type CachedSheetMap
} from './values'
import { findWorksheet, loadWorkbook, resolveMasterCell, writeWorkbook } from './workbook-io'
import { workbookHasMacros } from './xlsm'

interface LoadedBook {
  path: string
  wb: ExcelJS.Workbook
  cached: CachedSheetMap
}

export interface EngineOptions {
  backupsDir: string
  backupRetention: number
}

export async function dryRunSync(state: AppState, request: SyncRequest = {}): Promise<DryRunResult> {
  const result: DryRunResult = { writes: [], skipped: [], errors: [], warnings: [] }
  if (!state.central?.path) {
    result.errors.push({ message: 'Сначала выберите центральную таблицу.' })
    return result
  }

  let source: LoadedBook
  try {
    source = await loadBook(state.central.path)
  } catch (err) {
    result.errors.push({ message: `Не удалось открыть центральную таблицу: ${errorMessage(err)}` })
    return result
  }

  const rules = selectRules(state, request)
  const targetCache = new Map<string, LoadedBook>()

  for (const rule of rules) {
    const target = state.targets.find((t) => t.id === rule.targetId)
    if (!target) {
      result.errors.push({ ruleId: rule.id, message: `Правило «${rule.name}»: целевая таблица не найдена.` })
      continue
    }
    if (!target.enabled) {
      result.skipped.push({ ruleId: rule.id, reason: `Таблица «${target.displayName}» отключена.` })
      continue
    }
    try {
      if (!isWritableWorkbook(target.path)) {
        throw new Error(
          `Таблица «${target.displayName}» в формате .xls. Сохраните её как .xlsx или .xlsm, чтобы ExcelSync Pro мог записывать изменения.`
        )
      }
      if (isMacroWorkbook(target.path) && (await workbookHasMacros(target.path))) {
        if (!result.warnings.includes(MACRO_STRIP_WARNING)) result.warnings.push(MACRO_STRIP_WARNING)
      }
      let book = targetCache.get(target.path)
      if (!book) {
        book = await loadBook(target.path)
        targetCache.set(target.path, book)
      }
      const writes = planRule(rule, source, book, target)
      result.writes.push(...writes)
    } catch (err) {
      result.errors.push({
        ruleId: rule.id,
        targetId: target.id,
        message: `Правило «${rule.name}»: ${errorMessage(err)}`
      })
    }
  }

  return result
}

export async function applySync(
  state: AppState,
  request: SyncRequest,
  options: EngineOptions
): Promise<SyncResult> {
  const preview = await dryRunSync(state, request)
  if (request.dryRun) {
    return {
      ok: preview.errors.length === 0,
      dryRun: true,
      writes: preview.writes,
      applied: 0,
      errors: preview.errors.map((e) => e.message),
      warnings: preview.warnings
    }
  }

  const errors = preview.errors.map((e) => e.message)
  const warnings = [...preview.warnings]
  const writesByPath = groupWrites(preview.writes)
  let applied = 0
  let locked = false
  const backups = []

  for (const [targetPath, writes] of writesByPath) {
    const target = state.targets.find((t) => t.path === targetPath)
    try {
      await assertWritableWorkbook(targetPath)
      if (target) {
        backups.push(await createBackup(targetPath, target.id, options.backupsDir, options.backupRetention))
      }
      const book = await loadBook(targetPath)
      for (const write of writes) {
        writeCell(book.wb, write.sheet, write.address, write.newValue, write.valueKind)
        applied++
      }
      const written = await writeWorkbook(targetPath, book.wb)
      warnings.push(...written.warnings.filter((w) => !warnings.includes(w)))
    } catch (err) {
      if (isLockedError(err)) {
        locked = true
        errors.push(lockedMessage(targetPath))
      } else {
        errors.push(errorMessage(err))
      }
    }
  }

  const log = {
    id: randomUUID(),
    at: new Date().toISOString(),
    trigger: request.trigger ?? 'manual',
    ok: errors.length === 0,
    message:
      errors.length === 0
        ? `Синхронизация завершена: записано ячеек — ${applied}.`
        : `Синхронизация завершена с ошибками. Записано ячеек — ${applied}.`,
    writesApplied: applied,
    backups,
    errors,
    warnings
  }

  return {
    ok: errors.length === 0,
    dryRun: false,
    writes: preview.writes,
    applied,
    errors,
    warnings,
    locked,
    log
  }
}

export async function applyRemoteWrites(
  targetPath: string,
  writes: Array<{
    sheet: string
    address: string
    newValue: string | number | boolean | null
    valueKind?: PlannedWrite['valueKind']
  }>,
  options: EngineOptions & { targetId: string }
): Promise<{ applied: number; backupPath: string; warnings: string[] }> {
  await assertWritableWorkbook(targetPath)
  const backup = await createBackup(targetPath, options.targetId, options.backupsDir, options.backupRetention)
  const book = await loadBook(targetPath)
  let applied = 0
  for (const write of writes) {
    writeCell(book.wb, write.sheet, write.address, write.newValue, write.valueKind)
    applied++
  }
  const written = await writeWorkbook(targetPath, book.wb)
  return { applied, backupPath: backup.backupPath, warnings: written.warnings }
}

function selectRules(state: AppState, request: SyncRequest): SyncRule[] {
  return state.rules.filter((rule) => {
    if (!rule.enabled) return false
    if (request.ruleIds && !request.ruleIds.includes(rule.id)) return false
    if (request.targetIds && !request.targetIds.includes(rule.targetId)) return false
    return true
  })
}

async function loadBook(path: string): Promise<LoadedBook> {
  const loaded = await loadWorkbook(path)
  return { path, wb: loaded.wb, cached: loaded.cached }
}

function planRule(rule: SyncRule, source: LoadedBook, target: LoadedBook, targetMeta: TargetWorkbook): PlannedWrite[] {
  if (rule.mode === 'cell') return planCellRule(rule, source, target, targetMeta)
  if (rule.mode === 'range') return planRangeRule(rule, source, target, targetMeta)
  if (rule.mode === 'key_sync') return planKeySyncRule(rule, source, target, targetMeta)
  throw new Error('Неизвестный режим синхронизации')
}

function planCellRule(
  rule: SyncRule,
  source: LoadedBook,
  target: LoadedBook,
  targetMeta: TargetWorkbook
): PlannedWrite[] {
  const mappings = rule.cell?.mappings ?? []
  if (mappings.length === 0) throw new Error('Добавьте хотя бы одну пару ячеек.')
  const writes: PlannedWrite[] = []
  for (const mapping of mappings) {
    const src = parseSheetCell(mapping.source)
    const dst = parseSheetCell(mapping.target)
    if (!src.sheet) throw new Error(`Укажите лист источника: ${mapping.source}`)
    if (!dst.sheet) throw new Error(`Укажите лист назначения: ${mapping.target}`)
    const srcSheet = requireSheet(source.wb, src.sheet)
    const dstSheet = requireSheet(target.wb, dst.sheet)
    const master = resolveMasterCell(dstSheet, dst.address)
    const rawNew = readValue(source, srcSheet, src.row, src.col)
    const rawOld = readMasterValue(target, dstSheet, master)
    const newValue = displayValue(rawNew)
    const oldValue = displayValue(rawOld)
    if (valuesEqual(oldValue, newValue)) continue
    writes.push(
      makeWrite(rule, targetMeta, dstSheet.name, master.address, oldValue, newValue, 'update', Number(master.row), valueKindOf(rawNew))
    )
  }
  return writes
}

function planRangeRule(
  rule: SyncRule,
  source: LoadedBook,
  target: LoadedBook,
  targetMeta: TargetWorkbook
): PlannedWrite[] {
  const cfg = rule.range
  if (!cfg) throw new Error('Не заданы параметры диапазона.')
  const srcSheet = requireSheet(source.wb, cfg.sourceSheet)
  const dstSheet = requireSheet(target.wb, cfg.targetSheet)
  const pairs = resolveColumnPairs(cfg.columnPairs, cfg.sourceRange)
  if (pairs.length === 0) throw new Error('Укажите диапазон или пары колонок.')

  const sourceRows = collectSourceRows(source, srcSheet, cfg.sourceRange, pairs, cfg.filter)
  const start = parseTargetStart(cfg.targetStart || 'A2')
  const writes: PlannedWrite[] = []

  if (cfg.writeMode === 'append') {
    let row = Math.max(lastUsedRow(dstSheet) + 1, start.row)
    for (const srcRow of sourceRows) {
      for (const pair of pairs) {
        const dstCol = pair.targetCol || start.col + pair.offset
        const address = `${colIndexToLetters(dstCol)}${row}`
        pushValueWrite(writes, rule, targetMeta, source, target, srcSheet, dstSheet, srcRow, pair.sourceCol, address, 'append', row)
      }
      row++
    }
    return writes
  }

  sourceRows.forEach((srcRow, index) => {
    const dstRow = start.row + index
    for (const pair of pairs) {
      const dstCol = pair.targetCol || start.col + pair.offset
      const address = `${colIndexToLetters(dstCol)}${dstRow}`
      pushValueWrite(writes, rule, targetMeta, source, target, srcSheet, dstSheet, srcRow, pair.sourceCol, address, 'update', dstRow)
    }
  })
  return writes
}

function planKeySyncRule(
  rule: SyncRule,
  source: LoadedBook,
  target: LoadedBook,
  targetMeta: TargetWorkbook
): PlannedWrite[] {
  const cfg = rule.keySync
  if (!cfg) throw new Error('Не заданы параметры синхронизации по ключу.')
  const srcSheet = requireSheet(source.wb, cfg.sourceSheet)
  const dstSheet = requireSheet(target.wb, cfg.targetSheet)
  const srcKeyCol = colLettersToIndex(cfg.sourceKeyColumn)
  const dstKeyCol = colLettersToIndex(cfg.targetKeyColumn)
  const srcHeader = cfg.sourceHeaderRow || 1
  const dstHeader = cfg.targetHeaderRow || 1
  const mappings = cfg.columnMappings.map((p) => ({
    sourceCol: colLettersToIndex(p.source),
    targetCol: colLettersToIndex(p.target)
  }))
  if (mappings.length === 0) throw new Error('Укажите колонки для обновления.')

  const targetIndex = new Map<string, number>()
  const dstLast = Math.max(dstSheet.actualRowCount || dstSheet.rowCount || dstHeader, dstHeader)
  for (let r = dstHeader + 1; r <= dstLast; r++) {
    const key = normalizeKey(readValue(target, dstSheet, r, dstKeyCol))
    if (key && !targetIndex.has(key)) targetIndex.set(key, r)
  }

  const writes: PlannedWrite[] = []
  const srcLast = Math.max(srcSheet.actualRowCount || srcSheet.rowCount || srcHeader, srcHeader)
  let appendRow = dstLast + 1

  for (let r = srcHeader + 1; r <= srcLast; r++) {
    const rawKey = readValue(source, srcSheet, r, srcKeyCol)
    const key = normalizeKey(rawKey)
    if (!key) continue
    const existing = targetIndex.get(key)
    if (existing) {
      for (const map of mappings) {
        const address = `${colIndexToLetters(map.targetCol)}${existing}`
        pushValueWrite(
          writes,
          rule,
          targetMeta,
          source,
          target,
          srcSheet,
          dstSheet,
          r,
          map.sourceCol,
          address,
          'update',
          existing
        )
      }
    } else if (cfg.appendUnmatched) {
      const keyAddr = `${colIndexToLetters(dstKeyCol)}${appendRow}`
      const master = resolveMasterCell(dstSheet, keyAddr)
      writes.push(
        makeWrite(
          rule,
          targetMeta,
          dstSheet.name,
          master.address,
          displayValue(readMasterValue(target, dstSheet, master)),
          displayValue(rawKey),
          'append',
          Number(master.row),
          valueKindOf(rawKey)
        )
      )
      for (const map of mappings) {
        const address = `${colIndexToLetters(map.targetCol)}${appendRow}`
        pushValueWrite(
          writes,
          rule,
          targetMeta,
          source,
          target,
          srcSheet,
          dstSheet,
          r,
          map.sourceCol,
          address,
          'append',
          appendRow,
          true
        )
      }
      targetIndex.set(key, appendRow)
      appendRow++
    }
  }
  return writes
}

function pushValueWrite(
  writes: PlannedWrite[],
  rule: SyncRule,
  targetMeta: TargetWorkbook,
  source: LoadedBook,
  target: LoadedBook,
  srcSheet: ExcelJS.Worksheet,
  dstSheet: ExcelJS.Worksheet,
  srcRow: number,
  srcCol: number,
  address: string,
  kind: 'update' | 'append',
  row: number,
  force = false
): void {
  const master = resolveMasterCell(dstSheet, address)
  const rawNew = readValue(source, srcSheet, srcRow, srcCol)
  const rawOld = readMasterValue(target, dstSheet, master)
  const newValue = displayValue(rawNew)
  const oldValue = displayValue(rawOld)
  if (!force && kind === 'update' && valuesEqual(oldValue, newValue)) return
  writes.push(
    makeWrite(rule, targetMeta, dstSheet.name, master.address, oldValue, newValue, kind, Number(master.row) || row, valueKindOf(rawNew))
  )
}

interface ResolvedPair {
  sourceCol: number
  targetCol: number
  offset: number
}

function resolveColumnPairs(pairs: { source: string; target: string }[] | undefined, sourceRange?: string): ResolvedPair[] {
  if (pairs && pairs.length > 0) {
    return pairs.map((p, offset) => ({
      sourceCol: colLettersToIndex(p.source),
      targetCol: p.target ? colLettersToIndex(p.target) : 0,
      offset
    }))
  }
  if (!sourceRange) return []
  const range = parseRange(sourceRange)
  const resolved: ResolvedPair[] = []
  for (let col = range.startCol; col <= range.endCol; col++) {
    resolved.push({ sourceCol: col, targetCol: 0, offset: col - range.startCol })
  }
  return resolved
}

function collectSourceRows(
  source: LoadedBook,
  sheet: ExcelJS.Worksheet,
  sourceRange: string | undefined,
  pairs: ResolvedPair[],
  filter?: RowFilter
): number[] {
  let startRow = 2
  let endRow = Math.max(sheet.actualRowCount || sheet.rowCount || 1, 1)
  if (sourceRange) {
    const range = parseRange(sourceRange)
    startRow = range.wholeColumns ? 2 : range.startRow
    if (!range.wholeColumns) endRow = range.endRow
  }
  const rows: number[] = []
  for (let r = startRow; r <= endRow; r++) {
    const empty = pairs.every((p) => {
      const v = readValue(source, sheet, r, p.sourceCol)
      return v === null || v === undefined || v === ''
    })
    if (empty) continue
    if (filter && !rowMatchesFilter(source, sheet, r, filter)) continue
    rows.push(r)
  }
  return rows
}

function rowMatchesFilter(book: LoadedBook, sheet: ExcelJS.Worksheet, row: number, filter: RowFilter): boolean {
  const col = colLettersToIndex(filter.column)
  const value = readValue(book, sheet, row, col)
  const text = value == null ? '' : value instanceof Date ? value.toISOString() : String(value)
  const expected = filter.value ?? ''
  switch (filter.op) {
    case 'equals':
      return text === expected
    case 'not_equals':
      return text !== expected
    case 'contains':
      return text.toLowerCase().includes(expected.toLowerCase())
    case 'gt':
      return Number(value) > Number(expected)
    case 'lt':
      return Number(value) < Number(expected)
    case 'not_empty':
      return text.trim() !== ''
    default:
      return true
  }
}

function readValue(book: LoadedBook, sheet: ExcelJS.Worksheet, row: number, col: number): unknown {
  const cell = sheet.getCell(row, col)
  const master = cell.isMerged && cell.master ? cell.master : cell
  return extractEvaluatedValue(master, book.cached.get(sheet.name))
}

function readMasterValue(book: LoadedBook, sheet: ExcelJS.Worksheet, master: ExcelJS.Cell): unknown {
  return extractEvaluatedValue(master, book.cached.get(sheet.name))
}

function writeCell(
  wb: ExcelJS.Workbook,
  sheetName: string,
  address: string,
  value: unknown,
  kind?: PlannedWrite['valueKind']
): void {
  const sheet = requireSheet(wb, sheetName)
  const cell = resolveMasterCell(sheet, address)
  const style = cloneStyle(cell)
  const mergesBefore = sheet.model.merges ? [...sheet.model.merges] : []
  cell.value = toWritableValue(value, kind)
  applyStyle(cell, style)
  if (mergesBefore.length && (!sheet.model.merges || sheet.model.merges.length < mergesBefore.length)) {
    for (const merge of mergesBefore) {
      try {
        sheet.mergeCells(merge)
      } catch {
        // Merge already present.
      }
    }
  }
}

function requireSheet(wb: ExcelJS.Workbook, name: string): ExcelJS.Worksheet {
  const sheet = findWorksheet(wb, name)
  if (!sheet) throw new Error(`Лист «${name}» не найден`)
  return sheet
}

function lastUsedRow(sheet: ExcelJS.Worksheet): number {
  return Math.max(sheet.actualRowCount || sheet.rowCount || 1, 1)
}

function makeWrite(
  rule: SyncRule,
  target: TargetWorkbook,
  sheet: string,
  address: string,
  oldValue: string | number | boolean | null,
  newValue: string | number | boolean | null,
  kind: 'update' | 'append',
  row?: number,
  valueKind?: PlannedWrite['valueKind']
): PlannedWrite {
  return {
    ruleId: rule.id,
    ruleName: rule.name,
    targetId: target.id,
    targetName: target.displayName,
    targetPath: target.path,
    sheet,
    address,
    row,
    oldValue: sanitizeScalar(oldValue),
    newValue: sanitizeScalar(newValue),
    valueKind,
    kind
  }
}

function sanitizeScalar(value: string | number | boolean | null): string | number | boolean | null {
  if (value === '[object Object]') return null
  return toScalar(value)
}

function groupWrites(writes: PlannedWrite[]): Map<string, PlannedWrite[]> {
  const map = new Map<string, PlannedWrite[]>()
  for (const write of writes) {
    const list = map.get(write.targetPath) ?? []
    list.push(write)
    map.set(write.targetPath, list)
  }
  return map
}

function errorMessage(err: unknown): string {
  if (err instanceof Error) return err.message
  return String(err)
}

export { inspectWorkbook }
