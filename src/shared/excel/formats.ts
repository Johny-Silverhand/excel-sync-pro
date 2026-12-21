import { extname } from 'node:path'

export const READ_EXTENSIONS = ['.xlsx', '.xlsm', '.xls'] as const
export const WRITE_EXTENSIONS = ['.xlsx', '.xlsm'] as const

export function workbookExtension(filePath: string): string {
  return extname(filePath).toLowerCase()
}

export function isReadableWorkbook(filePath: string): boolean {
  return (READ_EXTENSIONS as readonly string[]).includes(workbookExtension(filePath))
}

export function isWritableWorkbook(filePath: string): boolean {
  return (WRITE_EXTENSIONS as readonly string[]).includes(workbookExtension(filePath))
}

export function isLegacyXls(filePath: string): boolean {
  return workbookExtension(filePath) === '.xls'
}

export function isMacroWorkbook(filePath: string): boolean {
  return workbookExtension(filePath) === '.xlsm'
}

export function excelDialogFilters(kind: 'read' | 'write' = 'read'): Array<{ name: string; extensions: string[] }> {
  if (kind === 'write') {
    return [{ name: 'Книги Excel', extensions: ['xlsx', 'xlsm'] }]
  }
  return [{ name: 'Книги Excel', extensions: ['xlsx', 'xlsm', 'xls'] }]
}

export const MACRO_STRIP_WARNING =
  'Целевая книга .xlsm содержит макросы VBA. ExcelSync Pro сохраняет vbaProject.bin при записи, но если восстановление макросов не удалось, откройте резервную копию.'
