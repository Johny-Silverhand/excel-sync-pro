import { mkdtemp, writeFile, readFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import ExcelJS from 'exceljs'
import JSZip from 'jszip'
import * as XLSX from 'xlsx'
import type { AppState, SyncRule, TargetWorkbook } from '../src/shared/types'
import { DEFAULT_SETTINGS } from '../src/shared/types'
import { migrateState } from '../src/shared/projects'

export async function tempDir(prefix = 'excelsync-'): Promise<string> {
  return mkdtemp(join(tmpdir(), prefix))
}

export async function writeWorkbook(
  filePath: string,
  build: (wb: ExcelJS.Workbook) => void | Promise<void>
): Promise<void> {
  const wb = new ExcelJS.Workbook()
  await build(wb)
  await wb.xlsx.writeFile(filePath)
}

export async function readCell(filePath: string, sheet: string, address: string): Promise<unknown> {
  const wb = new ExcelJS.Workbook()
  await wb.xlsx.readFile(filePath)
  return wb.getWorksheet(sheet)?.getCell(address).value
}

export function makeState(central: string, targets: TargetWorkbook[], rules: SyncRule[]): AppState {
  return migrateState({
    central: { path: central },
    targets,
    rules,
    settings: structuredClone(DEFAULT_SETTINGS),
    history: []
  })
}

export async function writeLegacyXls(filePath: string): Promise<void> {
  const wb = XLSX.utils.book_new()
  const ws = XLSX.utils.aoa_to_sheet([
    ['Артикул', 'Остаток'],
    ['A-100', 42],
    ['A-110', 18]
  ])
  XLSX.utils.book_append_sheet(wb, ws, 'Учёт остатков')
  XLSX.writeFile(wb, filePath, { bookType: 'biff8' })
}

export async function makeMacroXlsm(xlsxPath: string, xlsmPath: string): Promise<void> {
  const zip = await JSZip.loadAsync(await readFile(xlsxPath))
  zip.file('xl/vbaProject.bin', Buffer.from('FAKE-VBA-PROJECT-EXCELSYNC'))
  const types = (await zip.file('[Content_Types].xml')?.async('string')) ?? ''
  zip.file(
    '[Content_Types].xml',
    types.replace(
      '</Types>',
      '<Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>'
    )
  )
  const rels = (await zip.file('xl/_rels/workbook.xml.rels')?.async('string')) ?? ''
  zip.file(
    'xl/_rels/workbook.xml.rels',
    rels.replace(
      '</Relationships>',
      '<Relationship Id="rIdVbaProject" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>'
    )
  )
  await writeFile(xlsmPath, await zip.generateAsync({ type: 'nodebuffer' }))
}

export async function zipHasVba(filePath: string): Promise<boolean> {
  const zip = await JSZip.loadAsync(await readFile(filePath))
  return Boolean(zip.file('xl/vbaProject.bin'))
}
