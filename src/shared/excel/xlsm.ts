import { readFile, writeFile } from 'node:fs/promises'
import JSZip from 'jszip'

export interface MacroSnapshot {
  hadMacros: boolean
  vbaProject?: Buffer
  contentTypes?: string
  workbookRels?: string
}

const VBA_CONTENT_TYPE = 'application/vnd.ms-office.vbaProject'
const VBA_REL_TYPE = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject'

export async function snapshotMacros(filePath: string): Promise<MacroSnapshot> {
  try {
    const zip = await JSZip.loadAsync(await readFile(filePath))
    const vbaFile = zip.file('xl/vbaProject.bin')
    if (!vbaFile) return { hadMacros: false }
    return {
      hadMacros: true,
      vbaProject: Buffer.from(await vbaFile.async('uint8array')),
      contentTypes: (await zip.file('[Content_Types].xml')?.async('string')) ?? undefined,
      workbookRels: (await zip.file('xl/_rels/workbook.xml.rels')?.async('string')) ?? undefined
    }
  } catch {
    return { hadMacros: false }
  }
}

export async function restoreMacros(filePath: string, snapshot: MacroSnapshot): Promise<boolean> {
  if (!snapshot.hadMacros || !snapshot.vbaProject) return true
  try {
    const zip = await JSZip.loadAsync(await readFile(filePath))
    zip.file('xl/vbaProject.bin', snapshot.vbaProject)

    const currentTypes = (await zip.file('[Content_Types].xml')?.async('string')) ?? snapshot.contentTypes ?? ''
    zip.file('[Content_Types].xml', ensureVbaContentType(currentTypes || snapshot.contentTypes || ''))

    const currentRels =
      (await zip.file('xl/_rels/workbook.xml.rels')?.async('string')) ?? snapshot.workbookRels ?? defaultWorkbookRels()
    zip.file('xl/_rels/workbook.xml.rels', ensureVbaRelationship(currentRels))

    const buffer = await zip.generateAsync({
      type: 'nodebuffer',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 }
    })
    await writeFile(filePath, buffer)
    const verify = await JSZip.loadAsync(await readFile(filePath))
    return Boolean(verify.file('xl/vbaProject.bin'))
  } catch {
    return false
  }
}

export async function workbookHasMacros(filePath: string): Promise<boolean> {
  const snap = await snapshotMacros(filePath)
  return snap.hadMacros
}

function ensureVbaContentType(xml: string): string {
  if (!xml) {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="bin" ContentType="${VBA_CONTENT_TYPE}"/>
  <Override PartName="/xl/vbaProject.bin" ContentType="${VBA_CONTENT_TYPE}"/>
</Types>`
  }
  let next = xml
  if (!/Extension="bin"/i.test(next)) {
    next = next.replace(
      /<Types([^>]*)>/,
      `<Types$1><Default Extension="bin" ContentType="${VBA_CONTENT_TYPE}"/>`
    )
  }
  if (!/PartName="\/xl\/vbaProject\.bin"/i.test(next)) {
    next = next.replace(
      /<\/Types>/,
      `  <Override PartName="/xl/vbaProject.bin" ContentType="${VBA_CONTENT_TYPE}"/>\n</Types>`
    )
  }
  return next
}

function ensureVbaRelationship(xml: string): string {
  if (/vbaProject\.bin/i.test(xml) && /relationships\/vbaProject/i.test(xml)) return xml
  const rel = `<Relationship Id="rIdVbaProject" Type="${VBA_REL_TYPE}" Target="vbaProject.bin"/>`
  if (/<\/Relationships>/.test(xml)) {
    return xml.replace(/<\/Relationships>/, `  ${rel}\n</Relationships>`)
  }
  return defaultWorkbookRels()
}

function defaultWorkbookRels(): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdVbaProject" Type="${VBA_REL_TYPE}" Target="vbaProject.bin"/>
</Relationships>`
}
