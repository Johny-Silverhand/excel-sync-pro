import { forwardRef, useEffect, useImperativeHandle, useMemo, useRef, useState } from 'react'
import { api } from './api'
import { HelpTip } from './HelpTip'
import type { CentralSaveRequest, CentralSheetView } from '../../shared/types'

type CellPos = { row: number; col: number }

interface VisibleRow {
  key: string
  excelRow: number
  kind: 'original' | 'added'
  display: Array<string | number | boolean | null>
  raw: string[]
}

export interface CentralEditorHandle {
  isDirty: () => boolean
  save: () => Promise<boolean>
  discard: () => Promise<void>
}

export const CentralEditor = forwardRef<
  CentralEditorHandle,
  {
    filePath: string
    sheet: string
    format?: string
    busy: boolean
    onToast: (kind: string, message: string) => void
    onSync: () => Promise<void>
    onSaved: () => Promise<void>
    onDirtyChange?: (dirty: boolean) => void
  }
>(function CentralEditor(props, ref) {
  const [view, setView] = useState<CentralSheetView | null>(null)
  const [maxRows, setMaxRows] = useState(200)
  const [rawRows, setRawRows] = useState<string[][]>([])
  const [displayRows, setDisplayRows] = useState<Array<Array<string | number | boolean | null>>>([])
  const [addedRows, setAddedRows] = useState<string[][]>([])
  const [deletedRows, setDeletedRows] = useState<number[]>([])
  const [selected, setSelected] = useState<CellPos>({ row: 1, col: 1 })
  const [editing, setEditing] = useState(false)
  const [draft, setDraft] = useState('')
  const [saving, setSaving] = useState(false)
  const [lockMessage, setLockMessage] = useState<string | null>(null)
  const wrapRef = useRef<HTMLDivElement>(null)
  const inputRef = useRef<HTMLInputElement>(null)
  const dirtyRef = useRef(false)
  const rawRowsRef = useRef(rawRows)
  const displayRowsRef = useRef(displayRows)
  const addedRowsRef = useRef(addedRows)
  const deletedRowsRef = useRef(deletedRows)
  const viewRef = useRef(view)
  const selectedRef = useRef(selected)
  const editingRef = useRef(editing)
  const draftRef = useRef(draft)
  const maxRowsRef = useRef(maxRows)

  rawRowsRef.current = rawRows
  displayRowsRef.current = displayRows
  addedRowsRef.current = addedRows
  deletedRowsRef.current = deletedRows
  viewRef.current = view
  selectedRef.current = selected
  editingRef.current = editing
  draftRef.current = draft
  maxRowsRef.current = maxRows

  const originalRaw = view?.rawRows ?? []
  const dirtyCells = useMemo(() => collectDirtyCells(rawRows, originalRaw), [rawRows, originalRaw])
  const dirty = dirtyCells.length > 0 || addedRows.length > 0 || deletedRows.length > 0
  dirtyRef.current = dirty

  useEffect(() => {
    props.onDirtyChange?.(dirty)
  }, [dirty])

  const visibleRows = useMemo<VisibleRow[]>(() => {
    const deleted = new Set(deletedRows)
    const rows: VisibleRow[] = []
    rawRows.forEach((raw, idx) => {
      const excelRow = idx + 1
      if (deleted.has(excelRow)) return
      rows.push({
        key: `o-${excelRow}`,
        excelRow,
        kind: 'original',
        display: displayRows[idx] ?? raw,
        raw
      })
    })
    const base = view?.rowCount ?? rawRows.length
    addedRows.forEach((raw, idx) => {
      rows.push({
        key: `a-${idx}`,
        excelRow: base + idx + 1,
        kind: 'added',
        display: raw.map(previewValue),
        raw
      })
    })
    return rows
  }, [rawRows, displayRows, addedRows, deletedRows, view?.rowCount])

  const selectedVisible = visibleRows.find((row) => row.excelRow === selected.row)
  const selectedRaw = selectedVisible?.raw[selected.col - 1] ?? ''
  const selectedAddress = `${columnLetter(selected.col)}${selected.row}`

  const load = async (rows = maxRowsRef.current, keepEdits = false) => {
    const next = await api().loadCentralSheet(props.filePath, props.sheet, rows)
    setView(next)
    setMaxRows(rows)
    if (!keepEdits) {
      setRawRows(next.rawRows.map((row) => [...row]))
      setDisplayRows(next.displayRows.map((row) => [...row]))
      setAddedRows([])
      setDeletedRows([])
      setEditing(false)
      setLockMessage(null)
      setSelected({ row: 1, col: 1 })
      return
    }
    setRawRows((prev) => {
      const merged = next.rawRows.map((row, idx) => (prev[idx] ? [...prev[idx]] : [...row]))
      return merged
    })
    setDisplayRows((prev) => next.displayRows.map((row, idx) => (prev[idx] ? [...prev[idx]] : [...row])))
  }

  useEffect(() => {
    setMaxRows(200)
    void load(200).catch((err) => {
      props.onToast('error', err instanceof Error ? err.message : 'Не удалось открыть центральную таблицу')
    })
  }, [props.filePath, props.sheet])

  useEffect(() => {
    const off = api().onCentralChanged(() => {
      if (dirtyRef.current) return
      void load(maxRowsRef.current).catch(() => undefined)
    })
    return off
  }, [props.filePath, props.sheet])

  const applyValue = (pos: CellPos, value: string) => {
    const originalCount = viewRef.current?.rowCount ?? rawRowsRef.current.length
    if (pos.row > originalCount) {
      const idx = pos.row - originalCount - 1
      setAddedRows((prev) =>
        prev.map((row, i) => {
          if (i !== idx) return row
          const next = [...row]
          next[pos.col - 1] = value
          return next
        })
      )
      return
    }
    setRawRows((prev) =>
      prev.map((row, r) => {
        if (r !== pos.row - 1) return row
        const next = [...row]
        next[pos.col - 1] = value
        return next
      })
    )
    setDisplayRows((prev) =>
      prev.map((row, r) => {
        if (r !== pos.row - 1) return row
        const next = [...row]
        next[pos.col - 1] = previewValue(value)
        return next
      })
    )
  }

  const commitDraft = (value = draftRef.current) => {
    if (!editingRef.current) return
    applyValue(selectedRef.current, value)
    setEditing(false)
    editingRef.current = false
  }

  const currentDirtyPayload = (): CentralSaveRequest => {
    const raw = rawRowsRef.current.map((row) => [...row])
    const added = addedRowsRef.current.map((row) => [...row])
    if (editingRef.current) {
      const pos = selectedRef.current
      const originalCount = viewRef.current?.rowCount ?? raw.length
      if (pos.row > originalCount) {
        const idx = pos.row - originalCount - 1
        if (added[idx]) added[idx][pos.col - 1] = draftRef.current
      } else if (raw[pos.row - 1]) {
        raw[pos.row - 1][pos.col - 1] = draftRef.current
      }
    }
    const deleted = deletedRowsRef.current
    const cells = collectDirtyCells(raw, viewRef.current?.rawRows ?? []).filter((cell) => !deleted.includes(cell.row))
    return {
      sheet: props.sheet,
      cells,
      addedRows: added,
      deletedRows: deleted
    }
  }

  const save = async (andSync: boolean): Promise<boolean> => {
    commitDraft()
    const request = currentDirtyPayload()
    const hasChanges = request.cells.length > 0 || request.addedRows.length > 0 || request.deletedRows.length > 0
    setSaving(true)
    setLockMessage(null)
    try {
      if (hasChanges) {
        const result = await api().saveCentralSheet(request)
        if (!result.ok) {
          if (result.locked) setLockMessage(result.message)
          props.onToast(result.locked ? 'warn' : 'error', result.message)
          return false
        }
        if (result.warnings.length) props.onToast('warn', result.warnings[0])
        props.onToast('success', result.message)
        await load(maxRowsRef.current)
        await props.onSaved()
      }
      if (andSync) await props.onSync()
      return true
    } catch (err) {
      props.onToast('error', err instanceof Error ? err.message : 'Не удалось сохранить центральную таблицу')
      return false
    } finally {
      setSaving(false)
    }
  }

  useImperativeHandle(ref, () => ({
    isDirty: () => dirtyRef.current || editingRef.current,
    save: () => save(false),
    discard: async () => {
      await load(maxRowsRef.current)
    }
  }))

  useEffect(() => {
    const onKey = (event: KeyboardEvent) => {
      if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 's') {
        event.preventDefault()
        void save(false)
      }
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  })

  useEffect(() => {
    if (editing) inputRef.current?.focus()
  }, [editing, selected.row, selected.col])

  const startEdit = (seed?: string) => {
    setDraft(seed ?? selectedRaw)
    setEditing(true)
  }

  const move = (dRow: number, dCol: number) => {
    const rows = visibleRows
    if (!rows.length) return
    const currentIndex = Math.max(
      0,
      rows.findIndex((row) => row.excelRow === selected.row)
    )
    const colCount = view?.loadedCols ?? rawRows[0]?.length ?? 1
    let nextIndex = currentIndex + dRow
    let nextCol = selected.col + dCol
    if (nextCol > colCount) {
      nextCol = 1
      nextIndex += 1
    } else if (nextCol < 1) {
      nextCol = colCount
      nextIndex -= 1
    }
    nextIndex = Math.min(Math.max(0, nextIndex), rows.length - 1)
    const nextRow = rows[nextIndex]
    setSelected({ row: nextRow.excelRow, col: nextCol })
    setEditing(false)
    wrapRef.current?.focus()
  }

  const onGridKey = (event: React.KeyboardEvent) => {
    if (editing) return
    if (event.key === 'Enter' || event.key === 'F2') {
      event.preventDefault()
      startEdit()
      return
    }
    if (event.key === 'Tab') {
      event.preventDefault()
      move(0, event.shiftKey ? -1 : 1)
      return
    }
    if (event.key === 'ArrowDown') {
      event.preventDefault()
      move(1, 0)
      return
    }
    if (event.key === 'ArrowUp') {
      event.preventDefault()
      move(-1, 0)
      return
    }
    if (event.key === 'ArrowRight') {
      event.preventDefault()
      move(0, 1)
      return
    }
    if (event.key === 'ArrowLeft') {
      event.preventDefault()
      move(0, -1)
      return
    }
    if (event.key === 'Escape') {
      setEditing(false)
      return
    }
    if (event.key.length === 1 && !event.ctrlKey && !event.metaKey && !event.altKey) {
      event.preventDefault()
      startEdit(event.key)
    }
  }

  const onEditorKey = (event: React.KeyboardEvent<HTMLInputElement>) => {
    if (event.key === 'Enter') {
      event.preventDefault()
      commitDraft(event.currentTarget.value)
      move(1, 0)
    } else if (event.key === 'Tab') {
      event.preventDefault()
      commitDraft(event.currentTarget.value)
      move(0, event.shiftKey ? -1 : 1)
    } else if (event.key === 'Escape') {
      event.preventDefault()
      setEditing(false)
      setDraft(selectedRaw)
      wrapRef.current?.focus()
    }
  }

  const addRow = async () => {
    if (view && view.loadedRows < view.rowCount) {
      await load(view.rowCount, true)
    }
    const cols = viewRef.current?.loadedCols ?? rawRowsRef.current[0]?.length ?? 1
    setAddedRows((prev) => [...prev, Array.from({ length: cols }, () => '')])
    const nextRow = (viewRef.current?.rowCount ?? rawRowsRef.current.length) + addedRowsRef.current.length + 1
    setSelected({ row: nextRow, col: 1 })
  }

  const deleteRow = () => {
    const originalCount = view?.rowCount ?? rawRows.length
    if (selected.row > originalCount) {
      const idx = selected.row - originalCount - 1
      setAddedRows((prev) => prev.filter((_, i) => i !== idx))
      const fallback = visibleRows.find((row) => row.excelRow !== selected.row)
      if (fallback) setSelected({ row: fallback.excelRow, col: selected.col })
      return
    }
    if (deletedRows.includes(selected.row)) return
    setDeletedRows((prev) => [...prev, selected.row])
    const remaining = visibleRows.filter((row) => row.excelRow !== selected.row)
    if (remaining[0]) setSelected({ row: remaining[0].excelRow, col: selected.col })
  }

  const reloadFromDisk = async () => {
    if (dirty || editing) {
      props.onToast('warn', 'Есть несохранённые правки. Нажмите «Отменить», чтобы загрузить файл с диска.')
      return
    }
    await load(maxRows)
    props.onToast('success', 'Центральная таблица обновлена с диска')
  }

  if (!view) {
    return <div className="muted">Загрузка центральной таблицы…</div>
  }

  const headers = view.headers
  const canShowMore = view.loadedRows < view.rowCount

  return (
    <div className="central-editor" data-tour="tour-central-editor">
      {props.format === 'xls' && (
        <div className="warn">
          Формат .xls можно просматривать и править в окне, но сохранить изменения можно только после конвертации в .xlsx
          или .xlsm.
        </div>
      )}
      <div className="formula-bar">
        <span className="cell-address">{selectedAddress}</span>
        <input
          className="formula-input"
          value={editing ? draft : selectedRaw}
          placeholder="Значение или формула, например =SUM(B2:B10)"
          onChange={(e) => {
            setDraft(e.target.value)
            setEditing(true)
          }}
          onFocus={() => {
            if (!editing) setDraft(selectedRaw)
            setEditing(true)
          }}
          onKeyDown={(e) => {
            if (e.key === 'Enter') {
              e.preventDefault()
              commitDraft(e.currentTarget.value)
              move(1, 0)
            } else if (e.key === 'Escape') {
              e.preventDefault()
              setEditing(false)
              setDraft(selectedRaw)
            } else if (e.key === 'Tab') {
              e.preventDefault()
              commitDraft(e.currentTarget.value)
              move(0, e.shiftKey ? -1 : 1)
            }
          }}
        />
      </div>
      <div className="row editor-toolbar">
        <button className="btn" onClick={() => void addRow()}>
          + Добавить строку
        </button>
        <button className="btn danger" onClick={deleteRow}>
          Удалить строку
        </button>
        <button className="btn" onClick={() => void api().openPath(props.filePath)}>
          Открыть в Excel
        </button>
        <button className="btn" onClick={() => void reloadFromDisk()}>
          Обновить с диска
        </button>
        {dirty && (
          <span className="dirty-badge">
            Изменено ячеек: {dirtyCells.filter((cell) => !deletedRows.includes(cell.row)).length}
            {addedRows.length ? ` · добавлено строк: ${addedRows.length}` : ''}
            {deletedRows.length ? ` · удалено строк: ${deletedRows.length}` : ''}
          </span>
        )}
        <HelpTip text="Кликните по ячейке и правьте значение прямо здесь. Enter переходит вниз, Tab — вправо, Escape отменяет ввод. Файл по-прежнему можно открыть в Microsoft Excel." />
      </div>
      {lockMessage && (
        <div className="error-text" style={{ marginBottom: 8 }}>
          {lockMessage}
        </div>
      )}
      <div className="table-wrap editor-wrap" tabIndex={0} ref={wrapRef} onKeyDown={onGridKey}>
        <table className="preview editor-grid">
          <thead>
            <tr>
              <th></th>
              {headers.map((col) => (
                <th key={col}>{col}</th>
              ))}
            </tr>
          </thead>
          <tbody>
            {visibleRows.map((row) => (
              <tr key={row.key} className={row.excelRow === selected.row ? 'selected-row' : ''}>
                <th
                  onClick={() => {
                    setSelected({ row: row.excelRow, col: selected.col })
                    setEditing(false)
                  }}
                >
                  {row.excelRow}
                </th>
                {headers.map((col, c) => {
                  const isSelected = selected.row === row.excelRow && selected.col === c + 1
                  const original = row.kind === 'original' ? (originalRaw[row.excelRow - 1]?.[c] ?? '') : ''
                  const isDirty = row.kind === 'added' || (row.kind === 'original' && (row.raw[c] ?? '') !== original)
                  const showEditor = isSelected && editing
                  return (
                    <td
                      key={col}
                      className={`${isSelected ? 'picked' : ''} ${isDirty ? 'dirty' : ''}`}
                      onClick={() => {
                        if (editing && !isSelected) commitDraft()
                        setSelected({ row: row.excelRow, col: c + 1 })
                        wrapRef.current?.focus()
                      }}
                      onDoubleClick={() => {
                        setSelected({ row: row.excelRow, col: c + 1 })
                        startEdit(row.raw[c] ?? '')
                      }}
                    >
                      {showEditor ? (
                        <input
                          ref={inputRef}
                          className="cell-editor"
                          value={draft}
                          onChange={(e) => setDraft(e.target.value)}
                          onBlur={() => commitDraft()}
                          onKeyDown={onEditorKey}
                        />
                      ) : isDirty || row.kind === 'added' ? (
                        (row.raw[c] ?? '')
                      ) : (
                        (row.display[c] ?? '')
                      )}
                    </td>
                  )
                })}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      {canShowMore && (
        <button
          className="btn"
          style={{ marginTop: 8 }}
          onClick={() => void load(Math.min(view.rowCount, view.loadedRows + 200), true)}
        >
          Показать ещё строки
        </button>
      )}
      <div className="row" style={{ marginTop: 12 }}>
        <button className="btn" disabled={!dirty || saving} onClick={() => void load(maxRows)}>
          Отменить
        </button>
        <button className="btn" disabled={!dirty || saving || props.busy} onClick={() => void save(false)}>
          Сохранить
        </button>
        <button className="btn primary" disabled={saving || props.busy} onClick={() => void save(true)}>
          Сохранить и синхронизировать
        </button>
      </div>
    </div>
  )
})

function collectDirtyCells(rawRows: string[][], originalRaw: string[][]): Array<{ row: number; col: number; raw: string }> {
  const cells: Array<{ row: number; col: number; raw: string }> = []
  rawRows.forEach((row, r) => {
    row.forEach((value, c) => {
      if ((originalRaw[r]?.[c] ?? '') !== value) cells.push({ row: r + 1, col: c + 1, raw: value })
    })
  })
  return cells
}

function previewValue(raw: string): string | number | boolean | null {
  if (raw === '') return null
  if (raw.startsWith('=')) return raw
  const normalized = raw.trim().replace(',', '.')
  if (/^-?(?:0|[1-9]\d*)(?:\.\d+)?$/.test(normalized)) return Number(normalized)
  return raw
}

function columnLetter(index: number): string {
  let n = index
  let out = ''
  while (n > 0) {
    const rem = (n - 1) % 26
    out = String.fromCharCode(65 + rem) + out
    n = Math.floor((n - 1) / 26)
  }
  return out || 'A'
}
