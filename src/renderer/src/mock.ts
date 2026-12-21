import {
  DEFAULT_SETTINGS,
  emptyState,
  type AppState,
  type CentralSaveRequest,
  type SyncRule
} from '../../shared/types'
import {
  applyDemoProject,
  createProject,
  deleteProject,
  migrateState,
  persistedState,
  renameProject,
  switchProject
} from '../../shared/projects'

const demoState: AppState = migrateState({
  central: { path: 'D:\\Учёт\\Центральный_учёт.xlsx' },
  targets: [
    {
      id: 't1',
      path: 'D:\\Учёт\\Склад_остатки.xlsx',
      displayName: 'Склад — остатки',
      enabled: true,
      alias: 'warehouse'
    },
    {
      id: 't2',
      path: 'D:\\Учёт\\Сводка_руководителю.xlsm',
      displayName: 'Сводка руководителю',
      enabled: true,
      alias: 'summary'
    }
  ],
  rules: [
    {
      id: 'r1',
      name: 'Итоги → сводка (ячейки)',
      enabled: true,
      targetId: 't2',
      mode: 'cell',
      cell: {
        mappings: [
          { source: 'Итоги!B3', target: 'Отчёт!C5' },
          { source: 'Итоги!B5', target: 'Отчёт!C7' }
        ]
      }
    },
    {
      id: 'r2',
      name: 'Прайс в сводку (диапазон)',
      enabled: true,
      targetId: 't2',
      mode: 'range',
      range: {
        sourceSheet: 'Учёт',
        targetSheet: 'Прайс',
        sourceRange: 'A2:D20',
        columnPairs: [
          { source: 'A', target: 'A' },
          { source: 'B', target: 'B' },
          { source: 'D', target: 'C' }
        ],
        targetStart: 'A2',
        filter: { column: 'C', op: 'gt', value: '0' },
        writeMode: 'overwrite'
      }
    },
    {
      id: 'r3',
      name: 'Остатки по артикулу (ключ)',
      enabled: true,
      targetId: 't1',
      mode: 'key_sync',
      keySync: {
        sourceSheet: 'Учёт',
        targetSheet: 'Остатки',
        sourceKeyColumn: 'A',
        targetKeyColumn: 'A',
        columnMappings: [
          { source: 'B', target: 'B' },
          { source: 'C', target: 'C' }
        ],
        appendUnmatched: true,
        sourceHeaderRow: 1,
        targetHeaderRow: 1
      }
    }
  ],
  history: [
    {
      id: 'h1',
      at: new Date().toISOString(),
      trigger: 'manual',
      ok: true,
      message: 'Синхронизация завершена: записано ячеек — 18.',
      writesApplied: 18,
      backups: [
        {
          id: 'b1',
          targetId: 't1',
          targetPath: 'D:\\Учёт\\Склад_остатки.xlsx',
          backupPath: 'C:\\Users\\demo\\AppData\\Roaming\\ExcelSync Pro\\backups\\demo.xlsx',
          createdAt: new Date().toISOString(),
          fileName: 'Склад_остатки.xlsx'
        }
      ],
      errors: []
    }
  ]
})

type Grid = Array<Array<string | number | boolean | null>>

const displayBySheet: Record<string, Grid> = {
  Учёт: [
    ['Артикул', 'Наименование', 'Остаток', 'Цена', 'Сумма'],
    ['A-100', 'Кабель ВВГ 3×2.5', 42, 86.5, 3633],
    ['A-110', 'Автомат 16А', 18, 240, 4320],
    ['A-120', 'Розетка двойная', 0, 175, 0],
    ['A-130', 'Светильник LED 36Вт', 11, 1290, 14190],
    ['A-140', 'Гофра 20 мм', 75, 18.4, 1380]
  ],
  Итоги: [
    ['Показатель', 'Значение', null, null, null],
    [null, null, null, null, null],
    ['Позиций', 5, null, null, null],
    ['Суммарный остаток', 146, null, null, null],
    ['Стоимость склада', 24823, null, null, null]
  ],
  Отчёт: [
    [null, null, null, null, null],
    [null, 'Сводка для руководителя', null, null, null],
    [null, null, null, null, null],
    [null, null, null, null, null],
    [null, 'Позиций на складе', 0, null, null],
    [null, 'Суммарный остаток', 0, null, null],
    [null, 'Стоимость склада', 0, null, null]
  ],
  Остатки: [
    ['Артикул', 'Наименование', 'Количество', 'Склад', null],
    ['A-100', 'Кабель ВВГ 3×2.5', 10, 'Основной', null],
    ['A-110', 'Автомат 16А', 4, 'Основной', null],
    ['A-130', 'Светильник LED 36Вт', 2, 'Основной', null]
  ],
  Прайс: [['Артикул', 'Наименование', 'Цена', null, null]]
}

const rawBySheet: Record<string, string[][]> = {
  Учёт: [
    ['Артикул', 'Наименование', 'Остаток', 'Цена', 'Сумма'],
    ['A-100', 'Кабель ВВГ 3×2.5', '42', '86.5', '=C2*D2'],
    ['A-110', 'Автомат 16А', '18', '240', '=C3*D3'],
    ['A-120', 'Розетка двойная', '0', '175', '=C4*D4'],
    ['A-130', 'Светильник LED 36Вт', '11', '1290', '=C5*D5'],
    ['A-140', 'Гофра 20 мм', '75', '18.4', '=C6*D6']
  ],
  Итоги: [
    ['Показатель', 'Значение', '', '', ''],
    ['', '', '', '', ''],
    ['Позиций', '=COUNTA(Учёт!A2:A20)', '', '', ''],
    ['Суммарный остаток', '=SUM(Учёт!C2:C20)', '', '', ''],
    ['Стоимость склада', '=SUM(Учёт!E2:E20)', '', '', '']
  ]
}

function cloneGrid(sheet: string): Grid {
  return (displayBySheet[sheet] ?? displayBySheet['Учёт']).map((row) => [...row])
}

function cloneRaw(sheet: string): string[][] {
  const raw = rawBySheet[sheet]
  if (raw) return raw.map((row) => [...row])
  return cloneGrid(sheet).map((row) => row.map((cell) => (cell == null ? '' : String(cell))))
}

export function createMockApi() {
  let state = emptyState()
  const listeners: Record<string, Array<(payload?: unknown) => void>> = {}
  const sheets: Record<string, { display: Grid; raw: string[][] }> = {}

  const emit = (channel: string, payload?: unknown) => {
    for (const cb of listeners[channel] ?? []) cb(payload)
  }
  const on = (channel: string, cb: (payload?: unknown) => void) => {
    listeners[channel] = listeners[channel] ?? []
    listeners[channel].push(cb)
    return () => {
      listeners[channel] = (listeners[channel] ?? []).filter((x) => x !== cb)
    }
  }

  const ensureSheet = (sheet: string) => {
    if (!sheets[sheet]) sheets[sheet] = { display: cloneGrid(sheet), raw: cloneRaw(sheet) }
    return sheets[sheet]
  }

  return {
    getState: async () => state,
    openWorkbook: async () => 'D:\\\\Учёт\\\\Новая_книга.xlsx',
    inspectWorkbook: async (filePath: string) => {
      const sheetsMeta = filePath.includes('Склад')
        ? [{ name: 'Остатки', rowCount: 4, colCount: 4 }]
        : filePath.includes('Сводка')
          ? [
              { name: 'Отчёт', rowCount: 7, colCount: 4 },
              { name: 'Прайс', rowCount: 1, colCount: 3 }
            ]
          : [
              { name: 'Учёт', rowCount: ensureSheet('Учёт').raw.length, colCount: 5 },
              { name: 'Итоги', rowCount: 5, colCount: 2 }
            ]
      return {
        path: filePath,
        name: filePath.split(/[/\\]/).pop() || 'книга.xlsx',
        lastModified: new Date().toISOString(),
        size: 24576,
        format: filePath.endsWith('.xlsm') ? 'xlsm' : filePath.endsWith('.xls') ? 'xls' : 'xlsx',
        hasMacros: filePath.endsWith('.xlsm'),
        sheets: sheetsMeta
      }
    },
    previewSheet: async (_path: string, sheet: string) => {
      const data = ensureSheet(sheet)
      return {
        sheet,
        headers: ['A', 'B', 'C', 'D', 'E'],
        rows: data.display,
        startRow: 1,
        startCol: 1,
        rowCount: data.display.length,
        colCount: 5
      }
    },
    loadCentralSheet: async (_path: string, sheet: string, maxRows = 200) => {
      const data = ensureSheet(sheet)
      const loadedRows = Math.min(data.raw.length, maxRows)
      return {
        sheet,
        headers: ['A', 'B', 'C', 'D', 'E'].slice(0, Math.max(data.raw[0]?.length ?? 5, 1)),
        displayRows: data.display.slice(0, loadedRows),
        rawRows: data.raw.slice(0, loadedRows),
        rowCount: data.raw.length,
        colCount: data.raw[0]?.length ?? 5,
        loadedRows,
        loadedCols: data.raw[0]?.length ?? 5
      }
    },
    saveCentralSheet: async (request: CentralSaveRequest) => {
      const data = ensureSheet(request.sheet)
      for (const cell of request.cells) {
        if (!data.raw[cell.row - 1]) continue
        data.raw[cell.row - 1][cell.col - 1] = cell.raw
        data.display[cell.row - 1][cell.col - 1] = previewValue(cell.raw)
      }
      const deleted = [...request.deletedRows].sort((a, b) => b - a)
      for (const row of deleted) {
        data.raw.splice(row - 1, 1)
        data.display.splice(row - 1, 1)
      }
      for (const added of request.addedRows) {
        data.raw.push([...added])
        data.display.push(added.map(previewValue))
      }
      emit('central:changed')
      return { ok: true, message: 'Центральная таблица сохранена.', warnings: [] }
    },
    setCentral: async (filePath: string) => {
      state = persistedState({ ...state, central: { path: filePath } })
      emit('state:changed')
      return {
        state,
        meta: await (async () => ({
          path: filePath,
          name: 'книга.xlsx',
          lastModified: new Date().toISOString(),
          size: 1,
          sheets: []
        }))()
      }
    },
    addTarget: async (filePath: string, displayName?: string) => {
      state = persistedState({
        ...state,
        targets: [
          ...state.targets,
          { id: crypto.randomUUID(), path: filePath, displayName: displayName || 'Новая таблица', enabled: true, alias: 'target' }
        ]
      })
      return state
    },
    updateTarget: async (id: string, patch: Partial<AppState['targets'][number]>) => {
      state = persistedState({
        ...state,
        targets: state.targets.map((t) => (t.id === id ? { ...t, ...patch } : t))
      })
      return state
    },
    removeTarget: async (id: string) => {
      state = persistedState({
        ...state,
        targets: state.targets.filter((t) => t.id !== id),
        rules: state.rules.filter((r) => r.targetId !== id)
      })
      return state
    },
    saveRule: async (rule: SyncRule) => {
      const idx = state.rules.findIndex((r) => r.id === rule.id)
      const rules = [...state.rules]
      if (idx >= 0) rules[idx] = rule
      else rules.push(rule)
      state = persistedState({ ...state, rules })
      return state
    },
    deleteRule: async (id: string) => {
      state = persistedState({ ...state, rules: state.rules.filter((r) => r.id !== id) })
      return state
    },
    dryRun: async () => ({
      writes: [
        {
          ruleId: 'r1',
          ruleName: 'Итоги → сводка (ячейки)',
          targetId: 't2',
          targetName: 'Сводка руководителю',
          targetPath: state.targets[1]?.path ?? state.targets[0]?.path ?? '',
          sheet: 'Отчёт',
          address: 'C7',
          oldValue: 0,
          newValue: 24823,
          kind: 'update' as const
        }
      ],
      skipped: [],
      errors: [],
      warnings: ['Целевая книга .xlsm содержит макросы VBA. ExcelSync Pro сохраняет vbaProject.bin при записи.']
    }),
    syncNow: async () => ({
      ok: true,
      dryRun: false,
      writes: [],
      applied: 18,
      errors: [],
      warnings: []
    }),
    restoreBackup: async () => state,
    createDemo: async () => {
      state = applyDemoProject(
        structuredClone(state),
        {
          central: demoState.central!,
          targets: demoState.targets,
          rules: demoState.rules
        },
        'demo'
      )
      emit('state:changed')
      return state
    },
    createProject: async (name: string) => {
      state = createProject(structuredClone(state), name, crypto.randomUUID())
      emit('state:changed')
      return state
    },
    switchProject: async (projectId: string) => {
      state = switchProject(structuredClone(state), projectId)
      emit('state:changed')
      return state
    },
    renameProject: async (projectId: string, name: string) => {
      state = renameProject(structuredClone(state), projectId, name)
      emit('state:changed')
      return state
    },
    deleteProject: async (projectId: string) => {
      state = deleteProject(structuredClone(state), projectId)
      emit('state:changed')
      return state
    },
    saveSettings: async (settings: AppState['settings']) => {
      state = persistedState({ ...state, settings })
      return state
    },
    pickCustomWallpaper: async () => null,
    loadCustomWallpaper: async () => state.settings.appearance.customWallpaperDataUrl || null,
    clearCustomWallpaper: async () => {
      state = persistedState({
        ...state,
        settings: {
          ...state.settings,
          appearance: {
            ...state.settings.appearance,
            wallpaper: state.settings.appearance.wallpaper === 'custom' ? 'none' : state.settings.appearance.wallpaper,
            customWallpaperPath: '',
            customWallpaperDataUrl: ''
          }
        }
      })
      emit('state:changed')
      return state
    },
    openPath: async () => '',
    showInFolder: async () => undefined,
    internetStatus: async () => ({
      status: state.settings.internet.enabled ? 'connected' : 'disabled',
      message: state.settings.internet.enabled ? 'В комнате' : 'Интернет-синхронизация выключена',
      peers: 1
    }),
    testInternet: async () => ({ ok: true, message: 'Соединение установлено' }),
    randomRoom: async () => ({ roomId: 'A1B2C3D4E5', passphrase: 'demo-pass' }),
    updateStatus: async () => ({
      state: 'idle' as const,
      message: 'Проверка обновлений доступна в установленной версии приложения.'
    }),
    checkUpdates: async () => ({ state: 'not-available' as const, message: 'Установлена актуальная версия' }),
    downloadUpdate: async () => ({ state: 'downloaded' as const, progress: 100, message: 'Обновление загружено' }),
    installUpdate: async () => undefined,
    minimize: async () => undefined,
    maximize: async () => false,
    close: async () => undefined,
    isMaximized: async () => false,
    onStateChanged: (cb: () => void) => on('state:changed', cb),
    onCentralChanged: (cb: () => void) => on('central:changed', cb),
    onInternetStatus: (cb: (status: unknown) => void) => on('internet:status', cb as (payload?: unknown) => void),
    onUpdateStatus: (cb: (status: unknown) => void) => on('updates:status', cb as (payload?: unknown) => void),
    onSyncFinished: (cb: (result: unknown) => void) => on('sync:finished', cb as (payload?: unknown) => void),
    onToast: (cb: (toast: unknown) => void) => on('toast', cb as (payload?: unknown) => void),
    onMaximized: (cb: (value: boolean) => void) => on('window:maximized', cb as (payload?: unknown) => void)
  }
}

function previewValue(raw: string): string | number | boolean | null {
  if (raw === '') return null
  if (raw.startsWith('=')) return raw
  const normalized = raw.trim().replace(',', '.')
  if (/^-?(?:0|[1-9]\d*)(?:\.\d+)?$/.test(normalized)) return Number(normalized)
  return raw
}

export { DEFAULT_SETTINGS }
