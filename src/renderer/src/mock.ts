import { DEFAULT_SETTINGS, emptyState, type AppState, type SyncRule } from '../../shared/types'

const demoState: AppState = {
  ...emptyState(),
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
}

const previewBySheet: Record<string, Array<Array<string | number | boolean | null>>> = {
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
  Прайс: [
    ['Артикул', 'Наименование', 'Цена', null, null]
  ]
}

export function createMockApi() {
  let state = emptyState()
  const listeners: Record<string, Array<(payload?: unknown) => void>> = {}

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

  return {
    getState: async () => state,
    openWorkbook: async () => 'D:\\\\Учёт\\\\Новая_книга.xlsx',
    inspectWorkbook: async (filePath: string) => {
      const sheets = filePath.includes('Склад')
        ? [{ name: 'Остатки', rowCount: 4, colCount: 4 }]
        : filePath.includes('Сводка')
          ? [
              { name: 'Отчёт', rowCount: 7, colCount: 4 },
              { name: 'Прайс', rowCount: 1, colCount: 3 }
            ]
          : [
              { name: 'Учёт', rowCount: 6, colCount: 5 },
              { name: 'Итоги', rowCount: 5, colCount: 2 }
            ]
      return {
        path: filePath,
        name: filePath.split(/[/\\]/).pop() || 'книга.xlsx',
        lastModified: new Date().toISOString(),
        size: 24576,
        format: filePath.endsWith('.xlsm') ? 'xlsm' : filePath.endsWith('.xls') ? 'xls' : 'xlsx',
        hasMacros: filePath.endsWith('.xlsm'),
        sheets
      }
    },
    previewSheet: async (_path: string, sheet: string) => {
      const rows = previewBySheet[sheet] ?? previewBySheet['Учёт']
      return {
        sheet,
        headers: ['A', 'B', 'C', 'D', 'E'],
        rows,
        startRow: 1,
        startCol: 1,
        rowCount: rows.length,
        colCount: 5
      }
    },
    setCentral: async (filePath: string) => {
      state = { ...state, central: { path: filePath } }
      emit('state:changed')
      return { state, meta: await (async () => ({ path: filePath, name: 'книга.xlsx', lastModified: new Date().toISOString(), size: 1, sheets: [] }))() }
    },
    addTarget: async (filePath: string, displayName?: string) => {
      state = {
        ...state,
        targets: [
          ...state.targets,
          { id: crypto.randomUUID(), path: filePath, displayName: displayName || 'Новая таблица', enabled: true, alias: 'target' }
        ]
      }
      return state
    },
    updateTarget: async (id: string, patch: Partial<AppState['targets'][number]>) => {
      state = { ...state, targets: state.targets.map((t) => (t.id === id ? { ...t, ...patch } : t)) }
      return state
    },
    removeTarget: async (id: string) => {
      state = { ...state, targets: state.targets.filter((t) => t.id !== id), rules: state.rules.filter((r) => r.targetId !== id) }
      return state
    },
    saveRule: async (rule: SyncRule) => {
      const idx = state.rules.findIndex((r) => r.id === rule.id)
      const rules = [...state.rules]
      if (idx >= 0) rules[idx] = rule
      else rules.push(rule)
      state = { ...state, rules }
      return state
    },
    deleteRule: async (id: string) => {
      state = { ...state, rules: state.rules.filter((r) => r.id !== id) }
      return state
    },
    dryRun: async () => ({
      writes: [
        {
          ruleId: 'r1',
          ruleName: 'Итоги → сводка (ячейки)',
          targetId: 't2',
          targetName: 'Сводка руководителю',
          targetPath: state.targets[1].path,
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
      state = { ...structuredClone(demoState), settings: state.settings, history: state.history }
      return state
    },
    saveSettings: async (settings: AppState['settings']) => {
      state = { ...state, settings }
      return state
    },
    openPath: async () => '',
    showInFolder: async () => undefined,
    internetStatus: async () => ({ status: state.settings.internet.enabled ? 'connected' : 'disabled', message: state.settings.internet.enabled ? 'В комнате' : 'Интернет-синхронизация выключена', peers: 1 }),
    testInternet: async () => ({ ok: true, message: 'Соединение установлено' }),
    randomRoom: async () => ({ roomId: 'A1B2C3D4E5', passphrase: 'demo-pass' }),
    updateStatus: async () => ({ state: 'idle' as const, message: 'Проверка обновлений доступна в установленной версии приложения.' }),
    checkUpdates: async () => ({ state: 'not-available' as const, message: 'Установлена актуальная версия' }),
    downloadUpdate: async () => ({ state: 'downloaded' as const, progress: 100, message: 'Обновление загружено' }),
    installUpdate: async () => undefined,
    minimize: async () => undefined,
    maximize: async () => false,
    close: async () => undefined,
    isMaximized: async () => false,
    onStateChanged: (cb: () => void) => on('state:changed', cb),
    onInternetStatus: (cb: (status: unknown) => void) => on('internet:status', cb as (payload?: unknown) => void),
    onUpdateStatus: (cb: (status: unknown) => void) => on('updates:status', cb as (payload?: unknown) => void),
    onSyncFinished: (cb: (result: unknown) => void) => on('sync:finished', cb as (payload?: unknown) => void),
    onToast: (cb: (toast: unknown) => void) => on('toast', cb as (payload?: unknown) => void),
    onMaximized: (cb: (value: boolean) => void) => on('window:maximized', cb as (payload?: unknown) => void)
  }
}

export { DEFAULT_SETTINGS }
