import { useEffect, useMemo, useRef, useState, type RefObject } from 'react'
import logoUrl from '../../../assets/logo.svg'
import { api } from './api'
import { CentralEditor, type CentralEditorHandle } from './CentralEditor'
import { HelpTip } from './HelpTip'
import { OnboardingTour } from './OnboardingTour'
import { ProjectSwitcher } from './ProjectSwitcher'
import { AppearancePanel } from './AppearancePanel'
import { applyAppearance, THEME_OPTIONS, wallpaperSrc } from './appearance'
import { nextTheme, normalizeAppearance } from '../../shared/appearance'
import type { AppearanceSettings } from '../../shared/types'
import {
  DEFAULT_SETTINGS,
  type AppSettings,
  type AppState,
  type DryRunResult,
  type InternetRuntimeStatus,
  type SheetPreview,
  type SyncRule,
  type UpdateStatus,
  type WorkbookMeta
} from '../../shared/types'

type Tab = 'dashboard' | 'rules' | 'history' | 'settings'

const emptyRule = (targetId: string): SyncRule => ({
  id: crypto.randomUUID(),
  name: 'Новое правило',
  enabled: true,
  targetId,
  mode: 'cell',
  cell: { mappings: [{ source: '', target: '' }] },
  range: {
    sourceSheet: '',
    targetSheet: '',
    sourceRange: 'A2:D100',
    columnPairs: [],
    targetStart: 'A2',
    writeMode: 'overwrite'
  },
  keySync: {
    sourceSheet: '',
    targetSheet: '',
    sourceKeyColumn: 'A',
    targetKeyColumn: 'A',
    columnMappings: [{ source: 'B', target: 'B' }],
    appendUnmatched: true,
    sourceHeaderRow: 1,
    targetHeaderRow: 1
  }
})

export default function App() {
  const [tab, setTab] = useState<Tab>('dashboard')
  const [state, setState] = useState<AppState | null>(null)
  const [centralMeta, setCentralMeta] = useState<WorkbookMeta | null>(null)
  const [activeSheet, setActiveSheet] = useState('')
  const [internet, setInternet] = useState<InternetRuntimeStatus>({
    status: 'disabled',
    message: 'Интернет-синхронизация выключена',
    peers: 0
  })
  const [updates, setUpdates] = useState<UpdateStatus>({ state: 'idle' })
  const [toasts, setToasts] = useState<Array<{ id: string; kind: string; message: string }>>([])
  const [busy, setBusy] = useState(false)
  const [dryRun, setDryRun] = useState<DryRunResult | null>(null)
  const [lastError, setLastError] = useState<string | null>(null)
  const [locked, setLocked] = useState(false)
  const [editing, setEditing] = useState<SyncRule | null>(null)
  const [maximized, setMaximized] = useState(false)
  const [tourOpen, setTourOpen] = useState(false)
  const [syncDone, setSyncDone] = useState(false)
  const [editorDirty, setEditorDirty] = useState(false)
  const [pendingAction, setPendingAction] = useState<{ run: () => Promise<void> } | null>(null)
  const editorRef = useRef<CentralEditorHandle>(null)
  const [customWallpaperSrc, setCustomWallpaperSrc] = useState('')

  const refresh = async () => {
    const next = await api().getState()
    setState(next)
    applyAppearance(normalizeAppearance(next.settings.appearance))
    if (next.settings.appearance.wallpaper === 'custom') {
      const dataUrl = next.settings.appearance.customWallpaperDataUrl || (await api().loadCustomWallpaper())
      setCustomWallpaperSrc(dataUrl || '')
    }
    if (next.central?.path) {
      try {
        const meta = await api().inspectWorkbook(next.central.path)
        setCentralMeta(meta)
        const sheet = activeSheet && meta.sheets.some((s) => s.name === activeSheet) ? activeSheet : meta.sheets[0]?.name
        if (sheet) {
          setActiveSheet(sheet)
        }
      } catch (err) {
        pushToast('error', err instanceof Error ? err.message : 'Не удалось прочитать центральную таблицу')
      }
    } else {
      setCentralMeta(null)
    }
  }

  useEffect(() => {
    void refresh().then(() => undefined)
    void api()
      .getState()
      .then((next) => {
        if (!next.settings.onboardingCompleted) setTourOpen(true)
      })
    void api().internetStatus().then(setInternet)
    void api().updateStatus().then(setUpdates)
    void api().isMaximized().then(setMaximized)
    const off = [
      api().onStateChanged(() => void refresh()),
      api().onInternetStatus(setInternet),
      api().onUpdateStatus(setUpdates),
      api().onMaximized(setMaximized),
      api().onToast((t) => pushToast(t.kind, t.message)),
      api().onSyncFinished((result) => {
        if (!result.ok) {
          setLastError(result.errors[0] ?? 'Ошибка синхронизации')
          setLocked(Boolean(result.locked))
        }
      })
    ]
    return () => off.forEach((fn) => fn())
  }, [])

  const guardDirty = async (action: () => Promise<void>) => {
    if (editorRef.current?.isDirty() || editorDirty) {
      setPendingAction({ run: action })
      return
    }
    await action()
  }

  const pushToast = (kind: string, message: string) => {
    const id = crypto.randomUUID()
    setToasts((prev) => [...prev, { id, kind, message }])
    setTimeout(() => setToasts((prev) => prev.filter((t) => t.id !== id)), 4200)
  }

  const runSync = async (request?: { ruleIds?: string[]; targetIds?: string[] }) => {
    setBusy(true)
    setLastError(null)
    setLocked(false)
    try {
      const result = await api().syncNow(request)
      if (result.warnings?.length) pushToast('warn', result.warnings[0])
      if (result.ok) {
        setSyncDone(true)
        pushToast('success', `Синхронизация завершена: ${result.applied} яч.`)
      }
      else {
        setLastError(result.errors[0] ?? 'Ошибка синхронизации')
        setLocked(Boolean(result.locked))
        pushToast('error', result.errors[0] ?? 'Ошибка синхронизации')
      }
      await refresh()
    } catch (err) {
      const message = err instanceof Error ? err.message : 'Ошибка синхронизации'
      setLastError(message)
      pushToast('error', message)
    } finally {
      setBusy(false)
    }
  }

  const appearance = normalizeAppearance(state?.settings.appearance)
  const activeWallpaper = state ? wallpaperSrc(appearance, customWallpaperSrc) : undefined

  const saveAppearance = async (nextAppearance: AppearanceSettings) => {
    if (!state) return
    const appearanceNext = normalizeAppearance(nextAppearance)
    applyAppearance(appearanceNext)
    setState({ ...state, settings: { ...state.settings, appearance: appearanceNext } })
    await api().saveSettings({ ...state.settings, appearance: appearanceNext })
    await refresh()
  }

  if (!state) {
    return <div className="empty">Загрузка ExcelSync Pro…</div>
  }

  return (
    <div className="app">
      {activeWallpaper && <div className="wallpaper-layer" style={{ backgroundImage: `url(${JSON.stringify(activeWallpaper)})` }} />}
      <header className="titlebar">
        <div className="brand">
          <img src={logoUrl} alt="ExcelSync Pro" />
          <div>
            <strong>ExcelSync Pro</strong>
            <div className="brand-sub muted small">arach tech</div>
          </div>
        </div>
        <div className="pills">
          <span className={`pill ${state.settings.autoWatch ? 'on' : ''}`}>
            {state.settings.autoWatch ? 'Автонаблюдение включено' : 'Автонаблюдение выключено'}
          </span>
          <span className={`pill net ${internet.status === 'connected' ? 'on' : ''}`}>
            Интернет: {internet.status === 'disabled' ? 'выкл.' : internet.message}
          </span>
          <button
            className="btn tour-launch"
            onClick={() => void saveAppearance({ ...appearance, theme: nextTheme(appearance.theme) })}
          >
            Тема: {THEME_OPTIONS.find((item) => item.id === appearance.theme)?.name ?? 'Неон'}
          </button>
          <button className="btn tour-launch" data-tour="tour-replay" onClick={() => setTourOpen(true)}>
            Обучение
          </button>
        </div>
        <div className="controls">
          <button className="winbtn" onClick={() => void api().minimize()} aria-label="Свернуть">
            —
          </button>
          <button className="winbtn" onClick={() => void api().maximize()} aria-label="Развернуть">
            {maximized ? '❐' : '□'}
          </button>
          <button className="winbtn close" onClick={() => void api().close()} aria-label="Закрыть">
            ×
          </button>
        </div>
      </header>

      <div className="shell">
        <nav className="nav">
          <ProjectSwitcher
            projects={state.projects ?? []}
            activeProjectId={state.activeProjectId}
            onSwitch={(projectId) =>
              guardDirty(async () => {
                await api().switchProject(projectId)
                setActiveSheet('')
                await refresh()
              })
            }
            onCreate={(name) =>
              guardDirty(async () => {
                await api().createProject(name)
                setActiveSheet('')
                await refresh()
              })
            }
            onRename={async (projectId, name) => {
              await api().renameProject(projectId, name)
              await refresh()
            }}
            onDelete={(projectId) =>
              guardDirty(async () => {
                await api().deleteProject(projectId)
                setActiveSheet('')
                await refresh()
              })
            }
          />
          <button className={tab === 'dashboard' ? 'active' : ''} onClick={() => setTab('dashboard')}>
            Обзор
          </button>
          <button className={tab === 'rules' ? 'active' : ''} onClick={() => setTab('rules')}>
            Конструктор правил
          </button>
          <button className={tab === 'history' ? 'active' : ''} onClick={() => setTab('history')}>
            История
          </button>
          <button className={tab === 'settings' ? 'active' : ''} onClick={() => setTab('settings')}>
            Настройки
          </button>
          <button className="tour-launch" onClick={() => setTab('settings')}>
            Темы и обои
          </button>
          <button className="tour-launch" onClick={() => setTourOpen(true)}>
            Обучение
          </button>
        </nav>

        <main className="content">
          {lastError && (
            <div className="card" style={{ marginBottom: 12 }}>
              <div className="spread">
                <div className="error-text">{lastError}</div>
                {locked && (
                  <button className="btn primary" onClick={() => void runSync()}>
                    Повторить
                  </button>
                )}
              </div>
            </div>
          )}

          {tab === 'dashboard' && (
            <Dashboard
              state={state}
              centralMeta={centralMeta}
              activeSheet={activeSheet}
              busy={busy}
              onSheet={async (sheet) => {
                await guardDirty(async () => {
                  setActiveSheet(sheet)
                })
              }}
              onRefresh={refresh}
              onSync={runSync}
              onToast={pushToast}
              editorRef={editorRef}
              onDirtyChange={setEditorDirty}
              guardDirty={guardDirty}
              onDryRun={async () => {
                const result = await api().dryRun({})
                setDryRun(result)
                setTab('rules')
              }}
            />
          )}

          {tab === 'rules' && (
            <RulesView
              state={state}
              editing={editing}
              setEditing={setEditing}
              dryRun={dryRun}
              setDryRun={setDryRun}
              onRefresh={refresh}
              onSync={runSync}
              onToast={pushToast}
            />
          )}

          {tab === 'history' && (
            <div data-tour="tour-history">
              <HistoryView state={state} onRefresh={refresh} onToast={pushToast} />
            </div>
          )}

          {tab === 'settings' && (
            <SettingsView
              state={state}
              internet={internet}
              updates={updates}
              onRefresh={refresh}
              onToast={pushToast}
              setInternet={setInternet}
              setUpdates={setUpdates}
              onReplayTour={() => setTourOpen(true)}
              customWallpaperSrc={customWallpaperSrc}
              onAppearance={saveAppearance}
              onPickCustom={async () => {
                const picked = await api().pickCustomWallpaper()
                if (!picked) return false
                setCustomWallpaperSrc(picked.dataUrl)
                await refresh()
                return true
              }}
              onClearCustom={async () => {
                await api().clearCustomWallpaper()
                setCustomWallpaperSrc('')
                await refresh()
              }}
              onCustomFile={async (file) => {
                const dataUrl = await readFileAsDataUrl(file)
                setCustomWallpaperSrc(dataUrl)
                await saveAppearance({
                  ...appearance,
                  wallpaper: 'custom',
                  customWallpaperDataUrl: dataUrl,
                  customWallpaperPath: file.name
                })
              }}
            />
          )}
        </main>
      </div>

      {updates.state === 'available' || updates.state === 'downloading' || updates.state === 'downloaded' ? (
        <div className="toast-stack">
          <div className="toast">
            <div>{updates.message}</div>
            {typeof updates.progress === 'number' && (
              <div className="progress" style={{ marginTop: 8 }}>
                <span style={{ width: `${updates.progress}%` }} />
              </div>
            )}
            <div className="row" style={{ marginTop: 8 }}>
              {updates.state === 'available' && (
                <button className="btn primary" onClick={() => void api().downloadUpdate().then(setUpdates)}>
                  Скачать
                </button>
              )}
              {updates.state === 'downloaded' && (
                <button className="btn primary" onClick={() => void api().installUpdate()}>
                  Установить и перезапустить
                </button>
              )}
            </div>
          </div>
        </div>
      ) : null}

      <div className="toast-stack">
        {toasts.map((t) => (
          <div key={t.id} className={`toast ${t.kind === 'error' ? 'error' : ''}`}>
            {t.message}
          </div>
        ))}
      </div>

      {pendingAction && (
        <div className="modal-backdrop">
          <div className="modal card">
            <h3>Несохранённые правки</h3>
            <p>В центральной таблице есть несохранённые изменения. Сохранить их перед переключением?</p>
            <div className="row">
              <button
                className="btn primary"
                onClick={() => {
                  void (async () => {
                    const ok = await editorRef.current?.save()
                    if (!ok) return
                    const action = pendingAction.run
                    setPendingAction(null)
                    await action()
                  })()
                }}
              >
                Сохранить и продолжить
              </button>
              <button
                className="btn danger"
                onClick={() => {
                  void (async () => {
                    await editorRef.current?.discard()
                    const action = pendingAction.run
                    setPendingAction(null)
                    await action()
                  })()
                }}
              >
                Отменить правки
              </button>
              <button className="btn" onClick={() => setPendingAction(null)}>
                Остаться
              </button>
            </div>
          </div>
        </div>
      )}

      {tourOpen && (
        <OnboardingTour
          state={state}
          editing={editing}
          dryRun={dryRun}
          syncDone={syncDone}
          onTab={setTab}
          onPrepareStep={(step) => {
            if (step === 4 && state.targets[0] && !editing) {
              setEditing(emptyRule(state.targets[0].id))
            }
          }}
          onFillExample={() => {
            const targetId = state.targets[0]?.id ?? ''
            setEditing({
              ...emptyRule(targetId),
              name: 'Мой первый перенос',
              mode: 'cell',
              cell: {
                mappings: [{ source: 'Итоги!B5', target: 'Отчёт!C7' }]
              }
            })
          }}
          onClose={async (completed) => {
            setTourOpen(false)
            if (completed) {
              await api().saveSettings({ ...state.settings, onboardingCompleted: true })
              await refresh()
            }
          }}
        />
      )}
    </div>
  )
}

function Dashboard(props: {
  state: AppState
  centralMeta: WorkbookMeta | null
  activeSheet: string
  busy: boolean
  onSheet: (sheet: string) => Promise<void>
  onRefresh: () => Promise<void>
  onSync: (request?: { ruleIds?: string[]; targetIds?: string[] }) => Promise<void>
  onToast: (kind: string, message: string) => void
  onDryRun: () => Promise<void>
  editorRef: RefObject<CentralEditorHandle | null>
  onDirtyChange: (dirty: boolean) => void
  guardDirty: (action: () => Promise<void>) => Promise<void>
}) {
  const { state, centralMeta } = props

  const pickCentral = async (filePath?: string | null) => {
    const path = filePath ?? (await api().openWorkbook('read'))
    if (!path) return
    await api().setCentral(path)
    await props.onRefresh()
  }

  const addTarget = async (filePath?: string | null) => {
    const path = filePath ?? (await api().openWorkbook('write'))
    if (!path) return
    await api().addTarget(path)
    await props.onRefresh()
  }

  const createDemo = async () => {
    await props.guardDirty(async () => {
      await api().createDemo()
      await props.onRefresh()
      props.onToast('success', 'Демо-проект создан')
    })
  }

  if (!state.central) {
    return (
      <div className="card empty" data-tour="tour-welcome">
        <div>
          <img className="hero-logo" src={logoUrl} alt="" />
          <h2>Добро пожаловать в ExcelSync Pro</h2>
          <p className="muted">Выберите центральную книгу Excel или создайте демо-проект, чтобы сразу проверить все режимы синхронизации.</p>
          <div className="row" style={{ justifyContent: 'center', marginTop: 16 }}>
            <button className="btn primary" data-tour="tour-central-pick" onClick={() => void pickCentral()}>
              Выбрать центральную таблицу
            </button>
            <button className="btn good" data-tour="tour-demo" onClick={() => void createDemo()}>
              Создать демо-проект
            </button>
          </div>
        </div>
      </div>
    )
  }

  return (
    <div className="dashboard" data-tour="tour-welcome">
      <section className="card" data-tour="tour-central">
        <div className="spread">
          <h2>Центральная таблица</h2>
          <div className="row">
            <button
              className="btn"
              data-tour="tour-central-pick"
              onClick={() => void props.guardDirty(() => pickCentral())}
            >
              Сменить файл
            </button>
            <button className="btn" data-tour="tour-demo" onClick={() => void createDemo()}>
              Создать демо-проект
            </button>
          </div>
        </div>
        <div
          className="drop"
          onDragOver={(e) => e.preventDefault()}
          onDrop={(e) => {
            e.preventDefault()
            const file = e.dataTransfer.files[0] as File & { path?: string }
            if (file?.path) void props.guardDirty(() => pickCentral(file.path))
          }}
        >
          Перетащите сюда файл .xlsx, .xlsm или .xls
        </div>
        {centralMeta && (
          <div className="meta" style={{ marginTop: 12 }}>
            <b>Имя</b>
            <span>{centralMeta.name}</span>
            <b>Путь</b>
            <span>{centralMeta.path}</span>
            <b>Изменён</b>
            <span>{new Date(centralMeta.lastModified).toLocaleString('ru-RU')}</span>
            <b>Формат</b>
            <span>{centralMeta.format ?? 'xlsx'}</span>
            <b>Листы</b>
            <span>{centralMeta.sheets.map((s) => `${s.name} (${s.rowCount}×${s.colCount})`).join(', ')}</span>
          </div>
        )}
        <div className="row" style={{ margin: '12px 0' }}>
          {centralMeta?.sheets.map((sheet) => (
            <button
              key={sheet.name}
              className={`btn ${props.activeSheet === sheet.name ? 'primary' : ''}`}
              onClick={() => void props.onSheet(sheet.name)}
            >
              {sheet.name}
            </button>
          ))}
        </div>
        {state.central && props.activeSheet && (
          <CentralEditor
            ref={props.editorRef}
            filePath={state.central.path}
            sheet={props.activeSheet}
            format={centralMeta?.format}
            busy={props.busy}
            onToast={props.onToast}
            onSync={() => props.onSync()}
            onSaved={props.onRefresh}
            onDirtyChange={props.onDirtyChange}
          />
        )}
      </section>

      <section className="card" data-tour="tour-targets">
        <div className="spread">
          <h2>Подключённые таблицы</h2>
          <button className="btn" onClick={() => void addTarget()}>
            Добавить
          </button>
        </div>
        <div
          className="drop"
          onDragOver={(e) => e.preventDefault()}
          onDrop={(e) => {
            e.preventDefault()
            const file = e.dataTransfer.files[0] as File & { path?: string }
            if (file?.path) void addTarget(file.path)
          }}
        >
          Перетащите целевые книги сюда
        </div>
        <div className="list" style={{ marginTop: 12 }}>
          {state.targets.map((target) => (
            <div className="item" key={target.id}>
              <div className="spread">
                <strong>{target.displayName}</strong>
                <label className="row" style={{ width: 'auto' }}>
                  <input
                    type="checkbox"
                    checked={target.enabled}
                    onChange={async (e) => {
                      await api().updateTarget(target.id, { enabled: e.target.checked })
                      await props.onRefresh()
                    }}
                  />
                  Вкл.
                </label>
              </div>
              <div className="muted small">{target.path}</div>
              {target.path.toLowerCase().endsWith('.xlsm') && (
                <div className="warn">Книга с макросами: при записи ExcelSync Pro сохраняет vbaProject.bin.</div>
              )}
              {target.path.toLowerCase().endsWith('.xls') && (
                <div className="warn">Формат .xls доступен для чтения. Для записи сохраните книгу как .xlsx или .xlsm.</div>
              )}
              <div className="row">
                <button className="btn" onClick={() => void api().openPath(target.path)}>
                  Открыть
                </button>
                <button className="btn" onClick={() => void api().showInFolder(target.path)}>
                  Папка
                </button>
                <button className="btn good" onClick={() => void props.onSync({ targetIds: [target.id] })}>
                  Синхронизировать
                </button>
                <button
                  className="btn danger"
                  onClick={async () => {
                    await api().removeTarget(target.id)
                    await props.onRefresh()
                  }}
                >
                  Удалить
                </button>
              </div>
            </div>
          ))}
        </div>
        <hr className="sep" />
        <div className="row">
          <button className="btn primary" data-tour="tour-sync" disabled={props.busy} onClick={() => void props.onSync()}>
            Синхронизировать сейчас
          </button>
          <button className="btn" data-tour="tour-preview" onClick={() => void props.onDryRun()}>
            Предпросмотр
          </button>
        </div>
      </section>
    </div>
  )
}

function RulesView(props: {
  state: AppState
  editing: SyncRule | null
  setEditing: (rule: SyncRule | null) => void
  dryRun: DryRunResult | null
  setDryRun: (value: DryRunResult | null) => void
  onRefresh: () => Promise<void>
  onSync: (request?: { ruleIds?: string[]; targetIds?: string[] }) => Promise<void>
  onToast: (kind: string, message: string) => void
}) {
  const { state } = props
  return (
    <div className="grid-2">
      <section className="card">
        <div className="spread">
          <h2>Правила синхронизации</h2>
          <button
            className="btn primary"
            disabled={!state.targets[0]}
            onClick={() => props.setEditing(emptyRule(state.targets[0]?.id ?? ''))}
          >
            Новое правило
          </button>
        </div>
        <div className="list">
          {state.rules.map((rule) => (
            <div className="item" key={rule.id}>
              <div className="spread">
                <strong>{rule.name}</strong>
                <span className={`badge ${rule.mode}`}>{modeLabel(rule.mode)}</span>
              </div>
              <div className="muted small">
                Цель: {state.targets.find((t) => t.id === rule.targetId)?.displayName ?? 'не выбрана'}
              </div>
              <div className="row">
                <button className="btn" onClick={() => props.setEditing(structuredClone(rule))}>
                  Изменить
                </button>
                <button className="btn good" onClick={() => void props.onSync({ ruleIds: [rule.id] })}>
                  Синхронизировать
                </button>
                <button
                  className="btn"
                  onClick={async () => {
                    await api().saveRule({ ...rule, enabled: !rule.enabled })
                    await props.onRefresh()
                  }}
                >
                  {rule.enabled ? 'Отключить' : 'Включить'}
                </button>
                <button
                  className="btn danger"
                  onClick={async () => {
                    await api().deleteRule(rule.id)
                    await props.onRefresh()
                  }}
                >
                  Удалить
                </button>
              </div>
            </div>
          ))}
        </div>
        <hr className="sep" />
        <button
          className="btn"
          data-tour="tour-preview"
          onClick={async () => {
            props.setDryRun(await api().dryRun({}))
          }}
        >
          Предпросмотр записи
        </button>
        {props.dryRun && (
          <div style={{ marginTop: 12 }}>
            {props.dryRun.warnings.map((w) => (
              <div className="warn" key={w}>
                {w}
              </div>
            ))}
            {props.dryRun.errors.map((e) => (
              <div className="error-text" key={e.message}>
                {e.message}
              </div>
            ))}
            <div className="table-wrap">
              <table className="preview">
                <thead>
                  <tr>
                    <th>Правило</th>
                    <th>Лист</th>
                    <th>Ячейка</th>
                    <th>Было</th>
                    <th>Станет</th>
                  </tr>
                </thead>
                <tbody>
                  {props.dryRun.writes.map((w, i) => (
                    <tr key={`${w.ruleId}-${w.address}-${i}`}>
                      <td>{w.ruleName}</td>
                      <td>{w.sheet}</td>
                      <td>{w.address}</td>
                      <td>{String(w.oldValue ?? '—')}</td>
                      <td>{String(w.newValue ?? '—')}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}
      </section>
      <section className="card">
        {props.editing ? (
          <RuleEditor
            state={state}
            rule={props.editing}
            onChange={props.setEditing}
            onCancel={() => props.setEditing(null)}
            onSave={async (rule) => {
              await api().saveRule(rule)
              props.setEditing(null)
              await props.onRefresh()
              props.onToast('success', 'Правило сохранено')
            }}
          />
        ) : (
          <div className="muted">Выберите правило или создайте новое. В конструкторе можно кликать по ячейкам предпросмотра.</div>
        )}
      </section>
    </div>
  )
}

function RuleEditor(props: {
  state: AppState
  rule: SyncRule
  onChange: (rule: SyncRule) => void
  onCancel: () => void
  onSave: (rule: SyncRule) => Promise<void>
}) {
  const rule = props.rule
  const target = props.state.targets.find((t) => t.id === rule.targetId)
  const [sourcePreview, setSourcePreview] = useState<SheetPreview | null>(null)
  const [targetPreview, setTargetPreview] = useState<SheetPreview | null>(null)
  const [sourceSheets, setSourceSheets] = useState<string[]>([])
  const [targetSheets, setTargetSheets] = useState<string[]>([])
  const [pickMode, setPickMode] = useState<'source' | 'target'>('source')

  const sourceSheet =
    rule.mode === 'cell'
      ? rule.cell?.mappings[0]?.source.split('!')[0]?.replace(/'/g, '') || sourceSheets[0]
      : rule.mode === 'range'
        ? rule.range?.sourceSheet
        : rule.keySync?.sourceSheet
  const targetSheet =
    rule.mode === 'cell'
      ? rule.cell?.mappings[0]?.target.split('!')[0]?.replace(/'/g, '') || targetSheets[0]
      : rule.mode === 'range'
        ? rule.range?.targetSheet
        : rule.keySync?.targetSheet

  useEffect(() => {
    void (async () => {
      if (props.state.central) {
        const meta = await api().inspectWorkbook(props.state.central.path)
        setSourceSheets(meta.sheets.map((s) => s.name))
      }
      if (target) {
        const meta = await api().inspectWorkbook(target.path)
        setTargetSheets(meta.sheets.map((s) => s.name))
      }
    })()
  }, [props.state.central?.path, target?.path])

  useEffect(() => {
    void (async () => {
      if (props.state.central && sourceSheet) setSourcePreview(await api().previewSheet(props.state.central.path, sourceSheet))
      if (target && targetSheet) setTargetPreview(await api().previewSheet(target.path, targetSheet))
    })()
  }, [sourceSheet, targetSheet, props.state.central?.path, target?.path])

  const patch = (next: Partial<SyncRule>) => props.onChange({ ...rule, ...next })

  return (
    <div className="field">
      <h2>Конструктор правил</h2>
      <label data-tour="tour-rule-name">
        Название
        <input value={rule.name} onChange={(e) => patch({ name: e.target.value })} />
      </label>
      <label>
        Целевая таблица
        <select value={rule.targetId} onChange={(e) => patch({ targetId: e.target.value })}>
          {props.state.targets.map((t) => (
            <option key={t.id} value={t.id}>
              {t.displayName}
            </option>
          ))}
        </select>
      </label>
      <label data-tour="tour-rule-mode">
        <span className="row">
          Режим
          <HelpTip text="Ячейка → Ячейка переносит отдельные ячейки. Диапазон / Колонки копирует строки и колонки, можно задать фильтр. Строки по ключу обновляют совпадения по ключевой колонке." />
        </span>
        <select value={rule.mode} onChange={(e) => patch({ mode: e.target.value as SyncRule['mode'] })}>
          <option value="cell">Ячейка → Ячейка</option>
          <option value="range">Диапазон / Колонки</option>
          <option value="key_sync">Синхронизация строк по ключу</option>
        </select>
      </label>

      {rule.mode === 'cell' && (
        <div className="field">
          {(rule.cell?.mappings ?? []).map((m, idx) => (
            <div className="row" key={idx}>
              <input
                placeholder="Итоги!B5"
                value={m.source}
                onChange={(e) => {
                  const mappings = [...(rule.cell?.mappings ?? [])]
                  mappings[idx] = { ...m, source: e.target.value }
                  patch({ cell: { mappings } })
                }}
              />
              <input
                placeholder="Отчёт!C12"
                value={m.target}
                onChange={(e) => {
                  const mappings = [...(rule.cell?.mappings ?? [])]
                  mappings[idx] = { ...m, target: e.target.value }
                  patch({ cell: { mappings } })
                }}
              />
            </div>
          ))}
          <button
            className="btn"
            onClick={() => patch({ cell: { mappings: [...(rule.cell?.mappings ?? []), { source: '', target: '' }] } })}
          >
            Добавить пару ячеек
          </button>
        </div>
      )}

      {rule.mode === 'range' && rule.range && (
        <div className="field">
          <label>
            Лист источника
            <select
              value={rule.range.sourceSheet}
              onChange={(e) => patch({ range: { ...rule.range!, sourceSheet: e.target.value } })}
            >
              <option value="">Выберите лист</option>
              {sourceSheets.map((s) => (
                <option key={s}>{s}</option>
              ))}
            </select>
          </label>
          <label>
            Лист назначения
            <select
              value={rule.range.targetSheet}
              onChange={(e) => patch({ range: { ...rule.range!, targetSheet: e.target.value } })}
            >
              <option value="">Выберите лист</option>
              {targetSheets.map((s) => (
                <option key={s}>{s}</option>
              ))}
            </select>
          </label>
          <label>
            Диапазон источника
            <input
              value={rule.range.sourceRange ?? ''}
              onChange={(e) => patch({ range: { ...rule.range!, sourceRange: e.target.value } })}
            />
          </label>
          <label>
            Пары колонок (A-&gt;B, C-&gt;D)
            <input
              value={rule.range.columnPairs.map((p) => `${p.source}->${p.target}`).join(', ')}
              onChange={(e) =>
                patch({
                  range: {
                    ...rule.range!,
                    columnPairs: e.target.value
                      .split(',')
                      .map((part) => part.trim())
                      .filter(Boolean)
                      .map((part) => {
                        const [source, targetCol] = part.split(/->|:/).map((x) => x.trim())
                        return { source, target: targetCol || source }
                      })
                  }
                })
              }
            />
          </label>
          <label>
            Стартовая ячейка / строка
            <input
              value={rule.range.targetStart}
              onChange={(e) => patch({ range: { ...rule.range!, targetStart: e.target.value } })}
            />
          </label>
          <label>
            Режим записи
            <select
              value={rule.range.writeMode}
              onChange={(e) => patch({ range: { ...rule.range!, writeMode: e.target.value as 'overwrite' | 'append' } })}
            >
              <option value="overwrite">Перезаписать</option>
              <option value="append">Добавить в конец</option>
            </select>
          </label>
          <div className="grid-3">
            <label>
              <span className="row">
                Фильтр: колонка
                <HelpTip text="Фильтр оставляет только строки источника, которые подходят под условие: равно, не равно, содержит, больше, меньше или не пусто." />
              </span>
              <input
                value={rule.range.filter?.column ?? ''}
                onChange={(e) =>
                  patch({
                    range: {
                      ...rule.range!,
                      filter: { column: e.target.value, op: rule.range?.filter?.op ?? 'not_empty', value: rule.range?.filter?.value }
                    }
                  })
                }
              />
            </label>
            <label>
              Условие
              <select
                value={rule.range.filter?.op ?? 'not_empty'}
                onChange={(e) =>
                  patch({
                    range: {
                      ...rule.range!,
                      filter: {
                        column: rule.range?.filter?.column ?? 'A',
                        op: e.target.value as NonNullable<SyncRule['range']>['filter'] extends infer F
                          ? F extends { op: infer O }
                            ? O
                            : never
                          : never,
                        value: rule.range?.filter?.value
                      }
                    }
                  })
                }
              >
                <option value="equals">равно</option>
                <option value="not_equals">не равно</option>
                <option value="contains">содержит</option>
                <option value="gt">больше</option>
                <option value="lt">меньше</option>
                <option value="not_empty">не пусто</option>
              </select>
            </label>
            <label>
              Значение
              <input
                value={rule.range.filter?.value ?? ''}
                onChange={(e) =>
                  patch({
                    range: {
                      ...rule.range!,
                      filter: {
                        column: rule.range?.filter?.column ?? 'A',
                        op: rule.range?.filter?.op ?? 'equals',
                        value: e.target.value
                      }
                    }
                  })
                }
              />
            </label>
          </div>
        </div>
      )}

      {rule.mode === 'key_sync' && rule.keySync && (
        <div className="field">
          <label>
            Лист источника
            <select
              value={rule.keySync.sourceSheet}
              onChange={(e) => patch({ keySync: { ...rule.keySync!, sourceSheet: e.target.value } })}
            >
              <option value="">Выберите лист</option>
              {sourceSheets.map((s) => (
                <option key={s}>{s}</option>
              ))}
            </select>
          </label>
          <label>
            Лист назначения
            <select
              value={rule.keySync.targetSheet}
              onChange={(e) => patch({ keySync: { ...rule.keySync!, targetSheet: e.target.value } })}
            >
              <option value="">Выберите лист</option>
              {targetSheets.map((s) => (
                <option key={s}>{s}</option>
              ))}
            </select>
          </label>
          <div className="grid-2">
            <label>
              <span className="row">
                Ключ источника
                <HelpTip text="Ключевая колонка, например Артикул, ID или ФИО. По ней ExcelSync Pro находит одну и ту же строку в центральной и целевой таблице." />
              </span>
              <input
                value={rule.keySync.sourceKeyColumn}
                onChange={(e) => patch({ keySync: { ...rule.keySync!, sourceKeyColumn: e.target.value } })}
              />
            </label>
            <label>
              Ключ назначения
              <input
                value={rule.keySync.targetKeyColumn}
                onChange={(e) => patch({ keySync: { ...rule.keySync!, targetKeyColumn: e.target.value } })}
              />
            </label>
          </div>
          <label>
            Колонки обновления (B-&gt;B, C-&gt;C)
            <input
              value={rule.keySync.columnMappings.map((p) => `${p.source}->${p.target}`).join(', ')}
              onChange={(e) =>
                patch({
                  keySync: {
                    ...rule.keySync!,
                    columnMappings: e.target.value
                      .split(',')
                      .map((part) => part.trim())
                      .filter(Boolean)
                      .map((part) => {
                        const [source, targetCol] = part.split(/->|:/).map((x) => x.trim())
                        return { source, target: targetCol || source }
                      })
                  }
                })
              }
            />
          </label>
          <label className="row">
            <input
              type="checkbox"
              checked={rule.keySync.appendUnmatched}
              onChange={(e) => patch({ keySync: { ...rule.keySync!, appendUnmatched: e.target.checked } })}
            />
            Добавлять новые строки, которых нет в целевой таблице
          </label>
        </div>
      )}

      <div className="row">
        <button className={`btn ${pickMode === 'source' ? 'primary' : ''}`} onClick={() => setPickMode('source')}>
          Кликать по источнику
        </button>
        <button className={`btn ${pickMode === 'target' ? 'primary' : ''}`} onClick={() => setPickMode('target')}>
          Кликать по назначению
        </button>
      </div>
      <div className="muted small">Лист источника: {sourceSheet || '—'}</div>
      {sourcePreview && (
        <PreviewTable
          preview={sourcePreview}
          onPick={(addr, col) => {
            if (pickMode !== 'source') return
            applyPick(rule, 'source', sourcePreview.sheet, addr, col, props.onChange)
          }}
        />
      )}
      <div className="muted small">Лист назначения: {targetSheet || '—'}</div>
      {targetPreview && (
        <PreviewTable
          preview={targetPreview}
          onPick={(addr, col) => {
            if (pickMode !== 'target') return
            applyPick(rule, 'target', targetPreview.sheet, addr, col, props.onChange)
          }}
        />
      )}
      <div className="row">
        <button className="btn primary" onClick={() => void props.onSave(rule)}>
          Сохранить правило
        </button>
        <button className="btn" onClick={props.onCancel}>
          Отмена
        </button>
      </div>
    </div>
  )
}

function applyPick(
  rule: SyncRule,
  side: 'source' | 'target',
  sheet: string,
  address: string,
  col: string,
  onChange: (rule: SyncRule) => void
) {
  const quoted = /[^A-Za-z0-9_]/.test(sheet) ? `'${sheet}'!${address}` : `${sheet}!${address}`
  if (rule.mode === 'cell') {
    const mappings = [...(rule.cell?.mappings ?? [{ source: '', target: '' }])]
    const last = mappings.length - 1
    mappings[last] = { ...mappings[last], [side]: quoted }
    onChange({ ...rule, cell: { mappings } })
    return
  }
  if (rule.mode === 'range' && rule.range) {
    if (side === 'source') onChange({ ...rule, range: { ...rule.range, sourceSheet: sheet, sourceRange: address } })
    else onChange({ ...rule, range: { ...rule.range, targetSheet: sheet, targetStart: address } })
    return
  }
  if (rule.mode === 'key_sync' && rule.keySync) {
    if (side === 'source') onChange({ ...rule, keySync: { ...rule.keySync, sourceSheet: sheet, sourceKeyColumn: col } })
    else onChange({ ...rule, keySync: { ...rule.keySync, targetSheet: sheet, targetKeyColumn: col } })
  }
}

function HistoryView(props: { state: AppState; onRefresh: () => Promise<void>; onToast: (kind: string, message: string) => void }) {
  return (
    <section className="card">
      <h2>
        История синхронизаций
        <HelpTip text="Перед каждой записью ExcelSync Pro сохраняет резервную копию целевой книги. Кнопка «Восстановить» возвращает файл к состоянию до синхронизации." />
      </h2>
      <div className="list">
        {props.state.history.map((entry) => (
          <div className="item" key={entry.id}>
            <div className="spread">
              <strong>{entry.message}</strong>
              <span className="muted small">{new Date(entry.at).toLocaleString('ru-RU')}</span>
            </div>
            {entry.errors.map((err) => (
              <div className="error-text" key={err}>
                {err}
              </div>
            ))}
            {entry.warnings?.map((warn) => (
              <div className="warn" key={warn}>
                {warn}
              </div>
            ))}
            <div className="row">
              {entry.backups.map((backup) => (
                <button
                  key={backup.id}
                  className="btn good"
                  onClick={async () => {
                    await api().restoreBackup(backup.backupPath, backup.targetPath)
                    await props.onRefresh()
                    props.onToast('success', `Восстановлен файл ${backup.fileName}`)
                  }}
                >
                  Восстановить {backup.fileName}
                </button>
              ))}
            </div>
          </div>
        ))}
        {props.state.history.length === 0 && <div className="muted">Пока нет записей. Выполните синхронизацию.</div>}
      </div>
    </section>
  )
}

function SettingsView(props: {
  state: AppState
  internet: InternetRuntimeStatus
  updates: UpdateStatus
  onRefresh: () => Promise<void>
  onToast: (kind: string, message: string) => void
  setInternet: (status: InternetRuntimeStatus) => void
  setUpdates: (status: UpdateStatus) => void
  onReplayTour: () => void
  customWallpaperSrc: string
  onAppearance: (next: AppearanceSettings) => Promise<void>
  onPickCustom: () => Promise<boolean>
  onClearCustom: () => Promise<void>
  onCustomFile: (file: File) => Promise<void>
}) {
  const [settings, setSettings] = useState<AppSettings>(props.state.settings ?? DEFAULT_SETTINGS)
  useEffect(() => setSettings(props.state.settings), [props.state.settings])

  const save = async (next: AppSettings) => {
    setSettings(next)
    await api().saveSettings(next)
    await props.onRefresh()
    props.setInternet(await api().internetStatus())
  }

  return (
    <div className="grid-2">
      <AppearancePanel
        appearance={normalizeAppearance(settings.appearance)}
        customSrc={props.customWallpaperSrc}
        onChange={(next) => void props.onAppearance(next)}
        onPickCustom={props.onPickCustom}
        onClearCustom={props.onClearCustom}
        onCustomFile={props.onCustomFile}
      />
      <section className="card field">
        <div className="spread">
          <h2>Основные</h2>
          <button className="btn" onClick={props.onReplayTour}>
            Обучение
          </button>
        </div>
        <div className="spread">
          <div>
            <strong>
              Автонаблюдение за центральной таблицей
              <HelpTip text="Если включить авто-слежение, ExcelSync Pro подождёт 800 мс после сохранения центральной книги и запустит включённые правила." />
            </strong>
            <div className="muted small">Синхронизация запускается через 800 мс после сохранения файла.</div>
          </div>
          <button
            data-tour="tour-autowatch"
            className={`switch ${settings.autoWatch ? 'on' : ''}`}
            onClick={() => void save({ ...settings, autoWatch: !settings.autoWatch })}
          >
            <i />
          </button>
        </div>
        <label>
          <span className="row">
            Хранить резервных копий на файл
            <HelpTip text="Сколько последних резервных копий хранить для каждой целевой книги. Старые копии удаляются автоматически." />
          </span>
          <input
            type="number"
            min={1}
            value={settings.backupRetention}
            onChange={(e) => setSettings({ ...settings, backupRetention: Number(e.target.value) || 20 })}
            onBlur={() => void save(settings)}
          />
        </label>
        <p className="muted small">Копии сохраняются в папке данных ExcelSync Pro, каталог backups.</p>
      </section>

      <section className="card field">
        <h2 data-tour="tour-updates">Обновления</h2>
        <div className="muted">{props.updates.message ?? 'Канал GitHub Releases: Johny-Silverhand/excel-sync-pro'}</div>
        {typeof props.updates.progress === 'number' && (
          <div className="progress">
            <span style={{ width: `${props.updates.progress}%` }} />
          </div>
        )}
        <label>
          Свой URL канала обновлений
          <input
            value={settings.customUpdateFeedUrl}
            onChange={(e) => setSettings({ ...settings, customUpdateFeedUrl: e.target.value })}
            onBlur={() => void save(settings)}
            placeholder="https://example.com/updates"
          />
        </label>
        <label>
          <span className="row">
            Токен GitHub для приватного репозитория
            <HelpTip text="Для закрытого репозитория укажите токен GitHub только на чтение. Он хранится локально и нужен, чтобы скачать установщик обновления." />
          </span>
          <input
            type="password"
            autoComplete="off"
            value={settings.githubUpdateToken}
            onChange={(e) => setSettings({ ...settings, githubUpdateToken: e.target.value })}
            onBlur={() => void save(settings)}
            placeholder="Только чтение, хранится локально"
          />
        </label>
        <p className="muted small">
          Нужен, если репозиторий Johny-Silverhand/excel-sync-pro закрытый. Токен сохраняется только в локальных настройках
          приложения и не попадает в журналы.
        </p>
        <div className="row">
          <button className="btn" onClick={() => void api().checkUpdates().then(props.setUpdates)}>
            Проверить обновления
          </button>
          <button className="btn" onClick={() => void api().downloadUpdate().then(props.setUpdates)}>
            Скачать
          </button>
          <button className="btn primary" onClick={() => void api().installUpdate()}>
            Установить и перезапустить
          </button>
        </div>
      </section>

      <section className="card field" style={{ gridColumn: '1 / -1' }}>
        <div className="spread">
          <h2 data-tour="tour-internet">
            Интернет-синхронизация
            <HelpTip text="По умолчанию выключена. Главный ПК отправляет зашифрованные изменения, ведомый ПК применяет их к локальным таблицам. Сервер не видит содержимое книг." />
          </h2>
          <button
            className={`switch ${settings.internet.enabled ? 'on' : ''}`}
            onClick={() =>
              void save({
                ...settings,
                internet: { ...settings.internet, enabled: !settings.internet.enabled }
              })
            }
          >
            <i />
          </button>
        </div>
        <div className="muted">По умолчанию выключена. Сервер видит только зашифрованные пакеты AES-256-GCM.</div>
        <div className={`pill ${props.internet.status === 'connected' ? 'on' : ''}`}>{props.internet.message}</div>
        <div className="grid-2">
          <label>
            Роль устройства
            <select
              value={settings.internet.role}
              onChange={(e) =>
                setSettings({
                  ...settings,
                  internet: { ...settings.internet, role: e.target.value as 'master' | 'receiver' }
                })
              }
            >
              <option value="master">Главный ПК (отправляет обновления)</option>
              <option value="receiver">Ведомый ПК (принимает и обновляет локальные таблицы)</option>
            </select>
          </label>
          <label>
            Имя устройства
            <input
              value={settings.internet.deviceName}
              onChange={(e) => setSettings({ ...settings, internet: { ...settings.internet, deviceName: e.target.value } })}
            />
          </label>
          <label>
            URL сервера синхронизации
            <input
              value={settings.internet.serverUrl}
              onChange={(e) => setSettings({ ...settings, internet: { ...settings.internet, serverUrl: e.target.value } })}
              placeholder="wss://sync.example.com"
            />
          </label>
          <label>
            Код комнаты
            <input
              value={settings.internet.roomId}
              onChange={(e) => setSettings({ ...settings, internet: { ...settings.internet, roomId: e.target.value } })}
            />
          </label>
          <label>
            Пароль комнаты
            <input
              type="password"
              value={settings.internet.passphrase}
              onChange={(e) => setSettings({ ...settings, internet: { ...settings.internet, passphrase: e.target.value } })}
            />
          </label>
        </div>
        {settings.internet.role === 'receiver' && (
          <div className="field">
            <h3>Привязка удалённых таблиц</h3>
            {props.state.targets.map((target) => (
              <label key={target.id}>
                Псевдоним «{target.alias}» → локальный файл
                <div className="row">
                  <input
                    value={settings.internet.aliasBindings[target.alias] ?? target.path}
                    onChange={(e) =>
                      setSettings({
                        ...settings,
                        internet: {
                          ...settings.internet,
                          aliasBindings: { ...settings.internet.aliasBindings, [target.alias]: e.target.value }
                        }
                      })
                    }
                  />
                  <button
                    className="btn"
                    onClick={async () => {
                      const path = await api().openWorkbook('write')
                      if (!path) return
                      setSettings({
                        ...settings,
                        internet: {
                          ...settings.internet,
                          aliasBindings: { ...settings.internet.aliasBindings, [target.alias]: path }
                        }
                      })
                    }}
                  >
                    Обзор
                  </button>
                </div>
              </label>
            ))}
          </div>
        )}
        <div className="row">
          <button
            className="btn"
            onClick={async () => {
              const rnd = await api().randomRoom()
              setSettings({ ...settings, internet: { ...settings.internet, roomId: rnd.roomId, passphrase: rnd.passphrase } })
            }}
          >
            Сгенерировать комнату
          </button>
          <button className="btn primary" onClick={() => void save(settings)}>
            Сохранить
          </button>
          <button
            className="btn"
            onClick={async () => {
              const result = await api().testInternet()
              props.onToast(result.ok ? 'success' : 'error', result.message)
            }}
          >
            Проверить соединение
          </button>
        </div>
      </section>
    </div>
  )
}

function PreviewTable(props: { preview: SheetPreview; onPick?: (address: string, col: string) => void }) {
  const letters = useMemo(() => props.preview.headers, [props.preview.headers])
  return (
    <div className="table-wrap">
      <table className="preview">
        <thead>
          <tr>
            <th></th>
            {letters.map((col) => (
              <th key={col} onClick={() => props.onPick?.(`${col}1`, col)}>
                {col}
              </th>
            ))}
          </tr>
        </thead>
        <tbody>
          {props.preview.rows.map((row, r) => (
            <tr key={r}>
              <th>{r + 1}</th>
              {row.map((cell, c) => (
                <td key={c} onClick={() => props.onPick?.(`${letters[c]}${r + 1}`, letters[c])}>
                  {cell ?? ''}
                </td>
              ))}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  )
}

function readFileAsDataUrl(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader()
    reader.onload = () => resolve(String(reader.result ?? ''))
    reader.onerror = () => reject(reader.error)
    reader.readAsDataURL(file)
  })
}

function modeLabel(mode: SyncRule['mode']): string {
  if (mode === 'cell') return 'Ячейка → Ячейка'
  if (mode === 'range') return 'Диапазон / Колонки'
  return 'По ключу'
}
