export type SyncMode = 'cell' | 'range' | 'key_sync'
export type WriteMode = 'overwrite' | 'append'
export type FilterOp = 'equals' | 'not_equals' | 'contains' | 'gt' | 'lt' | 'not_empty'
export type DeviceRole = 'master' | 'receiver'
export type InternetStatus = 'disabled' | 'disconnected' | 'connecting' | 'connected' | 'error'

export interface CellMapping {
  source: string
  target: string
}

export interface ColumnPair {
  source: string
  target: string
}

export interface RowFilter {
  column: string
  op: FilterOp
  value?: string
}

export interface CellRuleConfig {
  mappings: CellMapping[]
}

export interface RangeRuleConfig {
  sourceSheet: string
  targetSheet: string
  sourceRange?: string
  columnPairs: ColumnPair[]
  targetStart: string
  filter?: RowFilter
  writeMode: WriteMode
}

export interface KeySyncRuleConfig {
  sourceSheet: string
  targetSheet: string
  sourceKeyColumn: string
  targetKeyColumn: string
  columnMappings: ColumnPair[]
  appendUnmatched: boolean
  sourceHeaderRow: number
  targetHeaderRow: number
}

export interface SyncRule {
  id: string
  name: string
  enabled: boolean
  targetId: string
  mode: SyncMode
  cell?: CellRuleConfig
  range?: RangeRuleConfig
  keySync?: KeySyncRuleConfig
}

export interface TargetWorkbook {
  id: string
  path: string
  displayName: string
  enabled: boolean
  alias: string
}

export interface CentralWorkbook {
  path: string
}

export interface SheetMeta {
  name: string
  rowCount: number
  colCount: number
}

export interface WorkbookMeta {
  path: string
  name: string
  lastModified: string
  size: number
  format?: 'xlsx' | 'xlsm' | 'xls'
  hasMacros?: boolean
  sheets: SheetMeta[]
}

export interface SheetPreview {
  sheet: string
  headers: string[]
  rows: Array<Array<string | number | boolean | null>>
  startRow: number
  startCol: number
  rowCount: number
  colCount: number
}

export interface CentralSheetView {
  sheet: string
  headers: string[]
  displayRows: Array<Array<string | number | boolean | null>>
  rawRows: string[][]
  rowCount: number
  colCount: number
  loadedRows: number
  loadedCols: number
}

export interface CentralSaveRequest {
  sheet: string
  cells: Array<{ row: number; col: number; raw: string }>
  addedRows: string[][]
  deletedRows: number[]
}

export interface CentralSaveResult {
  ok: boolean
  locked?: boolean
  message: string
  warnings: string[]
  backupPath?: string
}

export interface PlannedWrite {
  ruleId: string
  ruleName: string
  targetId: string
  targetName: string
  targetPath: string
  sheet: string
  address: string
  row?: number
  oldValue: string | number | boolean | null
  newValue: string | number | boolean | null
  valueKind?: 'date' | 'number' | 'boolean' | 'string' | 'empty'
  kind: 'update' | 'append'
}

export interface DryRunResult {
  writes: PlannedWrite[]
  skipped: Array<{ ruleId: string; reason: string }>
  errors: Array<{ ruleId?: string; targetId?: string; message: string }>
  warnings: string[]
}

export interface SyncLogEntry {
  id: string
  at: string
  trigger: 'manual' | 'watch' | 'rule' | 'target' | 'internet'
  ok: boolean
  message: string
  writesApplied: number
  backups: BackupRecord[]
  errors: string[]
  warnings?: string[]
}

export interface BackupRecord {
  id: string
  targetId: string
  targetPath: string
  backupPath: string
  createdAt: string
  fileName: string
}

export interface InternetSyncSettings {
  enabled: boolean
  role: DeviceRole
  serverUrl: string
  roomId: string
  passphrase: string
  deviceName: string
  aliasBindings: Record<string, string>
}

export type ThemeId = 'neon-glass' | 'light' | 'oled-black' | 'emerald' | 'cyber-sunset' | 'royal-violet'
export type WallpaperId = 'none' | 'aurora' | 'synthwave' | 'liquid' | 'mountains' | 'crystals' | 'nebula' | 'custom'

export interface AppearanceSettings {
  theme: ThemeId
  wallpaper: WallpaperId
  customWallpaperPath: string
  customWallpaperDataUrl: string
  wallpaperOpacity: number
  glassBlur: number
}

export interface AppSettings {
  autoWatch: boolean
  backupRetention: number
  customUpdateFeedUrl: string
  githubUpdateToken: string
  onboardingCompleted: boolean
  appearance: AppearanceSettings
  internet: InternetSyncSettings
}

export interface Project {
  id: string
  name: string
  central: CentralWorkbook | null
  targets: TargetWorkbook[]
  rules: SyncRule[]
  autoWatch: boolean
  history: SyncLogEntry[]
  demo?: boolean
}

export interface AppState {
  projects: Project[]
  activeProjectId: string
  central: CentralWorkbook | null
  targets: TargetWorkbook[]
  rules: SyncRule[]
  settings: AppSettings
  history: SyncLogEntry[]
}

export interface SyncRequest {
  ruleIds?: string[]
  targetIds?: string[]
  trigger?: SyncLogEntry['trigger']
  dryRun?: boolean
}

export interface SyncResult {
  ok: boolean
  dryRun: boolean
  writes: PlannedWrite[]
  applied: number
  errors: string[]
  warnings: string[]
  locked?: boolean
  log?: SyncLogEntry
}

export interface UpdateStatus {
  state: 'idle' | 'checking' | 'available' | 'not-available' | 'downloading' | 'downloaded' | 'error'
  version?: string
  progress?: number
  message?: string
}

export interface InternetRuntimeStatus {
  status: InternetStatus
  message: string
  peers: number
  lastError?: string
}

export const THEME_IDS: ThemeId[] = ['neon-glass', 'light', 'oled-black', 'emerald', 'cyber-sunset', 'royal-violet']
export const WALLPAPER_IDS: WallpaperId[] = [
  'none',
  'aurora',
  'synthwave',
  'liquid',
  'mountains',
  'crystals',
  'nebula',
  'custom'
]

export const DEFAULT_APPEARANCE: AppearanceSettings = {
  theme: 'neon-glass',
  wallpaper: 'none',
  customWallpaperPath: '',
  customWallpaperDataUrl: '',
  wallpaperOpacity: 62,
  glassBlur: 18
}

export const DEFAULT_SETTINGS: AppSettings = {
  autoWatch: false,
  backupRetention: 20,
  customUpdateFeedUrl: '',
  githubUpdateToken: '',
  onboardingCompleted: false,
  appearance: structuredClone(DEFAULT_APPEARANCE),
  internet: {
    enabled: false,
    role: 'master',
    serverUrl: 'ws://127.0.0.1:8787',
    roomId: '',
    passphrase: '',
    deviceName: '',
    aliasBindings: {}
  }
}

export const DEFAULT_PROJECT_ID = 'default'
export const DEFAULT_PROJECT_NAME = 'Основной проект'
export const DEMO_PROJECT_NAME = 'Демо-проект'

export function emptyProject(id = DEFAULT_PROJECT_ID, name = DEFAULT_PROJECT_NAME): Project {
  return {
    id,
    name,
    central: null,
    targets: [],
    rules: [],
    autoWatch: false,
    history: []
  }
}

export function emptyState(): AppState {
  const project = emptyProject()
  return {
    projects: [project],
    activeProjectId: project.id,
    central: null,
    targets: [],
    rules: [],
    settings: structuredClone(DEFAULT_SETTINGS),
    history: []
  }
}
