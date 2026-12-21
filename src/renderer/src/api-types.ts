import type {
  AppSettings,
  AppState,
  DryRunResult,
  InternetRuntimeStatus,
  CentralSaveRequest,
  CentralSaveResult,
  CentralSheetView,
  SheetPreview,
  SyncRequest,
  SyncResult,
  SyncRule,
  TargetWorkbook,
  UpdateStatus,
  WorkbookMeta
} from '../../shared/types'

export interface ExcelSyncApi {
  getState: () => Promise<AppState>
  openWorkbook: (kind?: 'read' | 'write') => Promise<string | null>
  inspectWorkbook: (filePath: string) => Promise<WorkbookMeta>
  previewSheet: (filePath: string, sheet: string) => Promise<SheetPreview>
  loadCentralSheet: (filePath: string, sheet: string, maxRows?: number) => Promise<CentralSheetView>
  saveCentralSheet: (request: CentralSaveRequest) => Promise<CentralSaveResult>
  setCentral: (filePath: string) => Promise<{ state: AppState; meta: WorkbookMeta }>
  addTarget: (filePath: string, displayName?: string) => Promise<AppState>
  updateTarget: (id: string, patch: Partial<TargetWorkbook>) => Promise<AppState>
  removeTarget: (id: string) => Promise<AppState>
  saveRule: (rule: SyncRule) => Promise<AppState>
  deleteRule: (id: string) => Promise<AppState>
  dryRun: (request?: SyncRequest) => Promise<DryRunResult>
  syncNow: (request?: SyncRequest) => Promise<SyncResult>
  restoreBackup: (backupPath: string, targetPath: string) => Promise<AppState>
  createDemo: () => Promise<AppState>
  createProject: (name: string) => Promise<AppState>
  switchProject: (projectId: string) => Promise<AppState>
  renameProject: (projectId: string, name: string) => Promise<AppState>
  deleteProject: (projectId: string) => Promise<AppState>
  saveSettings: (settings: AppSettings) => Promise<AppState>
  pickCustomWallpaper: () => Promise<{ state: AppState; dataUrl: string; path: string } | null>
  loadCustomWallpaper: () => Promise<string | null>
  clearCustomWallpaper: () => Promise<AppState>
  openPath: (filePath: string) => Promise<string>
  showInFolder: (filePath: string) => Promise<void>
  internetStatus: () => Promise<InternetRuntimeStatus>
  testInternet: () => Promise<{ ok: boolean; message: string }>
  randomRoom: () => Promise<{ roomId: string; passphrase: string }>
  updateStatus: () => Promise<UpdateStatus>
  checkUpdates: () => Promise<UpdateStatus>
  downloadUpdate: () => Promise<UpdateStatus>
  installUpdate: () => Promise<void>
  minimize: () => Promise<void>
  maximize: () => Promise<boolean>
  close: () => Promise<void>
  isMaximized: () => Promise<boolean>
  onStateChanged: (cb: () => void) => () => void
  onCentralChanged: (cb: () => void) => () => void
  onInternetStatus: (cb: (status: InternetRuntimeStatus) => void) => () => void
  onUpdateStatus: (cb: (status: UpdateStatus) => void) => () => void
  onSyncFinished: (cb: (result: SyncResult) => void) => () => void
  onToast: (cb: (toast: { kind: string; message: string }) => void) => () => void
  onMaximized: (cb: (value: boolean) => void) => () => void
}
