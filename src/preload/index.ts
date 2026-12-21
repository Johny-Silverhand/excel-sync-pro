import { contextBridge, ipcRenderer } from 'electron'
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
} from '../shared/types'

const api = {
  getState: (): Promise<AppState> => ipcRenderer.invoke('state:get'),
  openWorkbook: (kind?: 'read' | 'write'): Promise<string | null> => ipcRenderer.invoke('dialog:openWorkbook', kind),
  inspectWorkbook: (filePath: string): Promise<WorkbookMeta> => ipcRenderer.invoke('workbook:inspect', filePath),
  previewSheet: (filePath: string, sheet: string): Promise<SheetPreview> =>
    ipcRenderer.invoke('workbook:preview', filePath, sheet),
  loadCentralSheet: (filePath: string, sheet: string, maxRows?: number): Promise<CentralSheetView> =>
    ipcRenderer.invoke('central:loadSheet', filePath, sheet, maxRows),
  saveCentralSheet: (request: CentralSaveRequest): Promise<CentralSaveResult> =>
    ipcRenderer.invoke('central:save', request),
  setCentral: (filePath: string): Promise<{ state: AppState; meta: WorkbookMeta }> =>
    ipcRenderer.invoke('central:set', filePath),
  addTarget: (filePath: string, displayName?: string): Promise<AppState> =>
    ipcRenderer.invoke('target:add', filePath, displayName),
  updateTarget: (id: string, patch: Partial<TargetWorkbook>): Promise<AppState> =>
    ipcRenderer.invoke('target:update', id, patch),
  removeTarget: (id: string): Promise<AppState> => ipcRenderer.invoke('target:remove', id),
  saveRule: (rule: SyncRule): Promise<AppState> => ipcRenderer.invoke('rule:save', rule),
  deleteRule: (id: string): Promise<AppState> => ipcRenderer.invoke('rule:delete', id),
  dryRun: (request?: SyncRequest): Promise<DryRunResult> => ipcRenderer.invoke('sync:dryRun', request ?? {}),
  syncNow: (request?: SyncRequest): Promise<SyncResult> => ipcRenderer.invoke('sync:run', request ?? {}),
  restoreBackup: (backupPath: string, targetPath: string): Promise<AppState> =>
    ipcRenderer.invoke('history:restore', backupPath, targetPath),
  createDemo: (): Promise<AppState> => ipcRenderer.invoke('demo:create'),
  createProject: (name: string): Promise<AppState> => ipcRenderer.invoke('project:create', name),
  switchProject: (projectId: string): Promise<AppState> => ipcRenderer.invoke('project:switch', projectId),
  renameProject: (projectId: string, name: string): Promise<AppState> =>
    ipcRenderer.invoke('project:rename', projectId, name),
  deleteProject: (projectId: string): Promise<AppState> => ipcRenderer.invoke('project:delete', projectId),
  saveSettings: (settings: AppSettings): Promise<AppState> => ipcRenderer.invoke('settings:save', settings),
  pickCustomWallpaper: (): Promise<{ state: AppState; dataUrl: string; path: string } | null> =>
    ipcRenderer.invoke('appearance:pickWallpaper'),
  loadCustomWallpaper: (): Promise<string | null> => ipcRenderer.invoke('appearance:loadWallpaper'),
  clearCustomWallpaper: (): Promise<AppState> => ipcRenderer.invoke('appearance:clearWallpaper'),
  openPath: (filePath: string): Promise<string> => ipcRenderer.invoke('fs:openPath', filePath),
  showInFolder: (filePath: string): Promise<void> => ipcRenderer.invoke('fs:showInFolder', filePath),
  internetStatus: (): Promise<InternetRuntimeStatus> => ipcRenderer.invoke('internet:status'),
  testInternet: (): Promise<{ ok: boolean; message: string }> => ipcRenderer.invoke('internet:test'),
  randomRoom: (): Promise<{ roomId: string; passphrase: string }> => ipcRenderer.invoke('internet:randomRoom'),
  updateStatus: (): Promise<UpdateStatus> => ipcRenderer.invoke('updates:status'),
  checkUpdates: (): Promise<UpdateStatus> => ipcRenderer.invoke('updates:check'),
  downloadUpdate: (): Promise<UpdateStatus> => ipcRenderer.invoke('updates:download'),
  installUpdate: (): Promise<void> => ipcRenderer.invoke('updates:install'),
  minimize: (): Promise<void> => ipcRenderer.invoke('window:minimize'),
  maximize: (): Promise<boolean> => ipcRenderer.invoke('window:maximize'),
  close: (): Promise<void> => ipcRenderer.invoke('window:close'),
  isMaximized: (): Promise<boolean> => ipcRenderer.invoke('window:isMaximized'),
  onStateChanged: (cb: () => void) => subscribe('state:changed', cb),
  onCentralChanged: (cb: () => void) => subscribe('central:changed', cb),
  onInternetStatus: (cb: (status: InternetRuntimeStatus) => void) => subscribe('internet:status', cb),
  onUpdateStatus: (cb: (status: UpdateStatus) => void) => subscribe('updates:status', cb),
  onSyncFinished: (cb: (result: SyncResult) => void) => subscribe('sync:finished', cb),
  onToast: (cb: (toast: { kind: string; message: string }) => void) => subscribe('toast', cb),
  onMaximized: (cb: (value: boolean) => void) => subscribe('window:maximized', cb)
}

function subscribe<T>(channel: string, cb: (payload: T) => void): () => void {
  const listener = (_event: unknown, payload: T) => cb(payload)
  ipcRenderer.on(channel, listener)
  return () => ipcRenderer.removeListener(channel, listener)
}

contextBridge.exposeInMainWorld('excelSync', api)

export type ExcelSyncApi = typeof api
