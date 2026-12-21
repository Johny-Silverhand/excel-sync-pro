import { createMockApi } from './mock'
import type { ExcelSyncApi } from './api-types'

export function ensureApi(): void {
  if (!window.excelSync) {
    window.excelSync = createMockApi() as unknown as ExcelSyncApi
  }
}

export function api(): ExcelSyncApi {
  ensureApi()
  return window.excelSync
}
