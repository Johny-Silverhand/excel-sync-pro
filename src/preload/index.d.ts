import type { ExcelSyncApi } from '../renderer/src/api-types'

declare global {
  interface Window {
    excelSync: ExcelSyncApi
  }
}

export {}
