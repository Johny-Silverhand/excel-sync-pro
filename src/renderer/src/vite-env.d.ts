/// <reference types="vite/client" />

declare module '*.svg' {
  const src: string
  export default src
}

import type { ExcelSyncApi } from './api-types'

declare global {
  interface Window {
    excelSync: ExcelSyncApi
  }
}
