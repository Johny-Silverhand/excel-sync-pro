import { emptyState, type AppState } from '../shared/types'
import { atomicWriteJson, readJsonFile } from '../shared/json-store'
import { stateFile } from './paths'

let cache: AppState | null = null

export async function loadState(): Promise<AppState> {
  if (cache) return cache
  const loaded = await readJsonFile<AppState>(stateFile(), emptyState())
  cache = {
    ...emptyState(),
    ...loaded,
    settings: {
      ...emptyState().settings,
      ...loaded.settings,
      internet: {
        ...emptyState().settings.internet,
        ...loaded.settings?.internet
      }
    },
    targets: loaded.targets ?? [],
    rules: loaded.rules ?? [],
    history: loaded.history ?? []
  }
  return cache
}

export async function saveState(next: AppState): Promise<AppState> {
  cache = next
  await atomicWriteJson(stateFile(), next)
  return next
}

export async function updateState(mutator: (state: AppState) => AppState | void): Promise<AppState> {
  const current = structuredClone(await loadState())
  const result = mutator(current) ?? current
  return saveState(result)
}
