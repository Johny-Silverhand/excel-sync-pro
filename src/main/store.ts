import { emptyState, type AppState } from '../shared/types'
import { migrateState, persistedState } from '../shared/projects'
import { atomicWriteJson, readJsonFile } from '../shared/json-store'
import { stateFile } from './paths'

let cache: AppState | null = null

export async function loadState(): Promise<AppState> {
  if (cache) return cache
  const loaded = await readJsonFile<unknown>(stateFile(), emptyState())
  cache = migrateState(loaded)
  return cache
}

export async function saveState(next: AppState): Promise<AppState> {
  cache = persistedState(next)
  await atomicWriteJson(stateFile(), cache)
  return cache
}

export async function updateState(mutator: (state: AppState) => AppState | void): Promise<AppState> {
  const current = structuredClone(await loadState())
  const result = mutator(current) ?? current
  return saveState(result)
}
