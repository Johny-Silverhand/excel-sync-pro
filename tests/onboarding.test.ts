import { mkdtemp, readFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { atomicWriteJson, readJsonFile } from '../src/shared/json-store'
import { DEFAULT_SETTINGS, emptyState, type AppState } from '../src/shared/types'

describe('onboarding persistence', () => {
  it('defaults onboardingCompleted to false', () => {
    expect(DEFAULT_SETTINGS.onboardingCompleted).toBe(false)
    expect(emptyState().settings.onboardingCompleted).toBe(false)
  })

  it('persists onboardingCompleted in the JSON config store', async () => {
    const dir = await mkdtemp(join(tmpdir(), 'excelsync-onboarding-'))
    const file = join(dir, 'state.json')
    const initial = await readJsonFile<AppState>(file, emptyState())
    expect(initial.settings.onboardingCompleted).toBe(false)

    const next = emptyState()
    next.settings.onboardingCompleted = true
    await atomicWriteJson(file, next)

    const loaded = JSON.parse(await readFile(file, 'utf8')) as AppState
    expect(loaded.settings.onboardingCompleted).toBe(true)
  })
})
