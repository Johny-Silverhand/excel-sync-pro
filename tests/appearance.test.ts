import { mkdtemp, readFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { normalizeAppearance, nextTheme } from '../src/shared/appearance'
import { atomicWriteJson, readJsonFile } from '../src/shared/json-store'
import { migrateState, persistedState } from '../src/shared/projects'
import { DEFAULT_APPEARANCE, DEFAULT_SETTINGS, emptyState, type AppState } from '../src/shared/types'

describe('appearance config', () => {
  it('defaults to the current neon glass theme and no wallpaper', () => {
    expect(DEFAULT_SETTINGS.appearance).toEqual(DEFAULT_APPEARANCE)
    expect(emptyState().settings.appearance.theme).toBe('neon-glass')
    expect(emptyState().settings.appearance.wallpaper).toBe('none')
    expect(emptyState().settings.appearance.wallpaperOpacity).toBe(62)
    expect(emptyState().settings.appearance.glassBlur).toBe(18)
  })

  it('fills missing appearance fields when migrating an older config', () => {
    const migrated = migrateState({
      central: { path: 'D:\\legacy.xlsx' },
      targets: [],
      rules: [],
      history: [],
      settings: {
        autoWatch: false,
        backupRetention: 20,
        customUpdateFeedUrl: '',
        githubUpdateToken: '',
        onboardingCompleted: true
      }
    })
    expect(migrated.settings.appearance).toEqual(DEFAULT_APPEARANCE)
    expect(migrated.settings.onboardingCompleted).toBe(true)
  })

  it('clamps wallpaper opacity and glass blur and rejects unknown theme ids', () => {
    expect(
      normalizeAppearance({
        theme: 'nope' as never,
        wallpaper: 'aurora',
        wallpaperOpacity: 140,
        glassBlur: 2
      })
    ).toMatchObject({
      theme: 'neon-glass',
      wallpaper: 'aurora',
      wallpaperOpacity: 100,
      glassBlur: 4
    })
    expect(nextTheme('royal-violet')).toBe('neon-glass')
  })

  it('persists theme, wallpaper, opacity and glass blur in the JSON config store', async () => {
    const dir = await mkdtemp(join(tmpdir(), 'excelsync-appearance-'))
    const file = join(dir, 'state.json')
    const next = persistedState({
      ...emptyState(),
      settings: {
        ...emptyState().settings,
        appearance: {
          theme: 'emerald',
          wallpaper: 'nebula',
          customWallpaperPath: '',
          customWallpaperDataUrl: '',
          wallpaperOpacity: 44,
          glassBlur: 22
        }
      }
    })
    await atomicWriteJson(file, next)
    const loaded = migrateState(await readJsonFile(file, emptyState()))
    expect(loaded.settings.appearance.theme).toBe('emerald')
    expect(loaded.settings.appearance.wallpaper).toBe('nebula')
    expect(loaded.settings.appearance.wallpaperOpacity).toBe(44)
    expect(loaded.settings.appearance.glassBlur).toBe(22)

    const saved = JSON.parse(await readFile(file, 'utf8')) as AppState
    expect(saved.settings.appearance.theme).toBe('emerald')
  })
})
