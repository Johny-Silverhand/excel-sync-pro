import { mkdtemp, readFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { atomicWriteJson, readJsonFile } from '../src/shared/json-store'
import {
  applyDemoProject,
  createProject,
  deleteProject,
  migrateState,
  persistedState,
  renameProject,
  switchProject
} from '../src/shared/projects'
import { DEFAULT_SETTINGS, emptyState, type AppState } from '../src/shared/types'

describe('multi-project config', () => {
  it('migrates a legacy v1.0.0/v1.0.1 single-project config without losing data', () => {
    const legacy = {
      central: { path: 'D:\\Учёт\\Центральный_учёт.xlsx' },
      targets: [{ id: 't1', path: 'D:\\Учёт\\Склад.xlsx', displayName: 'Склад', enabled: true, alias: 'sklad' }],
      rules: [
        {
          id: 'r1',
          name: 'Остатки',
          enabled: true,
          targetId: 't1',
          mode: 'cell',
          cell: { mappings: [{ source: 'Итоги!B5', target: 'Отчёт!C7' }] }
        }
      ],
      history: [
        {
          id: 'h1',
          at: '2026-01-01T00:00:00.000Z',
          trigger: 'manual',
          ok: true,
          message: 'ok',
          writesApplied: 2,
          backups: [],
          errors: []
        }
      ],
      settings: { ...DEFAULT_SETTINGS, autoWatch: true, onboardingCompleted: true }
    }

    const migrated = migrateState(legacy)
    expect(migrated.projects).toHaveLength(1)
    expect(migrated.activeProjectId).toBe('default')
    expect(migrated.projects[0]).toMatchObject({
      id: 'default',
      name: 'Основной проект',
      autoWatch: true
    })
    expect(migrated.central?.path).toBe('D:\\Учёт\\Центральный_учёт.xlsx')
    expect(migrated.targets[0]?.displayName).toBe('Склад')
    expect(migrated.rules[0]?.name).toBe('Остатки')
    expect(migrated.history[0]?.id).toBe('h1')
    expect(migrated.settings.onboardingCompleted).toBe(true)
    expect(migrated.settings.autoWatch).toBe(true)
  })

  it('creates, switches, renames and deletes independent projects', () => {
    let state = emptyState()
    state = persistedState({
      ...state,
      central: { path: 'D:\\main.xlsx' },
      targets: [{ id: 't-main', path: 'D:\\t.xlsx', displayName: 'Цель', enabled: true, alias: 'main' }]
    })
    state = createProject(state, 'Склад', 'p-sklad')
    expect(state.projects.map((project) => project.name)).toEqual(['Основной проект', 'Склад'])
    expect(state.activeProjectId).toBe('p-sklad')
    expect(state.central).toBeNull()
    expect(state.targets).toEqual([])

    state = persistedState({
      ...state,
      central: { path: 'D:\\sklad.xlsx' },
      settings: { ...state.settings, autoWatch: true }
    })
    state = switchProject(state, 'default')
    expect(state.central?.path).toBe('D:\\main.xlsx')
    expect(state.targets[0]?.id).toBe('t-main')
    expect(state.settings.autoWatch).toBe(false)

    state = switchProject(state, 'p-sklad')
    expect(state.central?.path).toBe('D:\\sklad.xlsx')
    expect(state.settings.autoWatch).toBe(true)

    state = renameProject(state, 'p-sklad', 'Отчётность')
    expect(state.projects.find((project) => project.id === 'p-sklad')?.name).toBe('Отчётность')

    state = deleteProject(state, 'p-sklad')
    expect(state.projects).toHaveLength(1)
    expect(state.activeProjectId).toBe('default')
    expect(state.central?.path).toBe('D:\\main.xlsx')
    expect(() => deleteProject(state, 'default')).toThrow(/единственный проект/)
  })

  it('creates a demo project without clobbering the user project', () => {
    let state = persistedState({
      ...emptyState(),
      central: { path: 'D:\\real.xlsx' },
      targets: [{ id: 'real', path: 'D:\\real-target.xlsx', displayName: 'Боевая', enabled: true, alias: 'real' }]
    })
    state = applyDemoProject(
      state,
      {
        central: { path: 'D:\\demo.xlsx' },
        targets: [{ id: 'demo-t', path: 'D:\\demo-target.xlsx', displayName: 'Демо цель', enabled: true, alias: 'demo' }],
        rules: []
      },
      'demo-1'
    )
    expect(state.projects).toHaveLength(2)
    expect(state.projects.find((project) => project.id === 'default')?.central?.path).toBe('D:\\real.xlsx')
    expect(state.activeProjectId).toBe('demo-1')
    expect(state.central?.path).toBe('D:\\demo.xlsx')
  })

  it('persists migrated projects to the JSON config store', async () => {
    const dir = await mkdtemp(join(tmpdir(), 'excelsync-projects-'))
    const file = join(dir, 'state.json')
    await atomicWriteJson(file, {
      central: { path: 'D:\\legacy.xlsx' },
      targets: [],
      rules: [],
      history: [],
      settings: DEFAULT_SETTINGS
    })
    const loaded = migrateState(await readJsonFile(file, emptyState()))
    expect(loaded.projects[0]?.central?.path).toBe('D:\\legacy.xlsx')
    const next = createProject(loaded, 'Склад', 'p2')
    await atomicWriteJson(file, persistedState(next))
    const saved = JSON.parse(await readFile(file, 'utf8')) as AppState
    expect(saved.projects).toHaveLength(2)
    expect(saved.activeProjectId).toBe('p2')
  })
})
