import { normalizeAppearance } from './appearance'
import {
  DEFAULT_PROJECT_ID,
  DEFAULT_PROJECT_NAME,
  DEFAULT_SETTINGS,
  DEMO_PROJECT_NAME,
  emptyProject,
  emptyState,
  type AppSettings,
  type AppState,
  type CentralWorkbook,
  type Project,
  type SyncLogEntry,
  type SyncRule,
  type TargetWorkbook
} from './types'

interface LegacyState {
  projects?: Project[]
  activeProjectId?: string
  central?: CentralWorkbook | null
  targets?: TargetWorkbook[]
  rules?: SyncRule[]
  history?: SyncLogEntry[]
  settings?: Partial<AppSettings> & {
    internet?: Partial<AppSettings['internet']>
    appearance?: Partial<AppSettings['appearance']>
  }
}

export function migrateState(raw: unknown): AppState {
  const loaded = (raw ?? {}) as LegacyState
  const settings = mergeSettings(loaded.settings)
  const projects = Array.isArray(loaded.projects)
    ? loaded.projects.map(normalizeProject).filter((project) => project.id)
    : []

  if (projects.length === 0) {
    projects.push({
      id: DEFAULT_PROJECT_ID,
      name: DEFAULT_PROJECT_NAME,
      central: loaded.central ?? null,
      targets: loaded.targets ?? [],
      rules: loaded.rules ?? [],
      autoWatch: Boolean(loaded.settings?.autoWatch ?? settings.autoWatch),
      history: loaded.history ?? []
    })
  }

  const activeProjectId =
    loaded.activeProjectId && projects.some((project) => project.id === loaded.activeProjectId)
      ? loaded.activeProjectId
      : projects[0].id

  return hydrateActiveProject({
    projects,
    activeProjectId,
    central: null,
    targets: [],
    rules: [],
    settings,
    history: []
  })
}

export function flushActiveProject(state: AppState): AppState {
  const projects = ensureProjects(state)
  const active = projects.find((project) => project.id === state.activeProjectId) ?? projects[0]
  active.central = state.central ?? null
  active.targets = state.targets ?? []
  active.rules = state.rules ?? []
  active.history = state.history ?? []
  active.autoWatch = Boolean(state.settings?.autoWatch)
  state.projects = projects
  state.activeProjectId = active.id
  return state
}

export function hydrateActiveProject(state: AppState): AppState {
  const projects = ensureProjects(state)
  const active = projects.find((project) => project.id === state.activeProjectId) ?? projects[0]
  state.projects = projects
  state.activeProjectId = active.id
  state.central = active.central ?? null
  state.targets = active.targets ?? []
  state.rules = active.rules ?? []
  state.history = active.history ?? []
  state.settings = mergeSettings(state.settings)
  state.settings.autoWatch = Boolean(active.autoWatch)
  return state
}

export function createProject(state: AppState, name: string, id: string): AppState {
  flushActiveProject(state)
  const project = emptyProject(id, name.trim() || 'Новый проект')
  state.projects = [...ensureProjects(state), project]
  state.activeProjectId = project.id
  return hydrateActiveProject(state)
}

export function switchProject(state: AppState, projectId: string): AppState {
  flushActiveProject(state)
  if (!state.projects.some((project) => project.id === projectId)) {
    throw new Error('Проект не найден')
  }
  state.activeProjectId = projectId
  return hydrateActiveProject(state)
}

export function renameProject(state: AppState, projectId: string, name: string): AppState {
  flushActiveProject(state)
  const project = state.projects.find((item) => item.id === projectId)
  if (!project) throw new Error('Проект не найден')
  const next = name.trim()
  if (!next) throw new Error('Введите название проекта')
  project.name = next
  return hydrateActiveProject(state)
}

export function deleteProject(state: AppState, projectId: string): AppState {
  flushActiveProject(state)
  if (state.projects.length <= 1) {
    throw new Error('Нельзя удалить единственный проект')
  }
  const nextProjects = state.projects.filter((project) => project.id !== projectId)
  if (nextProjects.length === state.projects.length) throw new Error('Проект не найден')
  state.projects = nextProjects
  if (state.activeProjectId === projectId) {
    state.activeProjectId = nextProjects[0].id
  }
  return hydrateActiveProject(state)
}

export function applyDemoProject(
  state: AppState,
  demo: {
    central: CentralWorkbook
    targets: TargetWorkbook[]
    rules: SyncRule[]
  },
  demoId: string
): AppState {
  flushActiveProject(state)
  let project = state.projects.find((item) => item.demo)
  if (!project) {
    project = emptyProject(demoId, DEMO_PROJECT_NAME)
    project.demo = true
    state.projects = [...state.projects, project]
  }
  project.name = DEMO_PROJECT_NAME
  project.demo = true
  project.central = demo.central
  project.targets = demo.targets
  project.rules = demo.rules
  project.history = project.history ?? []
  state.activeProjectId = project.id
  return hydrateActiveProject(state)
}

function ensureProjects(state: AppState): Project[] {
  if (Array.isArray(state.projects) && state.projects.length > 0) {
    state.projects = state.projects.map(normalizeProject)
    return state.projects
  }
  const migrated = migrateState(state)
  state.projects = migrated.projects
  state.activeProjectId = migrated.activeProjectId
  return state.projects
}

function normalizeProject(project: Partial<Project> | null | undefined): Project {
  const fallback = emptyProject(project?.id || DEFAULT_PROJECT_ID, project?.name || DEFAULT_PROJECT_NAME)
  return {
    ...fallback,
    ...project,
    id: project?.id || fallback.id,
    name: project?.name?.trim() || fallback.name,
    central: project?.central ?? null,
    targets: project?.targets ?? [],
    rules: project?.rules ?? [],
    autoWatch: Boolean(project?.autoWatch),
    history: project?.history ?? [],
    demo: Boolean(project?.demo)
  }
}

function mergeSettings(settings?: LegacyState['settings']): AppSettings {
  const base = structuredClone(DEFAULT_SETTINGS)
  return {
    ...base,
    ...settings,
    appearance: normalizeAppearance({
      ...base.appearance,
      ...settings?.appearance
    }),
    internet: {
      ...base.internet,
      ...settings?.internet,
      aliasBindings: {
        ...base.internet.aliasBindings,
        ...settings?.internet?.aliasBindings
      }
    }
  }
}

export function persistedState(state: AppState): AppState {
  if (!Array.isArray(state.projects) || state.projects.length === 0) {
    return migrateState(state)
  }
  const next = structuredClone(state)
  next.settings = mergeSettings(next.settings)
  return hydrateActiveProject(flushActiveProject(next))
}

export { emptyState }
