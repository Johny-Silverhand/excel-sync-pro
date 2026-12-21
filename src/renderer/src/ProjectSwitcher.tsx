import { useState } from 'react'
import type { Project } from '../../shared/types'

export function ProjectSwitcher(props: {
  projects: Project[]
  activeProjectId: string
  onSwitch: (projectId: string) => Promise<void>
  onCreate: (name: string) => Promise<void>
  onRename: (projectId: string, name: string) => Promise<void>
  onDelete: (projectId: string) => Promise<void>
}) {
  const active = props.projects.find((project) => project.id === props.activeProjectId) ?? props.projects[0]
  const [creating, setCreating] = useState(false)
  const [renaming, setRenaming] = useState(false)
  const [draft, setDraft] = useState('')
  const [confirmDelete, setConfirmDelete] = useState(false)

  const submitCreate = async () => {
    const name = draft.trim() || 'Новый проект'
    await props.onCreate(name)
    setCreating(false)
    setDraft('')
  }

  const submitRename = async () => {
    if (!active) return
    const name = draft.trim()
    if (!name) return
    await props.onRename(active.id, name)
    setRenaming(false)
    setDraft('')
  }

  return (
    <div className="project-switcher" data-tour="tour-projects">
      <div className="muted small">Проект</div>
      <select
        value={active?.id ?? ''}
        onChange={(e) => void props.onSwitch(e.target.value)}
        aria-label="Активный проект"
      >
        {props.projects.map((project) => (
          <option key={project.id} value={project.id}>
            {project.name}
          </option>
        ))}
      </select>
      <div className="project-list">
        {props.projects.map((project) => (
          <button
            key={project.id}
            className={`project-item ${project.id === active?.id ? 'active' : ''}`}
            onClick={() => void props.onSwitch(project.id)}
          >
            {project.name}
          </button>
        ))}
      </div>
      {creating || renaming ? (
        <div className="project-edit">
          <input
            value={draft}
            autoFocus
            placeholder={creating ? 'Название нового проекта' : 'Новое название'}
            onChange={(e) => setDraft(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter') void (creating ? submitCreate() : submitRename())
              if (e.key === 'Escape') {
                setCreating(false)
                setRenaming(false)
              }
            }}
          />
          <div className="row">
            <button className="btn primary" onClick={() => void (creating ? submitCreate() : submitRename())}>
              Сохранить
            </button>
            <button
              className="btn"
              onClick={() => {
                setCreating(false)
                setRenaming(false)
              }}
            >
              Отмена
            </button>
          </div>
        </div>
      ) : (
        <div className="project-actions">
          <button
            className="btn"
            onClick={() => {
              setDraft('Новый проект')
              setCreating(true)
              setRenaming(false)
            }}
          >
            + Новый проект
          </button>
          <button
            className="btn"
            disabled={!active}
            onClick={() => {
              setDraft(active?.name ?? '')
              setRenaming(true)
              setCreating(false)
            }}
          >
            Переименовать
          </button>
          {props.projects.length > 1 && (
            <button className="btn danger" onClick={() => setConfirmDelete(true)}>
              Удалить
            </button>
          )}
        </div>
      )}
      {confirmDelete && active && (
        <div className="project-confirm">
          <div>Удалить проект «{active.name}»? Файлы Excel на диске останутся.</div>
          <div className="row">
            <button
              className="btn danger"
              onClick={() => {
                setConfirmDelete(false)
                void props.onDelete(active.id)
              }}
            >
              Удалить проект
            </button>
            <button className="btn" onClick={() => setConfirmDelete(false)}>
              Отмена
            </button>
          </div>
        </div>
      )}
    </div>
  )
}
