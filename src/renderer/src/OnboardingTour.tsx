import { useEffect, useMemo, useRef, useState } from 'react'
import type { AppState, DryRunResult, SyncRule } from '../../shared/types'

export type TourTab = 'dashboard' | 'rules' | 'history' | 'settings'

export interface TourStep {
  id: number
  title: string
  body: string
  tip: string
  tab: TourTab
  target: string
  checklist: string[]
}

export const TOUR_STEPS: TourStep[] = [
  {
    id: 1,
    title: 'Приветствие',
    body: 'ExcelSync Pro переносит данные из одной центральной таблицы в любое число подключённых книг. Сначала выбирается центральный файл, затем целевые таблицы, затем правила: какие ячейки, диапазоны или строки нужно обновлять.',
    tip: 'Ничего не записывается, пока вы сами не запустите предпросмотр или синхронизацию.',
    tab: 'dashboard',
    target: 'tour-welcome',
    checklist: ['Посмотрите схему: центральная таблица → правила → подключённые книги']
  },
  {
    id: 2,
    title: 'Подключение таблиц',
    body: 'Нажмите «Создать демо-проект» или выберите свою центральную книгу Excel. Демо сразу подключит центральный учёт и две целевые таблицы с готовыми правилами.',
    tip: 'Можно перетащить .xlsx, .xlsm или .xls прямо в окно приложения.',
    tab: 'dashboard',
    target: 'tour-demo',
    checklist: ['Создайте демо-проект или выберите центральную таблицу', 'Убедитесь, что появились подключённые книги']
  },
  {
    id: 3,
    title: 'Обзор таблиц',
    body: 'В центральной таблице можно править ячейки и добавлять строки прямо в ExcelSync Pro, а при необходимости открыть тот же файл в Microsoft Excel. Справа — подключённые таблицы: их можно открыть, отключить или синхронизировать по отдельности.',
    tip: 'Кликните по ячейке, измените значение и нажмите «Сохранить». Кнопка «Открыть в Excel» по-прежнему открывает книгу в Microsoft Excel.',
    tab: 'dashboard',
    target: 'tour-central',
    checklist: ['Откройте лист центральной таблицы и при необходимости поправьте ячейку', 'Посмотрите список подключённых книг']
  },
  {
    id: 4,
    title: 'Создаём правило руками',
    body: 'Откройте конструктор, введите название правила, например «Мой первый перенос», и выберите режим. Ячейка → Ячейка переносит отдельные ячейки. Диапазон / Колонки копирует строки с фильтром. Строки по ключу обновляют совпадения по артикулу, ID или ФИО.',
    tip: 'Если не хотите заполнять поля вручную, нажмите «Заполнить пример».',
    tab: 'rules',
    target: 'tour-rule-name',
    checklist: ['Введите название правила', 'Выберите режим переноса']
  },
  {
    id: 5,
    title: 'Предпросмотр изменений',
    body: 'Нажмите «Предпросмотр», чтобы увидеть точный список записей: лист, ячейка, старое значение и новое значение. На этом шаге файлы ещё не изменяются.',
    tip: 'Предпросмотр помогает поймать неверный лист или колонку до записи в Excel.',
    tab: 'dashboard',
    target: 'tour-preview',
    checklist: ['Запустите предпросмотр', 'Проверьте список планируемых изменений']
  },
  {
    id: 6,
    title: 'Запуск синхронизации',
    body: 'Нажмите «Синхронизировать сейчас». ExcelSync Pro сначала сохранит резервную копию каждой целевой книги, затем запишет только нужные ячейки и сохранит стили.',
    tip: 'Если файл открыт в Excel, закройте его и нажмите «Повторить».',
    tab: 'dashboard',
    target: 'tour-sync',
    checklist: ['Запустите синхронизацию', 'Дождитесь сообщения об успешной записи']
  },
  {
    id: 7,
    title: 'Авто-слежение и бэкапы',
    body: 'Включите автонаблюдение, чтобы синхронизация запускалась после сохранения центральной книги. Перед каждой записью создаётся резервная копия, а во вкладке «История» её можно восстановить одной кнопкой.',
    tip: 'Число хранимых копий на файл задаётся в настройках, по умолчанию 20.',
    tab: 'settings',
    target: 'tour-autowatch',
    checklist: ['Найдите переключатель автонаблюдения', 'Откройте вкладку «История», чтобы увидеть бэкапы']
  },
  {
    id: 8,
    title: 'Интернет-синхронизация и обновления',
    body: 'Интернет-синхронизация по умолчанию выключена. Если включить её, изменения между компьютерами шифруются AES-256-GCM. Обновления по воздуху приходят из GitHub Releases; для приватного репозитория укажите токен только на чтение.',
    tip: 'Токен хранится только локально и не попадает в журналы.',
    tab: 'settings',
    target: 'tour-internet',
    checklist: ['Посмотрите блок интернет-синхронизации', 'Посмотрите блок обновлений и поле токена GitHub']
  }
]

interface RectBox {
  top: number
  left: number
  width: number
  height: number
}

export function OnboardingTour(props: {
  state: AppState
  editing: SyncRule | null
  dryRun: DryRunResult | null
  syncDone: boolean
  onTab: (tab: TourTab) => void
  onPrepareStep: (step: number) => void
  onFillExample: () => void
  onClose: (completed: boolean) => void
}) {
  const [index, setIndex] = useState(0)
  const [rect, setRect] = useState<RectBox | null>(null)
  const cardRef = useRef<HTMLDivElement>(null)
  const [cardSize, setCardSize] = useState({ width: 400, height: 340 })
  const step = TOUR_STEPS[index]
  const connected = Boolean(props.state.central?.path) && props.state.targets.length > 0
  const namedRule =
    Boolean(props.editing?.name.trim() && props.editing.name.trim() !== 'Новое правило') ||
    props.state.rules.some((rule) => rule.name.trim() && rule.name.trim() !== 'Новое правило')
  const previewed = Boolean(props.dryRun)
  const checks = useMemo(() => {
    if (step.id === 2) return [connected, connected]
    if (step.id === 4) return [namedRule, Boolean(props.editing?.mode || props.state.rules[0]?.mode)]
    if (step.id === 5) return [previewed, previewed]
    if (step.id === 6) return [props.syncDone, props.syncDone]
    return step.checklist.map(() => true)
  }, [step, connected, namedRule, previewed, props.editing?.mode, props.state.rules, props.syncDone])
  const ready = checks.every(Boolean)

  useEffect(() => {
    props.onTab(step.tab)
    props.onPrepareStep(step.id)
  }, [step.id])

  useEffect(() => {
    const update = () => {
      const el = document.querySelector(`[data-tour="${step.target}"]`) as HTMLElement | null
      if (!el) {
        setRect(null)
        return
      }
      el.scrollIntoView({ block: 'center', inline: 'nearest', behavior: 'smooth' })
      const box = el.getBoundingClientRect()
      setRect({
        top: Math.max(8, box.top - 8),
        left: Math.max(8, box.left - 8),
        width: box.width + 16,
        height: box.height + 16
      })
    }
    const timer = window.setTimeout(update, 80)
    window.addEventListener('resize', update)
    window.addEventListener('scroll', update, true)
    return () => {
      window.clearTimeout(timer)
      window.removeEventListener('resize', update)
      window.removeEventListener('scroll', update, true)
    }
  }, [step.target, props.state.central?.path, props.editing?.id, props.dryRun, props.syncDone])

  useEffect(() => {
    const el = cardRef.current
    if (!el) return
    const box = el.getBoundingClientRect()
    setCardSize((prev) =>
      prev.width === box.width && prev.height === box.height ? prev : { width: box.width, height: box.height }
    )
  }, [step.id, ready, connected, namedRule, previewed, props.syncDone])

  const hole = rect ?? { top: 120, left: 260, width: 280, height: 80 }
  const margin = 16
  const vw = window.innerWidth
  const vh = window.innerHeight
  let cardLeft = hole.left
  let cardTop = hole.top + hole.height + 12
  const fitsBelow = cardTop + cardSize.height <= vh - margin
  const fitsRight = hole.left + hole.width + 12 + cardSize.width <= vw - margin
  const fitsAbove = hole.top - cardSize.height - 12 >= margin
  if (!fitsBelow && fitsRight) {
    cardLeft = hole.left + hole.width + 12
    cardTop = hole.top
  } else if (!fitsBelow && fitsAbove) {
    cardTop = hole.top - cardSize.height - 12
  } else if (!fitsBelow) {
    cardLeft = vw - cardSize.width - margin
    cardTop = vh - cardSize.height - margin
  }
  cardLeft = Math.min(Math.max(margin, cardLeft), Math.max(margin, vw - cardSize.width - margin))
  cardTop = Math.min(Math.max(margin, cardTop), Math.max(margin, vh - cardSize.height - margin))

  return (
    <div className="tour-root" role="dialog" aria-modal="true" aria-label="Обучение ExcelSync Pro">
      <div className="tour-shade" style={{ top: 0, left: 0, right: 0, height: hole.top }} />
      <div className="tour-shade" style={{ top: hole.top + hole.height, left: 0, right: 0, bottom: 0 }} />
      <div className="tour-shade" style={{ top: hole.top, left: 0, width: hole.left, height: hole.height }} />
      <div
        className="tour-shade"
        style={{ top: hole.top, left: hole.left + hole.width, right: 0, height: hole.height }}
      />
      <div
        className="tour-ring"
        style={{ top: hole.top, left: hole.left, width: hole.width, height: hole.height }}
      />

      <div className="tour-card" ref={cardRef} style={{ top: cardTop, left: cardLeft }}>
        <div className="tour-kicker">Шаг {step.id} из 8</div>
        <h3>{step.title}</h3>
        {step.id === 1 && (
          <div className="tour-flow" data-tour="tour-welcome">
            <span>1 Центральная таблица</span>
            <span>→</span>
            <span>Правила переноса</span>
            <span>→</span>
            <span>Подключённые таблицы</span>
          </div>
        )}
        <p>{step.body}</p>
        {step.id === 4 && (
          <div className="tour-modes">
            <div>
              <b>Ячейка → Ячейка</b>
              <span>Одна ячейка источника записывается в одну ячейку цели, например Итоги!B5 → Отчёт!C12.</span>
            </div>
            <div>
              <b>Диапазон / Колонки</b>
              <span>Переносит выбранные колонки или диапазон, можно отфильтровать строки и дописать их в конец.</span>
            </div>
            <div>
              <b>Строки по ключу</b>
              <span>Ищет совпадения по ключевой колонке и обновляет связанные поля, новые строки можно добавить.</span>
            </div>
          </div>
        )}
        <ul className="tour-check">
          {step.checklist.map((item, i) => (
            <li key={item} className={checks[i] ? 'done' : ''}>
              <span>{checks[i] ? '✓' : '○'}</span>
              {item}
            </li>
          ))}
        </ul>
        {step.id === 2 && connected && <div className="tour-ok">Готово! Таблицы подключены</div>}
        {step.id === 4 && namedRule && <div className="tour-ok">Готово! Правило названо</div>}
        {step.id === 5 && previewed && <div className="tour-ok">Готово! Предпросмотр построен</div>}
        {step.id === 6 && props.syncDone && <div className="tour-ok">Готово! Синхронизация выполнена</div>}
        <div className="tour-tip">{step.tip}</div>
        <div className="row">
          <button className="btn" disabled={index === 0} onClick={() => setIndex((v) => Math.max(0, v - 1))}>
            Назад
          </button>
          {step.id < 8 ? (
            <button className="btn primary" disabled={!ready} onClick={() => setIndex((v) => Math.min(7, v + 1))}>
              Далее
            </button>
          ) : (
            <button className="btn primary" onClick={() => props.onClose(true)}>
              Готово — обучение пройдено!
            </button>
          )}
          {step.id === 4 && (
            <button className="btn good" onClick={props.onFillExample}>
              Заполнить пример
            </button>
          )}
          <button className="btn" onClick={() => props.onClose(true)}>
            Пропустить
          </button>
        </div>
      </div>
    </div>
  )
}
