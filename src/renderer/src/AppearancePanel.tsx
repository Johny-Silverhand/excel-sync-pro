import { useRef } from 'react'
import { THEME_OPTIONS, WALLPAPER_OPTIONS } from './appearance'
import type { AppearanceSettings, ThemeId, WallpaperId } from '../../shared/types'

export function AppearancePanel(props: {
  appearance: AppearanceSettings
  customSrc?: string
  onChange: (next: AppearanceSettings) => void
  onPickCustom: () => Promise<boolean>
  onClearCustom: () => Promise<void>
  onCustomFile?: (file: File) => Promise<void>
}) {
  const fileRef = useRef<HTMLInputElement>(null)
  const appearance = props.appearance

  const setTheme = (theme: ThemeId) => props.onChange({ ...appearance, theme })
  const setWallpaper = (wallpaper: WallpaperId) => props.onChange({ ...appearance, wallpaper })

  return (
    <section className="card field" style={{ gridColumn: '1 / -1' }} data-tour="tour-appearance">
      <h2>Внешний вид (Темы и обои)</h2>
      <div className="muted small">Тема и обои применяются сразу и сохраняются в настройках приложения.</div>
      <div className="theme-grid">
        {THEME_OPTIONS.map((theme) => (
          <button
            key={theme.id}
            className={`theme-card ${appearance.theme === theme.id ? 'active' : ''}`}
            onClick={() => setTheme(theme.id)}
          >
            <span className="theme-swatch">
              <i style={{ background: theme.preview[0] }} />
              <i style={{ background: theme.preview[1] }} />
              <i style={{ background: theme.preview[2] }} />
            </span>
            <strong>{theme.name}</strong>
          </button>
        ))}
      </div>
      <h3>Обои</h3>
      <div className="wallpaper-grid">
        {WALLPAPER_OPTIONS.map((item) => (
          <button
            key={item.id}
            className={`wallpaper-card ${appearance.wallpaper === item.id ? 'active' : ''}`}
            onClick={() => setWallpaper(item.id)}
          >
            <span className="wallpaper-thumb" style={item.src ? { backgroundImage: `url(${JSON.stringify(item.src)})` } : undefined} />
            <strong>{item.name}</strong>
          </button>
        ))}
        {props.customSrc && (
          <button
            className={`wallpaper-card ${appearance.wallpaper === 'custom' ? 'active' : ''}`}
            onClick={() => setWallpaper('custom')}
          >
            <span className="wallpaper-thumb" style={{ backgroundImage: `url(${JSON.stringify(props.customSrc)})` }} />
            <strong>Свои обои</strong>
          </button>
        )}
      </div>
      <div className="row">
        <button
          className="btn"
          onClick={() => {
            void props.onPickCustom().then((handled) => {
              if (!handled) fileRef.current?.click()
            })
          }}
        >
          Выбрать свои обои...
        </button>
        <button className="btn danger" disabled={appearance.wallpaper !== 'custom' && !props.customSrc} onClick={() => void props.onClearCustom()}>
          Убрать
        </button>
        <input
          ref={fileRef}
          type="file"
          accept=".png,.jpg,.jpeg,.webp,image/png,image/jpeg,image/webp"
          hidden
          onChange={(e) => {
            const file = e.target.files?.[0]
            if (file) void props.onCustomFile?.(file)
            e.currentTarget.value = ''
          }}
        />
      </div>
      <label className="slider-row">
        Яркость обоев: {appearance.wallpaperOpacity}%
        <input
          type="range"
          min={0}
          max={100}
          value={appearance.wallpaperOpacity}
          onChange={(e) => props.onChange({ ...appearance, wallpaperOpacity: Number(e.target.value) })}
        />
      </label>
      <label className="slider-row">
        Размытие стекла: {appearance.glassBlur}px
        <input
          type="range"
          min={4}
          max={28}
          value={appearance.glassBlur}
          onChange={(e) => props.onChange({ ...appearance, glassBlur: Number(e.target.value) })}
        />
      </label>
    </section>
  )
}
