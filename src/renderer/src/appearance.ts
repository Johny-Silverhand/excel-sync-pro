import auroraUrl from './wallpapers/aurora.svg'
import synthwaveUrl from './wallpapers/synthwave.svg'
import liquidUrl from './wallpapers/liquid.svg'
import mountainsUrl from './wallpapers/mountains.svg'
import crystalsUrl from './wallpapers/crystals.svg'
import nebulaUrl from './wallpapers/nebula.svg'
import { normalizeAppearance } from '../../shared/appearance'
import type { AppearanceSettings, ThemeId, WallpaperId } from '../../shared/types'

export const THEME_OPTIONS: Array<{ id: ThemeId; name: string; preview: [string, string, string] }> = [
  { id: 'neon-glass', name: 'Неон (текущая)', preview: ['#07090f', '#00f0ff', '#8b5cf6'] },
  { id: 'light', name: 'Белая (Светлая)', preview: ['#f8fafc', '#4f46e5', '#2563eb'] },
  { id: 'oled-black', name: 'Чёрная (OLED)', preview: ['#000000', '#7dd3fc', '#e2e8f0'] },
  { id: 'emerald', name: 'Изумрудная', preview: ['#04140f', '#34d399', '#6ee7b7'] },
  { id: 'cyber-sunset', name: 'Закат', preview: ['#1a0b1e', '#f472b6', '#fbbf24'] },
  { id: 'royal-violet', name: 'Фиолетовая', preview: ['#12081f', '#c084fc', '#ddd6fe'] }
]

export const WALLPAPER_OPTIONS: Array<{ id: WallpaperId; name: string; src?: string }> = [
  { id: 'none', name: 'Без обоев' },
  { id: 'aurora', name: 'Северное сияние', src: auroraUrl },
  { id: 'synthwave', name: 'Неоновая сетка', src: synthwaveUrl },
  { id: 'liquid', name: 'Жидкие волны', src: liquidUrl },
  { id: 'mountains', name: 'Ночные горы', src: mountainsUrl },
  { id: 'crystals', name: 'Кристаллы', src: crystalsUrl },
  { id: 'nebula', name: 'Туманность', src: nebulaUrl }
]

export function wallpaperSrc(appearance: AppearanceSettings, customSrc?: string): string | undefined {
  if (appearance.wallpaper === 'custom') return customSrc || appearance.customWallpaperDataUrl || undefined
  return WALLPAPER_OPTIONS.find((item) => item.id === appearance.wallpaper)?.src
}

export function applyAppearance(appearance: AppearanceSettings): void {
  const next = normalizeAppearance(appearance)
  const root = document.documentElement
  root.dataset.theme = next.theme
  root.style.setProperty('--glass-blur', `${next.glassBlur}px`)
  root.style.setProperty('--wallpaper-opacity', String(next.wallpaperOpacity / 100))
}
