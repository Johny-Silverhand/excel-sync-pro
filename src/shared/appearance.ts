import {
  DEFAULT_APPEARANCE,
  THEME_IDS,
  WALLPAPER_IDS,
  type AppearanceSettings,
  type ThemeId,
  type WallpaperId
} from './types'

export function clamp(value: number, min: number, max: number): number {
  if (!Number.isFinite(value)) return min
  return Math.min(max, Math.max(min, value))
}

export function normalizeAppearance(input?: Partial<AppearanceSettings> | null): AppearanceSettings {
  const theme = THEME_IDS.includes(input?.theme as ThemeId) ? (input!.theme as ThemeId) : DEFAULT_APPEARANCE.theme
  const wallpaper = WALLPAPER_IDS.includes(input?.wallpaper as WallpaperId)
    ? (input!.wallpaper as WallpaperId)
    : DEFAULT_APPEARANCE.wallpaper
  return {
    theme,
    wallpaper,
    customWallpaperPath: typeof input?.customWallpaperPath === 'string' ? input.customWallpaperPath : '',
    customWallpaperDataUrl: typeof input?.customWallpaperDataUrl === 'string' ? input.customWallpaperDataUrl : '',
    wallpaperOpacity: clamp(Number(input?.wallpaperOpacity ?? DEFAULT_APPEARANCE.wallpaperOpacity), 0, 100),
    glassBlur: clamp(Number(input?.glassBlur ?? DEFAULT_APPEARANCE.glassBlur), 4, 28)
  }
}

export function nextTheme(current: ThemeId): ThemeId {
  const index = THEME_IDS.indexOf(current)
  return THEME_IDS[(index + 1) % THEME_IDS.length]
}
