import { useEffect, useState } from 'react';

export type ThemeMode = 'light' | 'dark';

export const THEME_STORAGE_KEY = 'app-theme-mode';

export function normalizeThemeMode(raw: string | null | undefined): ThemeMode {
  return raw === 'dark' ? 'dark' : 'light';
}

export function resolveColorSchemeValues(mode: ThemeMode): {
  metaColorScheme: 'only light' | 'only dark';
  styleColorScheme: 'only light' | 'only dark';
} {
  return mode === 'dark'
    ? { metaColorScheme: 'only dark', styleColorScheme: 'only dark' }
    : { metaColorScheme: 'only light', styleColorScheme: 'only light' };
}

function readStoredThemeMode(): ThemeMode {
  if (typeof window === 'undefined') {
    return 'light';
  }
  try {
    return normalizeThemeMode(window.localStorage.getItem(THEME_STORAGE_KEY));
  } catch {
    return 'light';
  }
}

function applyResolvedTheme(mode: ThemeMode): void {
  if (typeof document === 'undefined') return;
  const root = document.documentElement;
  const { metaColorScheme, styleColorScheme } = resolveColorSchemeValues(mode);

  root.classList.toggle('dark', mode === 'dark');
  root.classList.toggle('light', mode === 'light');
  root.style.colorScheme = styleColorScheme;

  let metaColorSchemeEl = document.querySelector('meta[name="color-scheme"]');
  if (!metaColorSchemeEl) {
    metaColorSchemeEl = document.createElement('meta');
    metaColorSchemeEl.setAttribute('name', 'color-scheme');
    document.head?.appendChild(metaColorSchemeEl);
  }
  metaColorSchemeEl.setAttribute('content', metaColorScheme);

  const metaThemeColor = document.querySelector('meta[name="theme-color"]');
  if (metaThemeColor) {
    metaThemeColor.setAttribute('content', mode === 'dark' ? '#0c0a09' : '#1B2A4A');
  }
}

export function useThemeMode() {
  const [themeMode, setThemeMode] = useState<ThemeMode>(() => readStoredThemeMode());

  useEffect(() => {
    applyResolvedTheme(themeMode);
  }, [themeMode]);

  const updateThemeMode = (nextMode: ThemeMode) => {
    setThemeMode(nextMode);
    applyResolvedTheme(nextMode);
    try {
      window.localStorage.setItem(THEME_STORAGE_KEY, nextMode);
    } catch {
      // Ignore storage quota / privacy mode restrictions
    }
  };

  return {
    themeMode,
    resolvedTheme: themeMode,
    setThemeMode: updateThemeMode,
  };
}
