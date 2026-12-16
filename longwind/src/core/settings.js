// Persistent user settings (localStorage), tolerant of private mode.
const KEY = 'longwind.settings.v1';
const DEFAULTS = { quality: 'auto', lang: 'vi', sound: true, showHelp: true, invertY: false, showStats: true };

export function loadSettings() {
  try {
    return { ...DEFAULTS, ...JSON.parse(localStorage.getItem(KEY) || '{}') };
  } catch {
    return { ...DEFAULTS };
  }
}

export function saveSettings(s) {
  try { localStorage.setItem(KEY, JSON.stringify(s)); } catch { /* ignore */ }
}
