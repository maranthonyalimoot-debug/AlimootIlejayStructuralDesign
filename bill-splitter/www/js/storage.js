// Saves everything on the device. In the native app it uses Capacitor
// Preferences (not cleared by the OS like web storage can be); in a browser
// it uses localStorage. Nothing is ever sent to a server.

const KEY = 'hatian.v1';
const prefs = () =>
  window.Capacitor?.isNativePlatform?.() ? window.Capacitor.Plugins?.Preferences : null;

export async function load() {
  try {
    const P = prefs();
    if (P) {
      const { value } = await P.get({ key: KEY });
      if (value) return JSON.parse(value);
    }
  } catch {
    /* fall through to localStorage */
  }
  try {
    const raw = localStorage.getItem(KEY);
    return raw ? JSON.parse(raw) : null;
  } catch {
    return null;
  }
}

let timer = null;
let pending = null;

export function save(data) {
  pending = data;
  clearTimeout(timer);
  timer = setTimeout(flush, 200);
}

export function flush() {
  if (!pending) return;
  const raw = JSON.stringify(pending);
  pending = null;
  try {
    localStorage.setItem(KEY, raw);
  } catch {
    /* storage full or blocked */
  }
  prefs()?.set({ key: KEY, value: raw }).catch(() => {});
}

addEventListener('pagehide', flush);
document.addEventListener('visibilitychange', () => {
  if (document.visibilityState === 'hidden') flush();
});
