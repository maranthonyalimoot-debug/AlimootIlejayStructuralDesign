// Thin layer over native features. Inside the iOS/Android app (Capacitor)
// it uses the native plugins; in a browser it falls back to web APIs, so the
// same code runs everywhere.

const plugins = () => (window.Capacitor && window.Capacitor.Plugins) || {};
export const isNative = () => !!window.Capacitor?.isNativePlatform?.();

export async function share({ title, text }) {
  const { Share } = plugins();
  try {
    if (isNative() && Share) {
      await Share.share({ title, text, dialogTitle: title });
      return 'shared';
    }
    if (navigator.share) {
      await navigator.share({ title, text });
      return 'shared';
    }
  } catch (err) {
    if (err && (err.name === 'AbortError' || /cancel/i.test(err.message || ''))) return 'cancelled';
  }
  return (await copy(text)) ? 'copied' : 'failed';
}

export async function copy(text) {
  try {
    await navigator.clipboard.writeText(text);
    return true;
  } catch {
    const ta = document.createElement('textarea');
    ta.value = text;
    ta.setAttribute('readonly', '');
    ta.style.position = 'fixed';
    ta.style.opacity = '0';
    document.body.appendChild(ta);
    ta.select();
    const ok = document.execCommand('copy');
    ta.remove();
    return ok;
  }
}

export function tap(style = 'Light') {
  const { Haptics } = plugins();
  try {
    if (isNative() && Haptics) return Haptics.impact({ style });
    if (navigator.vibrate) navigator.vibrate(8);
  } catch {
    /* haptics are optional */
  }
}

/** Android hardware back button: go back in the app, exit at the home screen. */
export function onBackButton(handler) {
  const { App } = plugins();
  if (isNative() && App?.addListener) App.addListener('backButton', handler);
}

export function exitApp() {
  plugins().App?.exitApp?.();
}
