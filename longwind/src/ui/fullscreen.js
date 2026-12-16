// Full screen (+ landscape lock where the browser allows it, e.g. Android).
export const canFullscreen = () => !!(document.fullscreenEnabled && document.documentElement.requestFullscreen);

export async function toggleFullscreen() {
  try {
    if (document.fullscreenElement) await document.exitFullscreen();
    else {
      await document.documentElement.requestFullscreen({ navigationUI: 'hide' });
      await screen.orientation?.lock?.('landscape').catch(() => {});
    }
  } catch { /* not allowed here (e.g. inside a frame) */ }
}
