import './styles.css';
import { hasWebGL2 } from './core/renderer.js';
import { LoadingScreen, showWebGLError, showError } from './ui/screens.js';
import { loadSettings } from './core/settings.js';
import { setLang } from './ui/i18n.js';

async function boot() {
  setLang(new URLSearchParams(location.search).get('lang') || loadSettings().lang);
  if (!hasWebGL2()) {
    showWebGLError();
    return;
  }
  const loading = new LoadingScreen();
  try {
    const { Game } = await import('./core/Game.js');
    const game = new Game(document.getElementById('game'));
    await game.init((p, stage) => loading.set(p, stage));
    game.start();
    loading.hide();
    window.__longwind = game;
    // the dev panel would cover the touch buttons: on phones only with ?debug=1
    const debug = game.params.get('debug');
    if (debug === '1' || (debug !== '0' && !game.touch.enabled)) {
      const { createDebugPanel } = await import('./ui/DebugPanel.js');
      createDebugPanel(game);
    }
  } catch (err) {
    console.error(err);
    if (/WebGL ?2/i.test(String(err))) showWebGLError();
    else showError(err);
  }
}

boot();
