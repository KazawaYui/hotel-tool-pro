// Developer panel (lil-gui): time of day, quality, language, teleports.
import GUI from 'lil-gui';
import { QUALITY_ORDER } from '../core/quality.js';
import { LANGS } from './i18n.js';

export function createDebugPanel(game) {
  const gui = new GUI({ title: 'Longwind · Dev' });
  const sky = game.world.sky;
  const state = {
    time: sky.timeOfDay,
    dayLength: sky.dayLengthMin,
    paused: sky.paused,
    quality: game.settings.quality,
    lang: game.settings.lang,
    exposure: game.renderer.renderer.toneMappingExposure,
    bloom: game.renderer.bloom.strength,
  };
  const f1 = gui.addFolder('Sky');
  f1.add(state, 'time', 0, 24, 0.05).name('Time of day').listen().onChange((v) => { sky.timeOfDay = v; });
  f1.add(state, 'dayLength', 1, 120, 1).name('Day length (min)').onChange((v) => { sky.dayLengthMin = v; });
  f1.add(state, 'paused').name('Pause cycle').onChange((v) => { sky.paused = v; });
  f1.add(state, 'exposure', 0.3, 2.5, 0.05).name('Exposure').onChange((v) => { game.renderer.renderer.toneMappingExposure = v; });
  f1.add(state, 'bloom', 0, 2, 0.05).name('Bloom').onChange((v) => { game.renderer.bloom.strength = v; });
  const f2 = gui.addFolder('Settings');
  f2.add(state, 'quality', QUALITY_ORDER).name('Quality').onChange((v) => game.setQuality(v));
  f2.add(state, 'lang', LANGS).name('Language').onChange((v) => game.setLanguage(v));
  const f3 = gui.addFolder('Teleport');
  const sp = game.spectator;
  const tp = {
    'Tuyết Lĩnh (1)': () => sp.gotoAirport(0), 'Vân Châu (2)': () => sp.gotoAirport(1),
    'Lôi Trì (3)': () => sp.gotoAirport(2), 'Thanh Nhai (4)': () => sp.gotoAirport(3),
    'Thiên Môn (5)': () => sp.gotoGate(), 'Overview (0)': () => sp.gotoOverview(),
  };
  for (const k of Object.keys(tp)) f3.add(tp, k);
  setInterval(() => { state.time = sky.timeOfDay; }, 500);
  if (window.innerWidth < 900) gui.close();
  return gui;
}
