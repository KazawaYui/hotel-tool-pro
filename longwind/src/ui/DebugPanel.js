// Developer panel (lil-gui): time of day, quality, language, flight, teleports.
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
  // bound to game.settings so changes from the settings panel show here too
  f2.add(game.settings, 'quality', QUALITY_ORDER).name('Quality').listen().onChange((v) => game.setQuality(v));
  f2.add(game.settings, 'lang', LANGS).name('Language').listen().onChange((v) => game.setLanguage(v));
  const f3 = gui.addFolder('Flight');
  const fl = { freeCam: game.freeCam, transform: () => game.flight.requestTransform() };
  f3.add(fl, 'freeCam').name('Free camera').listen().onChange((v) => game.setFreeCam(v));
  f3.add(fl, 'transform').name('Transform (T)');
  f3.add(game.flight, 'energy', 0, 1, 0.01).name('Afterburner energy').listen();
  const f4 = gui.addFolder('Teleport');
  const tp = {
    'Tuyết Lĩnh (1)': () => game.spawnAtAirport(0), 'Vân Châu (2)': () => game.spawnAtAirport(1),
    'Lôi Trì (3)': () => game.spawnAtAirport(2), 'Thanh Nhai (4)': () => game.spawnAtAirport(3),
    'Thiên Môn (5)': () => game.spawnGate(), 'Overview (0)': () => game.spawnOverview(),
  };
  for (const k of Object.keys(tp)) f4.add(tp, k);
  f4.close();
  setInterval(() => { state.time = sky.timeOfDay; }, 500);
  if (window.innerWidth < 900) gui.close();
  return gui;
}
