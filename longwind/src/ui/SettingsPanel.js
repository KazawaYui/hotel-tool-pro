// Settings / pause panel: quality, language, inverted pitch, fps line,
// help, full screen and the way into the hangar. Opens with the gear button, Esc, or the touch pad's
// gear; the game is paused while it is open.
import { QUALITY_ORDER, resolveQuality } from '../core/quality.js';
import { LANGS, t, onLangChange } from './i18n.js';
import { canFullscreen, toggleFullscreen } from './fullscreen.js';

const LANG_NAMES = { vi: 'Tiếng Việt', en: 'English', zh: '中文' };

export class SettingsPanel {
  // game: settings, setQuality, setLanguage, setInvertY, setShowStats, setPaused, hud
  constructor(game) {
    this.game = game;
    this.el = document.createElement('div');
    this.el.id = 'settings';
    this.el.hidden = true;
    document.body.appendChild(this.el);
    this._armed = false;
    // only a press that started inside the panel counts (see _click)
    this.el.addEventListener('pointerdown', () => { this._armed = true; });
    this.el.addEventListener('click', (e) => this._click(e));
    onLangChange(() => { if (this.open) this.render(); });
  }

  get open() { return !this.el.hidden; }

  show() {
    if (this.open) return;
    this.render();
    this.el.hidden = false;
    this._armed = false;
    this.game.setPaused(true);
    this.el.querySelector('[data-act="close"].primary')?.focus({ preventScroll: true });
  }

  hide() {
    if (!this.open) return;
    this.el.hidden = true;
    this.game.setPaused(false);
  }

  toggle() { if (this.open) this.hide(); else this.show(); }

  render() {
    const s = this.game.settings;
    const seg = (act, items, current, label) =>
      `<div class="st-seg">${items.map((v) => `<button type="button" data-act="${act}" data-v="${v}" class="${v === current ? 'on' : ''}">${label(v)}</button>`).join('')}</div>`;
    const toggle = (act, on, key) =>
      `<button type="button" class="st-toggle${on ? ' on' : ''}" data-act="${act}" role="switch" aria-checked="${on}"><span>${t(key)}</span><i></i></button>`;
    const autoKey = resolveQuality('auto').key;
    this.el.innerHTML = `
      <div class="st-card" role="dialog" aria-modal="true" aria-label="${t('settings.title')}">
        <div class="st-head"><b>${t('settings.title')}</b><span>${t('settings.paused')}</span></div>
        <div class="st-sec">
          <div class="st-label">${t('settings.quality')}</div>
          ${seg('quality', QUALITY_ORDER, s.quality, (v) => t(`q.${v}`))}
          <div class="st-note">${t('settings.autoIs', { q: t(`q.${autoKey}`) })} · ${t('settings.qualityNote')}</div>
        </div>
        <div class="st-sec">
          <div class="st-label">${t('settings.language')}</div>
          ${seg('lang', LANGS, s.lang, (v) => LANG_NAMES[v] || v)}
        </div>
        <div class="st-sec st-toggles">
          ${toggle('invert', !!s.invertY, 'settings.invert')}
          ${toggle('stats', s.showStats !== false, 'settings.stats')}
        </div>
        <div class="st-actions">
          <button type="button" data-act="hangar">${t('hangar.title')}</button>
          <button type="button" data-act="help">${t('settings.help')}</button>
          ${canFullscreen() ? `<button type="button" data-act="fullscreen">${t('settings.fullscreen')}</button>` : ''}
          <button type="button" data-act="close" class="primary">${t('settings.resume')}</button>
        </div>
      </div>`;
  }

  _click(e) {
    // The touch that opened the panel (touch pad gear) is followed by a
    // click that lands on the new backdrop, late on a slow phone. Ignore
    // clicks whose press did not start in the panel (keyboard clicks have
    // detail 0 and no press).
    if (!this._armed && e.detail !== 0) return;
    if (e.target === this.el) { this.hide(); return; } // backdrop
    const b = e.target.closest('[data-act]');
    if (!b) return;
    const g = this.game, s = g.settings;
    switch (b.dataset.act) {
      case 'quality': g.setQuality(b.dataset.v); break;
      case 'lang': g.setLanguage(b.dataset.v); break;
      case 'invert': g.setInvertY(!s.invertY); break;
      case 'stats': g.setShowStats(s.showStats === false); break;
      case 'help': this.hide(); g.hud.toggleHelp(true); return;
      case 'hangar': g.openHangar(); return;
      case 'fullscreen': toggleFullscreen(); return;
      case 'close': this.hide(); return;
      default: return;
    }
    this.render();
  }
}
