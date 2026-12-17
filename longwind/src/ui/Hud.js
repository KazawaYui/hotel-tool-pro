// HUD (stage 3). Navy glass panels, white text.
//   top-left      logo + region name
//   top-centre    compass tape, next landmark, autopilot line
//   bottom-left   speed, throttle bar, afterburner energy, form + status
//   bottom-right  altitude, height above ground, climb rate, distance flown
// plus the help line, short messages (toasts), warnings and a small fps line.
// On phones (body.touch) CSS moves the two flight panels to the top corners
// so the touch pad keeps the bottom of the screen.
import { t, onLangChange, getLang } from './i18n.js';
import { deltaDeg } from '../world/landmarks.js';

const PPD = 3; // compass: pixels per degree
const LOCALE = { vi: 'vi-VN', en: 'en-US', zh: 'zh-CN' };
const CARDINAL = { 0: 'cmp.N', 90: 'cmp.E', 180: 'cmp.S', 270: 'cmp.W' };
const GEAR =
  '<svg viewBox="0 0 24 24" aria-hidden="true" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="3.2"/><path d="M12 2.5v2.6M12 18.9v2.6M4.9 4.9l1.8 1.8M17.3 17.3l1.8 1.8M2.5 12h2.6M18.9 12h2.6M4.9 19.1l1.8-1.8M17.3 6.7l1.8-1.8"/></svg>';
const WRENCH =
  '<svg viewBox="0 0 24 24" aria-hidden="true" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M14.7 6.3a4 4 0 0 0 5 5L21 12.6a6 6 0 0 1-7.6 1.2L6 21.2a2 2 0 0 1-2.8-2.8l7.4-7.4a6 6 0 0 1 1.2-7.6l1.3 1.3a4 4 0 0 0 1.6 1.6z"/></svg>';

export class Hud {
  constructor(root, { onSettings, onHangar } = {}) {
    this.root = root;
    root.innerHTML = `
      <div class="brand">
        <div class="logo-mark">LW</div>
        <div><div class="brand-title"></div><div class="region-name"></div></div>
      </div>
      <div class="hud-compass">
        <div class="cmp-box"><div class="cmp-tape"></div><div class="cmp-mark" hidden></div><div class="cmp-caret"></div><div class="cmp-hdg">000</div></div>
        <div class="cmp-next" hidden><i class="cmp-dot"></i><span class="cmp-name"></span><b class="cmp-dist"></b></div>
        <div class="hud-ap" hidden></div>
      </div>
      <div class="hud-panel hud-speed">
        <div class="hp-head"><span data-t="hud.speed"></span><span class="hp-mode"></span></div>
        <div class="hp-big"><b class="v-speed">0</b><small>km/h</small></div>
        <div class="hp-bar hp-thr"><span data-t="hud.throttle"></span><div class="bar"><i></i></div><em class="v-thr">0%</em></div>
        <div class="hp-bar hp-en"><span data-t="hud.energy"></span><div class="bar"><i></i></div><em class="v-en"></em></div>
        <div class="hp-status"></div>
      </div>
      <div class="hud-panel hud-alt">
        <div class="hp-head"><span data-t="hud.altitude"></span><span class="v-vs"></span></div>
        <div class="hp-big"><b class="v-alt">0</b><small>m</small></div>
        <div class="hp-row"><span data-t="hud.agl"></span><b class="v-agl"></b></div>
        <div class="hp-row"><span data-t="hud.distance"></span><b class="v-dist"></b></div>
      </div>
      <div class="hud-warn" hidden></div>
      <div class="help"></div>
      <div class="hint"></div>
      <div class="toast" hidden></div>
      <div class="hud-stats"></div>
      <button type="button" class="hud-gear hud-hangar">${WRENCH}</button>
      <button type="button" class="hud-gear hud-settings">${GEAR}</button>`;
    const q = (s) => root.querySelector(s);
    this.title = q('.brand-title');
    this.regionEl = q('.region-name');
    this.cmpBox = q('.cmp-box');
    this.tape = q('.cmp-tape');
    this.mark = q('.cmp-mark');
    this.hdgEl = q('.cmp-hdg');
    this.next = q('.cmp-next');
    this.nextName = q('.cmp-name');
    this.nextDist = q('.cmp-dist');
    this.apEl = q('.hud-ap');
    this.v = {
      mode: q('.hp-mode'), speed: q('.v-speed'), thr: q('.v-thr'), thrBar: q('.hp-thr i'),
      en: q('.v-en'), enBar: q('.hp-en i'), enRow: q('.hp-en'), status: q('.hp-status'),
      alt: q('.v-alt'), vs: q('.v-vs'), agl: q('.v-agl'), dist: q('.v-dist'),
    };
    this.warnEl = q('.hud-warn');
    this.help = q('.help');
    this.hint = q('.hint');
    this.toastEl = q('.toast');
    this.stats = q('.hud-stats');
    this.gear = q('.hud-settings');
    this.gear.addEventListener('click', () => onSettings?.());
    this.hangarBtn = q('.hud-hangar');
    this.hangarBtn.addEventListener('click', () => onHangar?.());

    this.region = '';
    this.helpKey = 'flightHelp';
    this.touch = false;
    this._fps = 60;
    this._acc = 0;
    this._frames = 0;
    this._slow = 1; // forces the first text refresh
    this._toastTimer = null;
    this._warn = null;
    this._buildTape();
    this.refreshText();
    onLangChange(() => this.refreshText());
    window.addEventListener('keydown', (e) => {
      if (e.code === 'KeyH' && !e.repeat) this.toggleHelp();
    });
    document.addEventListener('pointerlockchange', () => {
      this.hint.hidden = !!document.pointerLockElement;
    });
    window.addEventListener('resize', () => { this._cmpW = 0; });
  }

  _buildTape() {
    let html = '';
    for (let d = -180; d <= 540; d += 5) {
      const deg = ((d % 360) + 360) % 360;
      const major = deg % 30 === 0;
      const x = (d + 180) * PPD;
      html += `<i class="${major ? 'mj' : deg % 15 === 0 ? 'md' : ''}" style="left:${x}px"></i>`;
      if (major) html += `<span data-deg="${deg}" class="${CARDINAL[deg] ? 'card' : ''}" style="left:${x}px"></span>`;
    }
    this.tape.innerHTML = html;
    this.tape.style.width = `${720 * PPD}px`;
    this._labels = [...this.tape.querySelectorAll('span')];
  }

  refreshText() {
    const lang = getLang();
    this.nf0 = new Intl.NumberFormat(LOCALE[lang] || 'en-US', { maximumFractionDigits: 0 });
    this.nf1 = new Intl.NumberFormat(LOCALE[lang] || 'en-US', { minimumFractionDigits: 1, maximumFractionDigits: 1 });
    this.title.textContent = t('title');
    this.regionEl.textContent = this.region ? t(`region.${this.region}`) : '';
    this.help.textContent = t(this.helpKey);
    this.hint.textContent = t('clickToLook');
    this.gear.title = t('settings.title');
    this.gear.setAttribute('aria-label', t('settings.title'));
    this.hangarBtn.title = t('hangar.title');
    this.hangarBtn.setAttribute('aria-label', t('hangar.title'));
    for (const n of this.root.querySelectorAll('[data-t]')) n.textContent = t(n.dataset.t);
    for (const s of this._labels) {
      const d = Number(s.dataset.deg);
      s.textContent = CARDINAL[d] ? t(CARDINAL[d]) : String(d);
    }
    this._slow = 1;
    this._lmId = null;
    this._ap = null;
    const w = this._warn;
    this._warn = undefined;
    this._setWarn(w ?? null);
  }

  setHelp(key) {
    this.helpKey = key;
    this.help.textContent = t(key);
  }

  toggleHelp(show = this.help.hidden) {
    clearTimeout(this._helpTimer);
    this.help.hidden = !show;
  }

  setStats(on) { this.stats.hidden = !on; }

  // Touch pad on: touch help instead of the keyboard one, shown for a while.
  setTouch(on) {
    this.touch = on;
    this.setHelp(on ? 'touchHelp' : 'flightHelp');
    if (on) {
      this.help.hidden = false;
      clearTimeout(this._helpTimer);
      this._helpTimer = setTimeout(() => { this.help.hidden = true; }, 9000);
    }
  }

  toast(text, ms = 2200) {
    this.toastEl.textContent = text;
    this.toastEl.hidden = false;
    this.toastEl.classList.remove('show');
    void this.toastEl.offsetWidth;
    this.toastEl.classList.add('show');
    clearTimeout(this._toastTimer);
    this._toastTimer = setTimeout(() => { this.toastEl.hidden = true; }, ms);
  }

  hideToast() {
    clearTimeout(this._toastTimer);
    this.toastEl.hidden = true;
  }

  // Distance: metres below 1 km, else km with one decimal.
  dist(m) {
    return m < 1000 ? `${this.nf0.format(m)} m` : `${this.nf1.format(m / 1000)} km`;
  }

  _compass(hdg, landmark) {
    if (!this._cmpW) this._cmpW = this.cmpBox.clientWidth || 300;
    const W = this._cmpW;
    this.tape.style.transform = `translateX(${(W / 2 - (hdg + 180) * PPD).toFixed(1)}px)`;
    const shown = Math.round(hdg) % 360;
    if (shown !== this._hdgShown) {
      this._hdgShown = shown;
      this.hdgEl.textContent = String(shown).padStart(3, '0');
    }
    if (!landmark) { this.mark.hidden = true; return; }
    const rel = deltaDeg(landmark.bearing, hdg) * PPD;
    const lim = W / 2 - 9;
    const edge = Math.abs(rel) > lim;
    this.mark.hidden = false;
    this.mark.style.left = `${(W / 2 + Math.max(-lim, Math.min(lim, rel))).toFixed(1)}px`;
    this.mark.className = `cmp-mark${edge ? (rel < 0 ? ' edge-l' : ' edge-r') : ''}`;
  }

  // info: region, timeOfDay, renderInfo, heading (compass degrees),
  // landmark {lm, d, bearing} | null, flight {...} | null, autopilot {...} | null
  update(dt, info) {
    const { region, renderInfo, timeOfDay, heading, landmark, flight, autopilot } = info;
    if (region !== this.region) {
      this.region = region;
      this.regionEl.textContent = t(`region.${region}`);
      this.regionEl.classList.remove('flash');
      void this.regionEl.offsetWidth;
      this.regionEl.classList.add('flash');
    }
    this._compass(heading, landmark);
    this.root.classList.toggle('no-flight', !flight);

    // fps over ~0.5 s
    this._acc += dt;
    this._frames++;
    if (this._acc >= 0.5) {
      this._fps = this._frames / this._acc;
      this._acc = 0;
      this._frames = 0;
      const hh = Math.floor(timeOfDay), mm = Math.floor((timeOfDay % 1) * 60);
      const clock = `${String(hh).padStart(2, '0')}:${String(mm).padStart(2, '0')}`;
      this.stats.textContent = this.touch
        ? `${this._fps.toFixed(0)} fps · ${clock}`
        : `${this._fps.toFixed(0)} fps · ${renderInfo.calls} draw · ${(renderInfo.triangles / 1e6).toFixed(2)}M tri · ${clock}`;
    }

    // text at ~12 Hz
    this._slow += dt;
    if (this._slow < 0.08) return;
    this._slow = 0;

    if (landmark) {
      if (landmark.lm.id !== this._lmId) {
        this._lmId = landmark.lm.id;
        this.nextName.textContent = t(landmark.lm.key, landmark.lm.region ? { region: t(`region.${landmark.lm.region}`) } : undefined);
      }
      this.nextDist.textContent = this.dist(landmark.d);
    }
    this.next.hidden = !landmark;

    let ap = '';
    if (autopilot?.mode === 'cruise') {
      ap = t('ap.cruise', { speed: this.nf0.format(autopilot.speed * 3.6), alt: this.nf0.format(autopilot.altitude) });
    } else if (autopilot?.mode === 'autoland') {
      ap = t('ap.land', { airport: t(`region.${autopilot.airport}`), phase: t(`phase.${autopilot.phase}`) });
    }
    if (ap !== this._ap) { this._ap = ap; this.apEl.textContent = ap; this.apEl.hidden = !ap; }

    if (!flight) { this._setWarn(null); return; }
    const v = this.v;
    v.mode.textContent = t(`mode.${flight.mode}`);
    v.speed.textContent = this.nf0.format(flight.speed * 3.6);
    v.thr.textContent = `${Math.round(flight.throttle * 100)}%`;
    v.thrBar.style.width = `${(flight.throttle * 100).toFixed(1)}%`;
    v.enBar.style.width = `${(flight.energy * 100).toFixed(1)}%`;
    v.en.textContent = flight.abLock ? '⏳' : `${Math.round(flight.energy * 100)}%`;
    v.enRow.classList.toggle('locked', !!flight.abLock);
    v.enRow.classList.toggle('active', !!flight.ab);
    v.status.textContent = t(`status.${flight.status}`);
    v.alt.textContent = this.nf0.format(flight.altitude);
    v.agl.textContent = `${this.nf0.format(Math.max(0, flight.agl))} m`;
    const vs = flight.vs;
    v.vs.textContent = Math.abs(vs) < 0.5 ? '— 0 m/s' : `${vs > 0 ? '▲' : '▼'} ${this.nf0.format(Math.abs(vs))} m/s`;
    v.dist.textContent = this.dist(flight.distance);
    this._setWarn(flight.warning);
  }

  _setWarn(key) {
    if (key === this._warn) return;
    this._warn = key;
    this.warnEl.hidden = !key;
    if (key) {
      this.warnEl.textContent = t(`warn.${key}`);
      this.warnEl.className = `hud-warn warn-${key}`;
    }
  }
}
