// Interim overlay (stages 1–2): logo + region (top-left), telemetry
// (bottom-left), help line, click hint and short messages. The real HUD
// arrives in stage 3.
import { t, onLangChange } from './i18n.js';

export class InfoOverlay {
  constructor(root) {
    this.root = root;
    root.innerHTML = `
      <div class="brand">
        <div class="logo-mark">LW</div>
        <div>
          <div class="brand-title"></div>
          <div class="region-name"></div>
        </div>
      </div>
      <div class="telemetry"></div>
      <div class="help"></div>
      <div class="hint"></div>
      <div class="toast" hidden></div>`;
    this.title = root.querySelector('.brand-title');
    this.regionEl = root.querySelector('.region-name');
    this.tele = root.querySelector('.telemetry');
    this.help = root.querySelector('.help');
    this.hint = root.querySelector('.hint');
    this.toastEl = root.querySelector('.toast');
    this.region = '';
    this.helpKey = 'flightHelp';
    this._fps = 60;
    this._acc = 0;
    this._frames = 0;
    this._toastTimer = null;
    this.refreshText();
    onLangChange(() => this.refreshText());
    window.addEventListener('keydown', (e) => {
      if (e.code === 'KeyH' && !e.repeat) this.help.hidden = !this.help.hidden;
    });
    document.addEventListener('pointerlockchange', () => {
      this.hint.hidden = !!document.pointerLockElement;
    });
  }

  setHelp(key) {
    this.helpKey = key;
    this.help.textContent = t(key);
  }

  toggleHelp(show = this.help.hidden) {
    clearTimeout(this._helpTimer);
    this.help.hidden = !show;
  }

  // Touch pad on: touch help instead of the keyboard one, shown for a while.
  setTouch(on) {
    this.touch = on;
    this.setHelp(on ? 'touchHelp' : 'flightHelp');
    if (on) {
      this.help.hidden = false;
      this._helpTimer = setTimeout(() => { this.help.hidden = true; }, 9000);
    }
  }

  refreshText() {
    this.title.textContent = t('title');
    this.regionEl.textContent = this.region ? t(`region.${this.region}`) : '';
    this.help.textContent = t(this.helpKey);
    this.hint.textContent = t('clickToLook');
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

  update(dt, info) {
    const { region, position, renderInfo, terrain, trees, timeOfDay, flight } = info;
    if (region !== this.region) {
      this.region = region;
      this.regionEl.textContent = t(`region.${region}`);
      this.regionEl.classList.remove('flash');
      void this.regionEl.offsetWidth;
      this.regionEl.classList.add('flash');
    }
    this._acc += dt;
    this._frames++;
    if (this._acc < 0.25) return;
    this._fps = this._frames / this._acc;
    this._acc = 0;
    this._frames = 0;
    const hh = Math.floor(timeOfDay), mm = Math.floor((timeOfDay % 1) * 60);
    const clock = `${String(hh).padStart(2, '0')}:${String(mm).padStart(2, '0')}`;
    let lines = `<b>${this._fps.toFixed(0)}</b> fps · ${renderInfo.calls} draw · ${(renderInfo.triangles / 1e6).toFixed(2)}M tri · ${clock}<br>`;
    if (flight) {
      const bar = (v) => '▮'.repeat(Math.round(v * 10)).padEnd(10, '▯');
      lines +=
        `<b>${t(`mode.${flight.mode}`)}</b> · ${t(`status.${flight.status}`)}${flight.phase ? ` (${flight.phase})` : ''}<br>` +
        `${t('speed')} <b>${(flight.speed * 3.6).toFixed(0)}</b> km/h · ${t('altitude')} <b>${position.y.toFixed(0)}</b> m · ${t('agl')} ${flight.agl.toFixed(0)} m<br>` +
        // on phones the throttle and energy are on the touch pad
        (this.touch ? '' : `${t('throttle')} ${bar(flight.throttle)} ${(flight.throttle * 100).toFixed(0)}% · ${t('energy')} ${bar(flight.energy)}${flight.abLock ? ' ⏳' : ''}<br>`);
    }
    if (!this.touch) lines += `x ${position.x.toFixed(0)} · z ${position.z.toFixed(0)} · chunks ${terrain.visible} · trees ${trees}`;
    this.tele.innerHTML = lines.replace(/<br>$/, '');
  }
}
