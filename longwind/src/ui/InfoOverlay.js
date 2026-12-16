// Stage-1 overlay: logo + current region (top-left), help line, and a small
// telemetry readout. The full HUD arrives in stage 3.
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
      <div class="hint"></div>`;
    this.title = root.querySelector('.brand-title');
    this.regionEl = root.querySelector('.region-name');
    this.tele = root.querySelector('.telemetry');
    this.help = root.querySelector('.help');
    this.hint = root.querySelector('.hint');
    this.region = '';
    this.helpVisible = true;
    this._fps = 60;
    this._acc = 0;
    this._frames = 0;
    this.refreshText();
    onLangChange(() => this.refreshText());
    window.addEventListener('keydown', (e) => {
      if (e.code === 'KeyH') { this.helpVisible = !this.helpVisible; this.help.hidden = !this.helpVisible; }
    });
    document.addEventListener('pointerlockchange', () => {
      this.hint.hidden = !!document.pointerLockElement;
    });
  }

  refreshText() {
    this.title.textContent = t('title');
    this.regionEl.textContent = this.region ? t(`region.${this.region}`) : '';
    this.help.textContent = t('spectatorHelp');
    this.hint.textContent = t('clickToLook');
  }

  update(dt, { region, position, speed, timeOfDay, renderInfo, terrain, trees }) {
    if (region !== this.region) {
      this.region = region;
      this.regionEl.textContent = t(`region.${region}`);
      this.regionEl.classList.remove('flash');
      void this.regionEl.offsetWidth;
      this.regionEl.classList.add('flash');
    }
    this._acc += dt;
    this._frames++;
    if (this._acc >= 0.5) {
      this._fps = this._frames / this._acc;
      this._acc = 0;
      this._frames = 0;
      const hh = Math.floor(timeOfDay), mm = Math.floor((timeOfDay % 1) * 60);
      this.tele.innerHTML =
        `<b>${this._fps.toFixed(0)}</b> fps · ${renderInfo.calls} draw · ${(renderInfo.triangles / 1e6).toFixed(2)}M tri<br>` +
        `${t('altitude')} ${position.y.toFixed(0)} m · ${t('speed')} ${(speed * 3.6).toFixed(0)} km/h · ${String(hh).padStart(2, '0')}:${String(mm).padStart(2, '0')}<br>` +
        `x ${position.x.toFixed(0)} · z ${position.z.toFixed(0)} · chunks ${terrain.visible} · trees ${trees}`;
    }
  }
}
