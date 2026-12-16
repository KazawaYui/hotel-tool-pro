// Loading screen, WebGL 2 error screen, generic error.
import { t } from './i18n.js';

export function showWebGLError() {
  const el = document.getElementById('webgl-error');
  el.innerHTML = `
    <div class="card">
      <div class="logo-mark">LW</div>
      <h1>${t('webgl2')}</h1>
      <p>${t('webgl2Detail')}</p>
      <p class="sub">Please enable WebGL 2 and hardware acceleration · 请启用 WebGL 2 和硬件加速</p>
    </div>`;
  el.hidden = false;
  document.getElementById('loading').hidden = true;
}

export function showError(err) {
  const el = document.getElementById('webgl-error');
  el.innerHTML = `<div class="card"><h1>${t('error')}</h1><pre>${String(err?.stack || err).replace(/</g, '&lt;')}</pre></div>`;
  el.hidden = false;
  document.getElementById('loading').hidden = true;
}

export class LoadingScreen {
  constructor() {
    this.el = document.getElementById('loading');
    this.bar = this.el.querySelector('.bar > i');
    this.label = this.el.querySelector('.stage');
    this.el.querySelector('.title').textContent = t('title');
  }
  set(progress, stage) {
    this.bar.style.width = `${Math.round(progress * 100)}%`;
    if (stage) this.label.textContent = t(`stage.${stage}`);
  }
  hide() {
    this.el.classList.add('done');
    setTimeout(() => { this.el.hidden = true; }, 600);
  }
}
