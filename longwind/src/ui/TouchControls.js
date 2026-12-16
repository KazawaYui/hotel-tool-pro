// On-screen controls for phones and tablets.
//   Left side: a floating stick (appears under the thumb). Up = nose up,
//   sideways = bank. Right side: throttle slider (absolute), hold buttons
//   Up / Down / Afterburner / Brake and the two dodge rolls. Top right:
//   transform, cruise, auto-land, camera, help and full screen.
// The buttons feed the same input as the keyboard (see Controls.js): hold
// buttons and the stick are read every frame from `state`, taps become the
// same edge-triggered actions as Q/E/T/F/G/C.
import { clamp } from '../core/math.js';
import { t, onLangChange } from './i18n.js';

const DEAD = 0.12;
const CURVE = 1.4;
const STICK_R = 56; // px, knob travel

// Stick deflection (−1..1) → input, with a dead zone and a soft centre.
export function stickCurve(v, dead = DEAD, k = CURVE) {
  const a = Math.min(Math.abs(v), 1);
  if (a <= dead) return 0;
  return Math.sign(v) * ((a - dead) / (1 - dead)) ** k;
}

// Vertical slider: top = 1, bottom = 0.
export function sliderValue(y, top, height) {
  return clamp(1 - (y - top) / height, 0, 1);
}

// Touch UI by default on coarse-pointer devices; ?touch=1 / ?touch=0 force it.
export function wantsTouch(params) {
  const force = params?.get('touch');
  if (force === '1') return true;
  if (force === '0') return false;
  return typeof matchMedia === 'function' && matchMedia('(pointer: coarse)').matches;
}

const svg = (d, extra = '') =>
  `<svg viewBox="0 0 24 24" aria-hidden="true" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round">${d ? `<path d="${d}"/>` : ''}${extra}</svg>`;
const ICON = {
  up: svg('M5 15l7-8 7 8'),
  down: svg('M5 9l7 8 7-8'),
  ab: svg('M4 12h3M5 7l3 2M5 17l3-2', '<path d="M10 12c0-3 3-5 10-5-2 2-2 8 0 10-7 0-10-2-10-5z"/>'),
  brake: svg('M6 5v14M18 5v14M6 12h12'),
  rollL: svg('M4 12a8 8 0 1 0 3-6.2M7 2v4h4'), // counter-clockwise
  rollR: svg('M20 12a8 8 0 1 1-3-6.2M17 2v4h-4'), // clockwise
  transform: svg('M4 12a8 8 0 0 1 13.7-5.6M20 12a8 8 0 0 1-13.7 5.6M18 3v4h-4M6 21v-4h4'),
  cruise: svg('M5 7l5 5-5 5M12 7l5 5-5 5'),
  land: svg('M12 4v10M7 9l5 5 5-5M4 20h16'),
  camera: svg('M8 7l1.5-3h5L16 7', '<rect x="3" y="7" width="18" height="13" rx="2.5"/><circle cx="12" cy="13.5" r="3.6"/>'),
  help: svg('M9.2 9a3 3 0 1 1 4.3 2.7c-.9.5-1.5 1.1-1.5 2.1v.7M12 18h.01'),
  full: svg('M4 9V4h5M15 4h5v5M20 15v5h-5M9 20H4v-5'),
};

// [id, icon, label key, kind]; hold buttons set state[id], taps emit actions.
const HOLD = [
  ['up', 'up', 'touch.up'],
  ['ab', 'ab', 'touch.ab'],
  ['down', 'down', 'touch.down'],
  ['brake', 'brake', 'touch.brake'],
];
const ROLLS = [
  ['rollLeft', 'rollL', 'touch.rollL'],
  ['rollRight', 'rollR', 'touch.rollR'],
];
const TOP = [
  ['transform', 'transform', 'touch.transform'],
  ['cruise', 'cruise', 'touch.cruise'],
  ['autoland', 'land', 'touch.land'],
  ['camera', 'camera', 'touch.camera'],
  ['help', 'help', 'touch.help'],
  ['fullscreen', 'full', 'touch.full'],
];

export class TouchControls {
  // onAction(name): tap actions (rollLeft, transform, cruise, …)
  constructor(root, { onAction, onHelp } = {}) {
    this.root = root;
    this.onAction = onAction;
    this.onHelp = onHelp;
    this.enabled = false;
    this.state = {
      enabled: false,
      x: 0, // bank −1..1
      y: 0, // pitch −1..1 (up = nose up)
      up: false, down: false, ab: false, brake: false,
      throttle: 0, // slider value 0..1
      throttleDrag: false, // finger on the slider
      throttlePending: false, // released, flight throttle still catching up
    };
    this._stickId = null;
    this._throttleId = null;
    this._labels = [];
  }

  enable() {
    if (this.enabled) return;
    this.enabled = true;
    this.state.enabled = true;
    document.body.classList.add('touch');
    this._build();
    this.refreshText();
    onLangChange(() => this.refreshText());
    const reset = () => this.reset();
    window.addEventListener('blur', reset);
    document.addEventListener('visibilitychange', reset);
  }

  setVisible(on) {
    if (this.el) this.el.hidden = !on;
    if (!on) this.reset();
  }

  reset() {
    const s = this.state;
    s.x = s.y = 0;
    s.up = s.down = s.ab = s.brake = false;
    s.throttleDrag = false;
    this._stickId = this._throttleId = null;
    this.el?.querySelectorAll('.pressed').forEach((b) => b.classList.remove('pressed'));
    if (this.knob) this._hideStick();
  }

  _build() {
    const el = document.createElement('div');
    el.id = 'touch';
    const btn = (id, icon, label, cls) =>
      `<button type="button" class="tc-btn ${cls}" data-id="${id}">${ICON[icon]}<span data-label="${label}"></span></button>`;
    el.innerHTML = `
      <div class="tc-stickzone"><div class="tc-stick" hidden><i></i></div></div>
      <div class="tc-top">${TOP.map(([id, icon, label]) => btn(id, icon, label, 'tc-small')).join('')}</div>
      <div class="tc-rolls">${ROLLS.map(([id, icon, label]) => btn(id, icon, label, 'tc-roll tc-tap')).join('')}</div>
      <div class="tc-hold">${HOLD.map(([id, icon, label]) => btn(id, icon, label, `tc-big tc-hold-${id}`)).join('')}</div>
      <div class="tc-throttle"><div class="tc-fill"></div><div class="tc-grip"></div><span class="tc-pct">0%</span><span class="tc-name" data-label="touch.throttle"></span></div>
      <div class="tc-rotate" data-label="touch.rotate"></div>`;
    document.body.appendChild(el);
    this.el = el;
    this.zone = el.querySelector('.tc-stickzone');
    this.base = el.querySelector('.tc-stick');
    this.knob = this.base.querySelector('i');
    this.throttleEl = el.querySelector('.tc-throttle');
    this.fill = el.querySelector('.tc-fill');
    this.grip = el.querySelector('.tc-grip');
    this.pct = el.querySelector('.tc-pct');
    this.abBtn = el.querySelector('[data-id="ab"]');
    this.btn = Object.fromEntries([...el.querySelectorAll('[data-id]')].map((b) => [b.dataset.id, b]));
    this._labels = [...el.querySelectorAll('[data-label]')];

    // no long-press menus, text selection or page scrolling from the pad
    el.addEventListener('contextmenu', (e) => e.preventDefault());
    el.addEventListener('touchmove', (e) => e.preventDefault(), { passive: false });

    this._bindStick();
    this._bindThrottle();
    for (const [id] of HOLD) this._bindHold(this.btn[id], id);
    for (const [id] of [...ROLLS, ...TOP]) this._bindTap(this.btn[id], id);
    if (!document.fullscreenEnabled || !document.documentElement.requestFullscreen) this.btn.fullscreen.hidden = true;
  }

  refreshText() {
    for (const n of this._labels) n.textContent = t(n.dataset.label);
    for (const b of Object.values(this.btn || {})) b.setAttribute('aria-label', b.querySelector('span')?.textContent || '');
  }

  _capture(e) {
    try { e.currentTarget.setPointerCapture(e.pointerId); } catch { /* pointer already gone */ }
  }

  _bindHold(b, id) {
    const s = this.state;
    let pid = null;
    b.addEventListener('pointerdown', (e) => {
      e.preventDefault();
      this._capture(e);
      pid = e.pointerId;
      s[id] = true;
      b.classList.add('pressed');
    });
    const up = (e) => {
      if (e.pointerId !== pid) return;
      pid = null;
      s[id] = false;
      b.classList.remove('pressed');
    };
    b.addEventListener('pointerup', up);
    b.addEventListener('pointercancel', up);
    b.addEventListener('lostpointercapture', up);
  }

  _bindTap(b, id) {
    b.addEventListener('pointerdown', (e) => {
      e.preventDefault();
      b.classList.add('pressed');
      setTimeout(() => b.classList.remove('pressed'), 140);
      navigator.vibrate?.(8);
      if (id === 'help') this.onHelp?.();
      else if (id === 'fullscreen') this._toggleFullscreen();
      else this.onAction?.(id);
    });
  }

  async _toggleFullscreen() {
    try {
      if (document.fullscreenElement) await document.exitFullscreen();
      else {
        await document.documentElement.requestFullscreen({ navigationUI: 'hide' });
        await screen.orientation?.lock?.('landscape').catch(() => {});
      }
    } catch { /* not allowed here (e.g. inside a frame) */ }
  }

  _bindStick() {
    const z = this.zone, s = this.state;
    let cx = 0, cy = 0;
    z.addEventListener('pointerdown', (e) => {
      if (this._stickId != null) return;
      e.preventDefault();
      this._capture(e);
      this._stickId = e.pointerId;
      const r = z.getBoundingClientRect();
      // keep the whole base inside the zone
      cx = clamp(e.clientX, r.left + STICK_R + 8, r.right - STICK_R - 8);
      cy = clamp(e.clientY, r.top + STICK_R + 8, r.bottom - STICK_R - 8);
      this.base.style.left = `${cx - r.left}px`;
      this.base.style.top = `${cy - r.top}px`;
      this.base.hidden = false;
      this._moveStick(e.clientX - cx, e.clientY - cy);
    });
    z.addEventListener('pointermove', (e) => {
      if (e.pointerId !== this._stickId) return;
      this._moveStick(e.clientX - cx, e.clientY - cy);
    });
    const end = (e) => {
      if (e.pointerId !== this._stickId) return;
      this._stickId = null;
      s.x = s.y = 0;
      this._hideStick();
    };
    z.addEventListener('pointerup', end);
    z.addEventListener('pointercancel', end);
    z.addEventListener('lostpointercapture', end);
  }

  _moveStick(dx, dy) {
    const d = Math.hypot(dx, dy);
    if (d > STICK_R) { dx *= STICK_R / d; dy *= STICK_R / d; }
    this.knob.style.transform = `translate(${dx}px, ${dy}px)`;
    this.state.x = stickCurve(dx / STICK_R);
    this.state.y = stickCurve(-dy / STICK_R);
  }

  _hideStick() {
    this.knob.style.transform = '';
    this.base.hidden = true;
  }

  _bindThrottle() {
    const el = this.throttleEl, s = this.state;
    const set = (e) => {
      const r = el.getBoundingClientRect();
      // a little margin so 0 % and 100 % are easy to reach
      s.throttle = sliderValue(e.clientY, r.top + 10, r.height - 20);
    };
    el.addEventListener('pointerdown', (e) => {
      if (this._throttleId != null) return;
      e.preventDefault();
      this._capture(e);
      this._throttleId = e.pointerId;
      s.throttleDrag = true;
      el.classList.add('pressed');
      set(e);
    });
    el.addEventListener('pointermove', (e) => { if (e.pointerId === this._throttleId) set(e); });
    const end = (e) => {
      if (e.pointerId !== this._throttleId) return;
      this._throttleId = null;
      s.throttleDrag = false;
      s.throttlePending = true;
      el.classList.remove('pressed');
    };
    el.addEventListener('pointerup', end);
    el.addEventListener('pointercancel', end);
    el.addEventListener('lostpointercapture', end);
  }

  // Once per frame: mirror the flight state on the controls.
  sync({ throttle, energy, abLock, apMode }) {
    if (!this.enabled) return;
    const s = this.state;
    if (s.throttlePending && (Math.abs(throttle - s.throttle) < 0.01 || apMode)) s.throttlePending = false;
    const shown = s.throttleDrag || s.throttlePending ? s.throttle : throttle;
    if (shown !== this._shown) {
      this._shown = shown;
      this.fill.style.height = `${(shown * 100).toFixed(1)}%`;
      this.grip.style.bottom = `calc(${(shown * 100).toFixed(1)}% - 4px)`;
      this.pct.textContent = `${Math.round(shown * 100)}%`;
    }
    const e = Math.round(energy * 100);
    if (e !== this._energy) {
      this._energy = e;
      this.abBtn.style.setProperty('--energy', `${e}%`);
    }
    this.abBtn.classList.toggle('locked', !!abLock);
    this.btn.cruise.classList.toggle('on', apMode === 'cruise');
    this.btn.autoland.classList.toggle('on', apMode === 'autoland');
  }
}
