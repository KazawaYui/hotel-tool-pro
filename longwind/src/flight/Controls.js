// Keyboard + mouse input for flying.
//   W/S throttle · A/D bank · mouse or ↑/↓ pitch · Space / Z (or Ctrl) up/down
//   Shift afterburner · B airbrake · Q/E dodge roll · T transform
//   F auto-land · G cruise · C camera · digits: dev teleports
// The mouse drives a virtual stick that re-centres by itself, so moving the
// mouse gives a turn/pitch rate. Without pointer lock, drag with the button.
// On phones the on-screen pad (ui/TouchControls.js) feeds `touch` instead.
import { clamp } from '../core/math.js';
import { createInput } from './FlightModel.js';

const ACTIONS = {
  KeyQ: 'rollLeft', KeyE: 'rollRight', KeyT: 'transform', KeyF: 'autoland', KeyG: 'cruise',
  KeyC: 'camera', KeyM: 'sound', Tab: 'map',
  Digit1: 'tp1', Digit2: 'tp2', Digit3: 'tp3', Digit4: 'tp4', Digit5: 'tp5', Digit0: 'tp0',
};
const BLOCK_DEFAULT = new Set(['Space', 'ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight', 'Tab', 'KeyZ']);

export class Controls {
  constructor(dom, settings = {}) {
    this.dom = dom;
    this.keys = new Set();
    this.pressed = new Set();
    this.stick = { x: 0, y: 0 };
    this._moved = false;
    this.dragging = false;
    this.enabled = true;
    this.invertY = !!settings.invertY;
    this.sensitivity = 0.0032;
    this.input = createInput();
    this.touch = null; // TouchControls.state, once the touch pad is on
    this._bind();
  }

  _bind() {
    const dom = this.dom;
    dom.addEventListener('click', () => {
      if (!this.enabled || this.touch?.enabled || document.pointerLockElement === dom || !dom.requestPointerLock) return;
      try { dom.requestPointerLock()?.catch?.(() => {}); } catch { /* blocked in some frames */ }
    });
    dom.addEventListener('mousedown', () => { this.dragging = !this.touch?.enabled; });
    window.addEventListener('mouseup', () => { this.dragging = false; });
    window.addEventListener('mousemove', (e) => {
      if (!this.enabled) return;
      if (document.pointerLockElement !== dom && !this.dragging) return;
      this.stick.x = clamp(this.stick.x + e.movementX * this.sensitivity, -1, 1);
      this.stick.y = clamp(this.stick.y - e.movementY * this.sensitivity, -1, 1);
      this._moved = true;
    });
    window.addEventListener('keydown', (e) => {
      if (!this.enabled) return;
      const tgt = e.target;
      if (tgt instanceof HTMLInputElement || tgt instanceof HTMLSelectElement || tgt instanceof HTMLTextAreaElement) return;
      if (BLOCK_DEFAULT.has(e.code)) e.preventDefault();
      if (!e.repeat && ACTIONS[e.code]) this.pressed.add(ACTIONS[e.code]);
      this.keys.add(e.code);
    });
    window.addEventListener('keyup', (e) => this.keys.delete(e.code));
    window.addEventListener('blur', () => { this.keys.clear(); this.dragging = false; });
  }

  // Returns true once for an edge-triggered action.
  take(action) {
    if (!this.pressed.has(action)) return false;
    this.pressed.delete(action);
    return true;
  }

  update(dt) {
    const k = this.keys;
    const inp = Object.assign(this.input, createInput());
    if (!this.enabled) { this.pressed.clear(); return inp; }
    const has = (...codes) => codes.some((c) => k.has(c));
    inp.throttle = (has('KeyW') ? 1 : 0) - (has('KeyS') ? 1 : 0);
    // the stick re-centres when the mouse rests
    if (!this._moved) {
      const decay = Math.exp(-3 * dt);
      this.stick.x *= decay;
      this.stick.y *= decay;
    }
    this._moved = false;
    const sx = Math.abs(this.stick.x) > 0.04 ? this.stick.x : 0;
    const sy = Math.abs(this.stick.y) > 0.04 ? this.stick.y : 0;
    inp.bank = clamp((has('KeyD', 'ArrowRight') ? 1 : 0) - (has('KeyA', 'ArrowLeft') ? 1 : 0) + sx, -1, 1);
    let pitch = (has('ArrowUp') ? 1 : 0) - (has('ArrowDown') ? 1 : 0) + sy;
    inp.vertical = (has('Space') ? 1 : 0) - (has('KeyZ', 'ControlLeft', 'ControlRight') ? 1 : 0);
    inp.ab = has('ShiftLeft', 'ShiftRight');
    inp.brake = has('KeyB');
    if (this.take('rollLeft')) inp.roll = -1;
    if (this.take('rollRight')) inp.roll = 1;
    inp.transform = this.take('transform');
    const tc = this.touch;
    if (tc?.enabled) {
      inp.bank = clamp(inp.bank + tc.x, -1, 1);
      pitch += tc.y;
      inp.vertical = clamp(inp.vertical + (tc.up ? 1 : 0) - (tc.down ? 1 : 0), -1, 1);
      inp.ab ||= tc.ab;
      inp.brake ||= tc.brake;
      // the slider is absolute; keep steering the throttle after release
      // until it gets there (TouchControls.sync clears throttlePending)
      if (tc.throttleDrag || tc.throttlePending) inp.throttleTarget = tc.throttle;
      if (tc.throttleDrag) inp.manualThrottle = true;
    }
    // "invert pitch" (settings) flips mouse, arrows and the touch stick alike
    inp.pitch = clamp(pitch, -1, 1) * (this.invertY ? -1 : 1);
    return inp;
  }
}
