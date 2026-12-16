// Free-flight camera for exploring the world (debug / photo mode since
// stage 2; enable with ?free=1 or the dev panel).
import * as THREE from 'three';
import { AIRPORTS, GATE, airportToWorld } from '../world/constants.js';
import { clamp, damp } from '../core/math.js';

export class SpectatorCamera {
  constructor(camera, dom, world) {
    this.camera = camera;
    this.dom = dom;
    this.world = world;
    this.yaw = 0;
    this.pitch = 0;
    this.speed = 140;
    this.keys = new Set();
    this.vel = new THREE.Vector3();
    this.mode = 'free'; // free | orbit
    this.orbit = { center: new THREE.Vector3(), radius: 900, angle: 0, height: 300 };
    this.dragging = false;
    this.enabled = true;
    this._bind();
  }

  _bind() {
    const dom = this.dom;
    dom.addEventListener('click', () => {
      if (!this.enabled) return;
      if (document.pointerLockElement !== dom && dom.requestPointerLock) {
        try { const p = dom.requestPointerLock(); p?.catch?.(() => {}); } catch { /* iframe may block */ }
      }
    });
    dom.addEventListener('mousedown', () => { this.dragging = true; });
    window.addEventListener('mouseup', () => { this.dragging = false; });
    window.addEventListener('mousemove', (e) => {
      if (!this.enabled) return;
      const locked = document.pointerLockElement === dom;
      if (!locked && !this.dragging) return;
      this.yaw -= e.movementX * 0.0022;
      this.pitch = clamp(this.pitch - e.movementY * 0.0022, -1.5, 1.5);
    });
    dom.addEventListener('wheel', (e) => {
      if (!this.enabled) return;
      this.speed = clamp(this.speed * (e.deltaY > 0 ? 0.85 : 1.18), 10, 2000);
      e.preventDefault();
    }, { passive: false });
    window.addEventListener('keydown', (e) => {
      if (!this.enabled) return;
      if (e.target instanceof HTMLInputElement || e.target instanceof HTMLSelectElement) return;
      this.keys.add(e.code);
      if (['Space', 'ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight', 'Tab'].includes(e.code)) e.preventDefault();
      if (e.code.startsWith('Digit')) {
        const n = Number(e.code.slice(5));
        if (n >= 1 && n <= 4) this.gotoAirport(n - 1);
        if (n === 5) this.gotoGate();
        if (n === 0) this.gotoOverview();
      }
      if (e.code === 'KeyC') this.toggleMode();
    });
    window.addEventListener('keyup', (e) => this.keys.delete(e.code));
    window.addEventListener('blur', () => this.keys.clear());
  }

  // Take over from another camera without a jump.
  syncFromCamera() {
    const d = new THREE.Vector3();
    this.camera.getWorldDirection(d);
    this.yaw = Math.atan2(-d.x, -d.z);
    this.pitch = Math.asin(clamp(d.y, -1, 1));
    this.camera.up.set(0, 1, 0);
    this.vel.set(0, 0, 0);
    this.mode = 'free';
  }

  lookAt(target) {
    const d = new THREE.Vector3().subVectors(target, this.camera.position);
    this.yaw = Math.atan2(-d.x, -d.z);
    this.pitch = Math.atan2(d.y, Math.hypot(d.x, d.z));
  }

  gotoAirport(i) {
    const ap = AIRPORTS[i];
    const [x, z] = airportToWorld(ap, -ap.runwayLength / 2 - 260, -60);
    this.camera.position.set(x, ap.elev + 45, z);
    const [tx, tz] = airportToWorld(ap, 100, 60);
    this.lookAt(new THREE.Vector3(tx, ap.elev, tz));
    this.mode = 'free';
  }

  gotoGate() {
    const g = this.world.gate.openingCenter;
    this.camera.position.set(g.x + GATE.axisX * 900, g.y + 80, g.z + GATE.axisZ * 900);
    this.lookAt(new THREE.Vector3(g.x, g.y + 80, g.z));
    this.mode = 'free';
  }

  gotoOverview() {
    this.camera.position.set(0, 4200, 9000);
    this.lookAt(new THREE.Vector3(0, 0, 0));
    this.mode = 'free';
  }

  toggleMode() {
    if (this.mode === 'free') {
      const dir = new THREE.Vector3(0, 0, -1).applyEuler(new THREE.Euler(this.pitch, this.yaw, 0, 'YXZ'));
      const c = this.camera.position.clone().addScaledVector(dir, 900);
      c.y = Math.max(c.y, this.world.groundAt(c.x, c.z) + 60);
      this.orbit.center.copy(c);
      this.orbit.angle = Math.atan2(this.camera.position.x - c.x, this.camera.position.z - c.z);
      this.orbit.radius = 900;
      this.orbit.height = this.camera.position.y - c.y;
      this.mode = 'orbit';
    } else {
      this.mode = 'free';
    }
  }

  update(dt) {
    const cam = this.camera;
    const k = this.keys;
    // arrow keys look
    const look = 1.4 * dt;
    if (k.has('ArrowLeft')) this.yaw += look;
    if (k.has('ArrowRight')) this.yaw -= look;
    if (k.has('ArrowUp')) this.pitch = clamp(this.pitch + look, -1.5, 1.5);
    if (k.has('ArrowDown')) this.pitch = clamp(this.pitch - look, -1.5, 1.5);

    if (this.mode === 'orbit') {
      const o = this.orbit;
      o.angle += dt * 0.08;
      cam.position.set(o.center.x + Math.sin(o.angle) * o.radius, o.center.y + o.height, o.center.z + Math.cos(o.angle) * o.radius);
      this.lookAt(o.center);
    } else {
      const boost = k.has('ShiftLeft') || k.has('ShiftRight') ? 5 : 1;
      const fwd = new THREE.Vector3(-Math.sin(this.yaw) * Math.cos(this.pitch), Math.sin(this.pitch), -Math.cos(this.yaw) * Math.cos(this.pitch));
      const right = new THREE.Vector3(Math.cos(this.yaw), 0, -Math.sin(this.yaw));
      const want = new THREE.Vector3();
      if (k.has('KeyW')) want.add(fwd);
      if (k.has('KeyS')) want.sub(fwd);
      if (k.has('KeyD')) want.add(right);
      if (k.has('KeyA')) want.sub(right);
      if (k.has('Space')) want.y += 1;
      if (k.has('ControlLeft') || k.has('ControlRight') || k.has('KeyZ')) want.y -= 1;
      if (want.lengthSq() > 0) want.normalize().multiplyScalar(this.speed * boost);
      this.vel.lerp(want, damp(4, dt));
      cam.position.addScaledVector(this.vel, dt);
    }
    const ground = this.world.groundAt(cam.position.x, cam.position.z, cam.position.y) + 3;
    if (cam.position.y < ground) cam.position.y = ground;
    cam.position.x = clamp(cam.position.x, -14000, 14000);
    cam.position.z = clamp(cam.position.z, -14000, 14000);
    cam.position.y = Math.min(cam.position.y, 9000);
    cam.rotation.set(this.pitch, this.yaw, 0, 'YXZ');
  }
}
