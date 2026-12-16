// Flight cameras, cycled with C: chase, far chase, cockpit, cinematic orbit.
// The chase offset is smoothed in the mech's frame (not world space), so the
// camera does not fall behind at high speed.
import * as THREE from 'three';
import { clamp, damp, smoothstep } from '../core/math.js';

export const CAMERA_MODES = ['chase', 'far', 'cockpit', 'orbit'];
const BASE_FOV = 62;
const DIST = { fighter: 30, hybrid: 26, mech: 30 };

const _e = new THREE.Euler(0, 0, 0, 'YXZ');
const _q = new THREE.Quaternion();
const _v = new THREE.Vector3();
const _t = new THREE.Vector3();
const _up = new THREE.Vector3();

export class ChaseCamera {
  constructor(camera, world) {
    this.camera = camera;
    this.world = world;
    this.mode = 'chase';
    this.offset = new THREE.Vector3(0, 8, 30);
    this.shake = 0;
    this.orbitAngle = 0;
    this.time = 0;
    this.snap = true;
  }

  cycle() {
    this.mode = CAMERA_MODES[(CAMERA_MODES.indexOf(this.mode) + 1) % CAMERA_MODES.length];
    this.snap = true;
    return this.mode;
  }

  impact(strength) { this.shake = Math.min(1.2, this.shake + strength); }

  update(dt, f, mech) {
    this.time += dt;
    const cam = this.camera;
    const pos = f.pos;
    const speedFrac = smoothstep(60, 470, f.speed);
    this.shake = Math.max(0, this.shake - dt * 1.8);
    const shakeAmp = this.shake * 0.9 + (f.ab ? 0.12 : 0) + (f.onGround ? smoothstep(20, 90, f.speed) * 0.05 : 0);
    mech.hidden = false;

    let fov = BASE_FOV + speedFrac * 14 + (f.ab ? 5 : 0);
    if (this.mode === 'cockpit') {
      // no cockpit interior is modelled, so the body is hidden in this view
      mech.hidden = true;
      mech.worldPoint(mech.cockpitAnchor(f.mode), _v);
      cam.position.copy(_v);
      cam.quaternion.copy(mech.group.quaternion);
      // the humanoid's body leans; look along the flight direction instead
      if (f.mode === 'mech') cam.quaternion.setFromEuler(_e.set(f.pitch, f.heading, f.bank * 0.4 + f.roll, 'YXZ'));
      fov = 70 + speedFrac * 10;
    } else if (this.mode === 'orbit') {
      this.orbitAngle += dt * 0.22;
      const r = 48 + speedFrac * 20;
      cam.position.set(pos.x + Math.sin(this.orbitAngle) * r, pos.y + 9 + Math.sin(this.orbitAngle * 0.7) * 6, pos.z + Math.cos(this.orbitAngle) * r);
      this._groundClamp();
      cam.up.set(0, 1, 0);
      cam.lookAt(pos);
    } else {
      const form = f.morph ? f.morph.to : f.mode;
      const dist = (DIST[form] ?? 28) * (this.mode === 'far' ? 2.2 : 1) * (1 + speedFrac * 0.18);
      const height = dist * (f.onGround ? 0.24 : 0.2);
      // camera frame follows heading and part of pitch / bank
      _e.set(f.pitch * 0.75, f.heading, (f.bank + f.roll * 0.15) * 0.25, 'YXZ');
      _q.setFromEuler(_e);
      _v.set(0, height, dist).applyQuaternion(_q);
      if (this.snap) { this.offset.copy(_v); this.snap = false; }
      this.offset.lerp(_v, damp(5, dt));
      cam.position.copy(pos).add(this.offset);
      this._groundClamp();
      // look a little ahead of the mech
      f.forward(_t).multiplyScalar(18).add(pos);
      _t.y += 2.5;
      _up.set(0, 1, 0).applyQuaternion(_q);
      cam.up.copy(_up);
      cam.lookAt(_t);
    }

    if (shakeAmp > 0.001) {
      const t = this.time * 31;
      cam.position.x += Math.sin(t * 1.13) * shakeAmp;
      cam.position.y += Math.sin(t * 1.71 + 1) * shakeAmp * 0.7;
      cam.position.z += Math.sin(t * 0.87 + 2) * shakeAmp;
    }
    fov = clamp(fov, 40, 95);
    if (Math.abs(cam.fov - fov) > 0.01) {
      cam.fov += (fov - cam.fov) * damp(3, dt);
      cam.updateProjectionMatrix();
    }
  }

  _groundClamp() {
    const p = this.camera.position;
    const g = this.world.groundAt(p.x, p.z, p.y) + 2;
    if (p.y < g) p.y = g;
  }
}
