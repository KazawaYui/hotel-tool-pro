// Arcade flight model shared by the three forms.
//
// Attitude is kept as heading / pitch / bank angles (Euler YXZ, heading 0 =
// facing -Z, positive bank = left wing down). The craft flies along its nose
// at `speed`; `vy` adds vertical lift-jet motion (Space / Z, stall sink) and
// `kick` holds short impulses (dodge rolls, bounces). Banking turns the
// heading automatically. Ground and obstacles bounce the craft back and cost
// speed; nothing is fatal.
import * as THREE from 'three';
import { MODE_PARAMS, blendParams, nextMode, turnRateFor } from './modes.js';
import { clamp, damp, smoothstep, wrapAngle, easeInOut } from '../core/math.js';

const G = 9.81;
export const TRANSFORM_TIME = 1.1;
const ROLL_TIME = 0.55;
const ROLL_KICK = 85;
export const WORLD_SOFT = 9300;
const WORLD_HARD = 11500;
const CEILING_SOFT = 5500;
const CEILING_HARD = 8000;
export const GROUND_PAD = 0.4; // keeps the hull above runway decals

const _n = new THREE.Vector3();
const _e = new THREE.Euler(0, 0, 0, 'YXZ');

// Input expected by update(); Controls and Autopilot fill it in.
export function createInput() {
  return {
    throttle: 0, // -1..1 rate (S / W)
    throttleTarget: null, // 0..1 absolute (autopilot, touch slider)
    manualThrottle: false, // the player is moving the touch throttle slider
    bank: 0, // -1..1, +1 = bank right (D)
    pitch: 0, // -1..1 rate, +1 = nose up
    pitchTarget: null, // radians (autopilot)
    vertical: 0, // -1..1 (Z / Space)
    ab: false,
    brake: false,
    roll: 0, // -1 / +1 on the frame Q / E is pressed
    transform: false,
    drift: null, // {x, z} extra velocity (autopilot hover alignment)
  };
}

export class FlightModel {
  constructor(world, events) {
    this.world = world;
    this.events = events;
    this.pos = new THREE.Vector3();
    this.vel = new THREE.Vector3();
    this.kick = new THREE.Vector3();
    this.heading = 0;
    this.pitch = 0;
    this.bank = 0;
    this.roll = 0;
    this.pitchVel = 0;
    this.turnRate = 0;
    this.speed = 0;
    this.vy = 0;
    this.throttle = 0;
    this.energy = 1;
    this.ab = false;
    this.abLock = false;
    this._abIdle = 0;
    this.onGround = true;
    this.lift = 1;
    this.mode = 'fighter';
    this.morph = null;
    this.offsets = {};
    this.params = { ...MODE_PARAMS.fighter };
    this.rollT = 1;
    this.rollDir = 0;
    this.rollCooldown = 0;
    this.takeoffTimer = 0;
    this.boundary = 0;
    this.apMode = null;
    this.distance = 0;
    this._impactCooldown = 0;
  }

  // Ground clearance of each form, measured from the loaded models.
  setGroundOffsets(map) {
    Object.assign(this.offsets, map);
    this._refreshParams();
  }

  paramsFor(mode) {
    const p = MODE_PARAMS[mode];
    const off = this.offsets[mode];
    return off == null ? p : { ...p, groundOffset: off };
  }

  _refreshParams() {
    const m = this.morph;
    if (m) blendParams(this.paramsFor(m.from), this.paramsFor(m.to), smoothstep(0, 1, m.t), this.params);
    else Object.assign(this.params, this.paramsFor(this.mode));
  }

  get groundOffset() { return this.params.groundOffset + GROUND_PAD; }
  get transforming() { return !!this.morph; }

  get status() {
    if (this.apMode) return this.apMode;
    if (this.onGround) return 'landed';
    if (this.takeoffTimer > 0) return 'takeoff';
    if (this.params.hover > 0.5 && this.speed < 25) return 'hover';
    return 'flight';
  }

  spawn({ x, z, y = null, heading = 0, mode = this.mode, landed = true, speed = 0, throttle = 0 }) {
    this.mode = mode;
    this.morph = null;
    this._refreshParams();
    this.heading = heading;
    this.pitch = this.bank = this.roll = this.pitchVel = this.turnRate = 0;
    this.speed = speed;
    this.vy = 0;
    this.kick.set(0, 0, 0);
    this.throttle = throttle;
    this.rollT = 1;
    this.takeoffTimer = 0;
    this.apMode = null;
    const ground = this.world.groundAt(x, z, this.world.heightAt(x, z) + 5);
    if (landed) {
      this.onGround = true;
      this.pos.set(x, ground + this.groundOffset, z);
    } else {
      this.onGround = false;
      this.pos.set(x, Math.max(y ?? ground + 300, ground + this.groundOffset + 5), z);
    }
    this._composeVelocity();
  }

  // Next form in the cycle, or straight to `to` (hangar).
  requestTransform(to = nextMode(this.mode)) {
    if (this.morph || to === this.mode) return false;
    this.morph = { from: this.mode, to, t: 0, switched: false };
    this.events?.emit('transform', { from: this.morph.from, to: this.morph.to });
    return true;
  }

  forward(out = new THREE.Vector3()) {
    const cp = Math.cos(this.pitch);
    return out.set(-Math.sin(this.heading) * cp, Math.sin(this.pitch), -Math.cos(this.heading) * cp);
  }

  quaternion(out = new THREE.Quaternion()) {
    _e.set(this.pitch, this.heading, this.bank + this.roll, 'YXZ');
    return out.setFromEuler(_e);
  }

  update(dt, input) {
    if (dt <= 0) return;
    this._updateMorph(dt, input);
    const p = this.params;

    // Throttle
    if (input.throttleTarget != null) this.throttle += (clamp(input.throttleTarget, 0, 1) - this.throttle) * damp(3, dt);
    else this.throttle = clamp(this.throttle + input.throttle * 0.6 * dt, 0, 1);
    const brake = input.brake || (input.throttle < -0.5 && this.throttle <= 0.001);
    this.braking = brake;

    // Afterburner energy
    const wantAb = input.ab && !this.abLock && this.energy > 0;
    this.ab = wantAb;
    if (wantAb) {
      this.energy = Math.max(0, this.energy - 0.17 * dt);
      this._abIdle = 0;
      if (this.energy <= 0) this.abLock = true;
    } else {
      this._abIdle += dt;
      if (this._abIdle > 0.8) this.energy = Math.min(1, this.energy + (this.apMode === 'cruise' ? 0.16 : 0.1) * dt);
      if (this.abLock && this.energy > 0.25) this.abLock = false;
    }

    // Attitude
    if (this.onGround) this._groundAttitude(dt, input, p);
    else this._airAttitude(dt, input, p);

    // Dodge roll (Q / E)
    this.rollCooldown -= dt;
    if (input.roll && this.rollCooldown <= 0 && !this.onGround) {
      this.rollDir = Math.sign(input.roll);
      this.rollT = 0;
      this.rollCooldown = 1.0;
      this.kick.x += Math.cos(this.heading) * this.rollDir * ROLL_KICK;
      this.kick.z += -Math.sin(this.heading) * this.rollDir * ROLL_KICK;
      this.events?.emit('roll', { dir: this.rollDir });
    }
    if (this.rollT < 1) {
      this.rollT = Math.min(1, this.rollT + dt / ROLL_TIME);
      this.roll = -this.rollDir * Math.PI * 2 * easeInOut(this.rollT);
    } else this.roll = 0;

    // Airspeed: thrust against quadratic drag, gravity along the flight path
    const abBoost = this.ab ? (p.vab * p.vab) / (p.vmax * p.vmax) - 1 : 0;
    let thrust = (this.throttle + abBoost) * p.thrust;
    thrust *= 1 - 0.9 * smoothstep(CEILING_SOFT, CEILING_HARD, this.pos.y);
    const cd = p.thrust / (p.vmax * p.vmax);
    let drag = cd * this.speed * this.speed + p.linearDamp * this.speed * (1 - this.throttle);
    if (brake) drag += cd * this.speed * this.speed * 3 + 14;
    let accel = thrust - drag;
    if (this.onGround) accel -= brake ? 9 : this.throttle < 0.05 ? 1.2 : 0.3;
    else accel -= G * Math.sin(this.pitch) * p.gravity;
    this.speed = Math.max(0, this.speed + accel * dt);

    // Lift, stall and vertical jets
    this.lift = p.stall > 0 ? smoothstep(p.stall * 0.55, p.stall, this.speed) : 1;
    if (this.onGround) {
      this.vy = 0;
      const hoverLift = p.hover > 0.5 && input.vertical > 0.1;
      const rotateLift = p.rotate > 0 && this.speed > p.rotate && this.pitch > 0.08;
      const skimLift = p.hover > 0.5 && this.speed > 25 && this.pitch > 0.08;
      if (hoverLift || rotateLift || skimLift) {
        this.onGround = false;
        this.takeoffTimer = 2.5;
        this.vy = hoverLift ? p.climbRate * 0.5 : 2;
        this.pos.y += 0.3;
        this.events?.emit('takeoff', {});
      }
    } else {
      const sink = (1 - this.lift) * 22;
      let vyTarget = clamp(input.vertical, -1, 1) * p.climbRate - sink;
      if (this.pos.y > CEILING_SOFT) vyTarget = Math.min(vyTarget, -(this.pos.y - CEILING_SOFT) * 0.02);
      this.vy += (vyTarget - this.vy) * damp(2.5, dt);
      if (this.lift < 1 && p.hover < 0.5) this.pitch += (-0.35 - this.pitch) * (1 - this.lift) * 0.8 * dt;
      this.takeoffTimer = Math.max(0, this.takeoffTimer - dt);
    }

    this.kick.multiplyScalar(Math.exp(-3.5 * dt));
    this._drift = input.drift;
    this._composeVelocity();

    // Integrate in sub-steps of at most ~3 m so thin obstacles are not skipped
    const steps = clamp(Math.ceil((this.vel.length() * dt) / 3), 1, 24);
    const h = dt / steps;
    const before = this.pos.clone();
    for (let i = 0; i < steps; i++) {
      this.pos.addScaledVector(this.vel, h);
      if (this._collide(p)) this._composeVelocity();
    }
    this._bounds();
    this.distance += Math.hypot(this.pos.x - before.x, this.pos.z - before.z);
    this._impactCooldown -= dt;
  }

  _updateMorph(dt, input) {
    if (input.transform) this.requestTransform();
    const m = this.morph;
    if (m) {
      m.t = Math.min(1, m.t + dt / TRANSFORM_TIME);
      if (!m.switched && m.t >= 0.5) { m.switched = true; this.mode = m.to; }
      if (m.t >= 1) { this.morph = null; this.mode = m.to; }
    }
    this._refreshParams();
  }

  _airAttitude(dt, input, p) {
    let bankIn = clamp(input.bank, -1, 1);
    // Soft world edge: steer back toward the middle of the map.
    const edge = Math.max(Math.abs(this.pos.x), Math.abs(this.pos.z));
    this.boundary = smoothstep(WORLD_SOFT, WORLD_SOFT + 900, edge);
    if (this.boundary > 0) {
      const want = Math.atan2(this.pos.x, this.pos.z); // heading toward the origin
      const err = wrapAngle(want - this.heading);
      bankIn += (-clamp(err * 2, -1, 1) - bankIn) * this.boundary;
    }
    this.bank += (-bankIn * p.maxBank - this.bank) * damp(p.bankRate, dt);

    const cb = Math.cos(this.bank), sb = Math.sin(this.bank);
    let rate;
    if (input.pitchTarget != null) rate = clamp((input.pitchTarget - this.pitch) * 2.5, -p.pitchRate, p.pitchRate);
    else if (p.hover > 0.5 && Math.abs(input.pitch) < 0.05) rate = -this.pitch * 1.5; // hover forms self-level
    else rate = clamp(input.pitch, -1, 1) * p.pitchRate * (0.4 + 0.6 * Math.abs(cb));
    this.pitchVel += (rate - this.pitchVel) * damp(8, dt);
    this.pitch = clamp(this.pitch + this.pitchVel * dt, -p.maxPitch, p.maxPitch);

    // Banked turn; pulling while banked tightens it.
    let yawRate = turnRateFor(p, this.speed) * (this.bank / p.maxBank);
    if (input.pitchTarget == null) yawRate += Math.max(input.pitch, 0) * p.pitchRate * 0.5 * sb;
    this.turnRate = yawRate;
    this.heading = wrapAngle(this.heading + yawRate * dt);
  }

  _groundAttitude(dt, input, p) {
    this.bank += -this.bank * damp(6, dt);
    const steer = -clamp(input.bank, -1, 1);
    const rate = p.hover > 0.5 ? 1.2 : 0.55 * clamp(this.speed / 12, 0.15, 1);
    this.turnRate = steer * rate;
    this.heading = wrapAngle(this.heading + this.turnRate * dt);
    let target = 0;
    const pullUp = input.pitch > 0.1 || (input.pitchTarget ?? 0) > 0.05;
    if (p.rotate > 0 && this.speed > p.rotate * 0.85) {
      if (pullUp) target = 0.16;
      // with the throttle up it rotates on its own (not after a landing)
      else if (this.speed > p.rotate * 1.25 && this.throttle > 0.6) target = 0.12;
    }
    if (p.hover > 0.5 && this.speed > 25 && pullUp) target = 0.12;
    this.pitch += (target - this.pitch) * damp(2.5, dt);
    this.pitchVel = 0;
    this.boundary = 0;
  }

  _composeVelocity() {
    const cp = Math.cos(this.pitch);
    const s = this.speed;
    this.vel.set(-Math.sin(this.heading) * cp * s, Math.sin(this.pitch) * s + this.vy, -Math.cos(this.heading) * cp * s).add(this.kick);
    if (this._drift) { this.vel.x += this._drift.x; this.vel.z += this._drift.z; }
    if (this.onGround) this.vel.y = 0;
  }

  // Returns true when the velocity changed.
  _collide(p) {
    const pos = this.pos;
    let changed = false;
    const y0 = pos.y;
    const hit = this.world.resolveCollision(pos, p.radius);
    if (hit.hit) {
      if (hit.ny > 0.5) pos.y = y0; // tops are handled as ground below
      else if (hit.ny < -0.5) {
        this.vy = Math.min(this.vy, -8);
        this.pitch = Math.min(this.pitch, -0.1);
        this.speed *= 0.85;
        this._impact(0.5, hit.tag);
        changed = true;
      } else {
        this._wallHit(hit.nx, hit.nz, hit.tag);
        changed = true;
      }
    }
    const off = this.groundOffset;
    const ground = this.world.groundAt(pos.x, pos.z, pos.y - off);
    if (this.onGround) {
      if (pos.y - off > ground + 2.5) { this.onGround = false; this.vy = 0; changed = true; }
      else pos.y = ground + off;
    } else if (pos.y - off < ground) {
      this._touchdown(ground, off, p);
      changed = true;
    }
    return changed;
  }

  _touchdown(ground, off, p) {
    const sink = this.vel.y;
    const gentle = sink > -p.landSink && Math.abs(this.bank) < 0.5 && this.pitch > -0.2 &&
      this.pitch < 0.4 && this.speed < p.landSpeed && this.rollT >= 1;
    this.pos.y = ground + off;
    if (gentle) {
      this.onGround = true;
      this.vy = 0;
      this.kick.y = 0;
      this.pitch = Math.max(this.pitch, 0);
      this.events?.emit('landed', { speed: this.speed });
      return;
    }
    const n = this.world.normalAt(this.pos.x, this.pos.z, _n);
    const strength = clamp(-sink / 30 + this.speed / 400, 0.2, 1);
    this.vy = clamp(-sink * 0.45, 6, 30);
    this.speed *= 0.72;
    this.pitch = Math.max(this.pitch, 0.12);
    this.kick.x += n.x * 25;
    this.kick.z += n.z * 25;
    this.kick.y = Math.max(this.kick.y, 0);
    this.pos.y += 0.5;
    this._impact(strength, 'ground');
  }

  _wallHit(nx, nz, tag) {
    const fx = -Math.sin(this.heading), fz = -Math.cos(this.heading);
    const dot = fx * nx + fz * nz;
    if (dot < 0) this.heading = Math.atan2(-(fx - 1.6 * dot * nx), -(fz - 1.6 * dot * nz));
    const push = Math.max(20, this.speed * 0.25);
    this.kick.x += nx * push;
    this.kick.z += nz * push;
    this._impact(clamp(this.speed / 250, 0.3, 1), tag);
    this.speed *= 0.6;
  }

  _impact(strength, tag) {
    if (this._impactCooldown > 0) return;
    this._impactCooldown = 0.25;
    this.events?.emit('impact', { strength, tag });
  }

  _bounds() {
    const p = this.pos;
    p.x = clamp(p.x, -WORLD_HARD, WORLD_HARD);
    p.z = clamp(p.z, -WORLD_HARD, WORLD_HARD);
    if (p.y > CEILING_HARD) { p.y = CEILING_HARD; this.vy = Math.min(this.vy, 0); }
  }
}
