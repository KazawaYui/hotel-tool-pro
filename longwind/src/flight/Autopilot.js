// Autopilot: cruise (G) and automatic landing (F).
//
// Cruise holds heading, altitude and speed, climbing over terrain ahead.
// A/D still turn (the new heading is held), Space/Z change the held altitude,
// W/S (or the touch throttle slider) the held speed; pitching cancels it.
//
// Auto-land flies to the nearest airport. The fighter makes a runway
// approach (fix 2.6 km out, 4° glide slope, flare, roll-out with brakes);
// the hover forms fly to the round pad and descend vertically. Any manual
// stick, throttle or lift input cancels it.
import { AIRPORTS, airportToWorld } from '../world/constants.js';
import { clamp, wrapAngle, headingOf } from '../core/math.js';
import { GROUND_PAD } from './FlightModel.js';

const GLIDE = Math.tan((4 * Math.PI) / 180);
const FINAL_LEN = 2600;
const TOUCHDOWN_IN = 250; // metres past the threshold

export function nearestAirport(x, z) {
  let best = AIRPORTS[0], bd = Infinity;
  for (const ap of AIRPORTS) {
    const d = Math.hypot(ap.x - x, ap.z - z);
    if (d < bd) { bd = d; best = ap; }
  }
  return best;
}

export class Autopilot {
  constructor(world, events) {
    this.world = world;
    this.events = events;
    this.mode = null;
    this.phase = '';
    this.airport = null;
  }

  get active() { return !!this.mode; }

  toggleCruise(f) {
    if (this.mode === 'cruise') this.disengage(f, 'off');
    else this.engageCruise(f);
  }

  toggleLand(f) {
    if (this.mode === 'autoland') this.disengage(f, 'off');
    else this.engageLand(f);
  }

  engageCruise(f) {
    if (f.onGround) { this.events?.emit('autopilot', { mode: null, reason: 'ground' }); return false; }
    this.mode = 'cruise';
    this.phase = '';
    this.heading = f.heading;
    this.altitude = Math.max(f.pos.y, this._minAlt(f, 150));
    this.speed = clamp(Math.max(f.speed, f.params.cruise), 30, f.params.vmax * 0.95);
    this._form = f.mode;
    f.apMode = 'cruise';
    this.events?.emit('autopilot', { mode: 'cruise' });
    return true;
  }

  engageLand(f) {
    if (f.onGround && f.speed < 3) { this.events?.emit('autopilot', { mode: null, reason: 'alreadyLanded' }); return false; }
    this.mode = 'autoland';
    this.airport = nearestAirport(f.pos.x, f.pos.z);
    this._plan(f);
    f.apMode = 'autoland';
    this.events?.emit('autopilot', { mode: 'autoland', airport: this.airport.id });
    return true;
  }

  disengage(f, reason) {
    if (!this.mode) return;
    this.mode = null;
    this.phase = '';
    f.apMode = null;
    this.events?.emit('autopilot', { mode: null, reason });
  }

  _plan(f) {
    this._form = f.mode;
    this.vertical = f.params.hover > 0.5 || f.transforming && f.morph.to !== 'fighter';
    if (this.vertical) { this.phase = 'approach'; return; }
    const ap = this.airport;
    const L = ap.runwayLength;
    const options = [1, -1].map((sgn) => {
      const dx = ap.dirX * sgn, dz = ap.dirZ * sgn;
      const [tx, tz] = airportToWorld(ap, -sgn * (L / 2 - TOUCHDOWN_IN), 0);
      const fafX = tx - dx * FINAL_LEN, fafZ = tz - dz * FINAL_LEN;
      const hdg = headingOf(dx, dz);
      const dist = Math.hypot(fafX - f.pos.x, fafZ - f.pos.z);
      const score = dist + Math.abs(wrapAngle(hdg - f.heading)) * 600;
      return { dx, dz, tx, tz, fafX, fafZ, hdg, score };
    });
    this.rw = options[0].score <= options[1].score ? options[0] : options[1];
    this.phase = f.onGround ? 'rollout' : 'approach';
  }

  // Modifies `input` in place.
  update(dt, f, input) {
    if (!this.mode) return input;
    const manualStick = Math.abs(input.pitch) > 0.35;
    if (this.mode === 'autoland') {
      if (manualStick || Math.abs(input.bank) > 0.2 || input.throttle !== 0 || input.manualThrottle || input.vertical !== 0) {
        this.disengage(f, 'manual');
        return input;
      }
      if (f.mode !== this._form && !f.transforming) this._plan(f);
      if (this.vertical) this._pad(dt, f, input);
      else this._runway(dt, f, input);
    } else {
      if (manualStick || f.onGround) { this.disengage(f, manualStick ? 'manual' : 'ground'); return input; }
      this._cruise(dt, f, input);
    }
    return input;
  }

  _cruise(dt, f, input) {
    const p = f.params;
    if (f.mode !== this._form) { this._form = f.mode; this.speed = p.cruise; }
    if (Math.abs(input.bank) > 0.15) this.heading = f.heading; // steer, then hold
    else input.bank = this._bankFor(f, this.heading);
    this.altitude = clamp(this.altitude + input.vertical * p.climbRate * dt, 60, 5200);
    this.speed = clamp(this.speed + input.throttle * 40 * dt, 30, p.vmax * 0.98);
    // touch slider: the steady speed for a throttle τ is about vmax·√τ
    if (input.manualThrottle && input.throttleTarget != null) {
      this.speed = clamp(p.vmax * Math.sqrt(clamp(input.throttleTarget, 0, 1)), 30, p.vmax * 0.98);
    }
    input.throttle = 0;
    input.vertical = 0;
    this._altHold(f, input, Math.max(this.altitude, this._minAlt(f, 150)));
    this._speedHold(f, input, this.speed);
  }

  _runway(dt, f, input) {
    const rw = this.rw, ap = this.airport, p = f.params;
    const base = ap.elev + p.groundOffset + GROUND_PAD;
    const relX = f.pos.x - rw.tx, relZ = f.pos.z - rw.tz;
    const s = relX * rw.dx + relZ * rw.dz; // along track, negative before touchdown
    const e = relX * -rw.dz + relZ * rw.dx; // cross track, positive = right of centreline
    const h = f.pos.y - base;

    if (f.onGround) {
      this.phase = 'rollout';
      input.throttleTarget = 0;
      input.brake = true;
      input.bank = this._bankFor(f, rw.hdg);
      input.pitch = 0;
      if (f.speed < 1.5) this.disengage(f, 'landed');
      return;
    }
    let hdg, alt, spd, ff = 0;
    if (this.phase === 'approach' || this.phase === 'rollout') {
      this.phase = 'approach';
      const dFaf = Math.hypot(f.pos.x - rw.fafX, f.pos.z - rw.fafZ);
      hdg = headingOf(rw.fafX - f.pos.x, rw.fafZ - f.pos.z);
      alt = Math.max(base + FINAL_LEN * GLIDE + 20, this._minAlt(f, 150));
      spd = Math.min(p.cruise * 0.8, 180);
      const aligned = Math.abs(wrapAngle(f.heading - rw.hdg)) < 0.6;
      if (dFaf < 700 || (s < -1200 && s > -FINAL_LEN - 900 && Math.abs(e) < 300 && aligned)) this.phase = 'final';
    }
    if (this.phase === 'final') {
      hdg = rw.hdg + clamp(e * 0.004, -1, 1);
      // terrain margin shrinks to nothing over the runway itself
      alt = Math.max(base + Math.max(0, -s) * GLIDE, this._minAlt(f, 40 * clamp(-s / 2000, 0, 1), 900));
      ff = -f.speed * GLIDE;
      spd = 95;
      if (h < 12 && s > -500) this.phase = 'flare';
      if (s > 400 || Math.abs(e) > 700 || (s > -250 && h > 60)) return this._goAround(f, input);
    }
    if (this.phase === 'flare') {
      input.bank = this._bankFor(f, rw.hdg + clamp(e * 0.004, -0.3, 0.3));
      // nose slightly up, lift jets set for a ~1.8 m/s sink
      input.pitchTarget = 0.03;
      input.throttleTarget = 0.05;
      input.vertical = clamp((-1.8 - f.speed * Math.sin(f.pitch)) / p.climbRate, -1, 0);
      if (s > 800) this._goAround(f, input);
      return;
    }
    input.bank = this._bankFor(f, hdg);
    this._altHold(f, input, alt, ff);
    this._speedHold(f, input, spd);
  }

  _goAround(f, input) {
    this._plan(f);
    this.events?.emit('autopilot', { mode: 'autoland', reason: 'goaround' });
    input.throttleTarget = 1;
    input.pitchTarget = 0.2;
    return input;
  }

  _pad(dt, f, input) {
    const ap = this.airport, p = f.params;
    const [px, pz] = ap.padWorld ?? [ap.x, ap.z];
    const padY = ap.elev + p.groundOffset + GROUND_PAD;
    const dx = px - f.pos.x, dz = pz - f.pos.z;
    const d = Math.hypot(dx, dz);
    if (f.onGround) {
      input.throttleTarget = 0;
      input.brake = true;
      if (f.speed < 1) this.disengage(f, 'landed');
      return;
    }
    if (this.phase !== 'descend') {
      this.phase = 'approach';
      const hdg = headingOf(dx, dz);
      input.bank = this._bankFor(f, hdg);
      const facing = Math.max(0, Math.cos(wrapAngle(hdg - f.heading)));
      // constant-deceleration profile toward the pad
      this._speedHold(f, input, Math.min(p.vmax * 0.9, Math.sqrt(5 * Math.max(d - 12, 0)) + 2) * facing);
      const cruiseAlt = Math.max(ap.elev + 140, this._minAlt(f, 100));
      this._altHold(f, input, d < 600 ? Math.max(ap.elev + 60, this._minAlt(f, 40, 300)) : cruiseAlt);
      if (d < 45 && f.speed < 16) this.phase = 'descend';
    } else {
      input.bank = 0;
      input.throttleTarget = 0;
      input.brake = f.speed > 2;
      input.pitchTarget = 0;
      const k = Math.min(0.8, 12 / Math.max(d, 1e-3)); // slide over the pad, at most 12 m/s
      input.drift = { x: dx * k, z: dz * k };
      input.vertical = f.pos.y - padY > 30 ? -1 : -0.3;
      if (d > 120) this.phase = 'approach';
    }
  }

  // Bank command (-1..1) that turns toward `hdg`.
  _bankFor(f, hdg) {
    return -clamp(wrapAngle(hdg - f.heading) * 2.2, -1, 1);
  }

  _altHold(f, input, alt, feedForward = 0) {
    const p = f.params;
    const climb = clamp((alt - f.pos.y) * 0.35 + feedForward, -35, 70);
    if (p.hover > 0.5) {
      input.pitchTarget = 0;
      input.vertical = clamp(climb / p.climbRate, -1, 1);
    } else {
      input.pitchTarget = Math.asin(clamp(climb / Math.max(f.speed, 30), -0.35, 0.42));
      input.vertical = 0;
    }
  }

  _speedHold(f, input, spd) {
    const p = f.params;
    input.throttleTarget = clamp((spd / p.vmax) ** 2 + (spd - f.speed) * 0.03, 0, 1);
    input.brake = f.speed > spd + 25;
  }

  // Highest ground-rooted obstacle ahead (+ clearance).
  _minAlt(f, clearance, reach = null) {
    // samples ~35 m apart so a single pillar is not missed
    const L = reach ?? Math.max(600, f.speed * 10);
    const n = Math.min(70, Math.ceil(L / 35));
    const fx = -Math.sin(f.heading), fz = -Math.cos(f.heading);
    let top = -Infinity;
    for (let i = 0; i <= n; i++) {
      const d = (L * i) / n;
      top = Math.max(top, this.world.obstacleHeight(f.pos.x + fx * d, f.pos.z + fz * d));
    }
    return top + clearance;
  }
}
