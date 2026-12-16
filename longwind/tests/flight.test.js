import { describe, it, expect } from 'vitest';
import { FlightModel, createInput, GROUND_PAD } from '../src/flight/FlightModel.js';
import { Autopilot } from '../src/flight/Autopilot.js';
import { MODE_PARAMS } from '../src/flight/modes.js';
import { AIRPORTS, airportToWorld } from '../src/world/constants.js';
import { Events } from '../src/core/events.js';
import { ColliderSet } from '../src/world/colliders.js';

const DT = 1 / 60;
const GREEN = AIRPORTS[3];

function flatWorld(h) {
  return {
    groundAt: () => h,
    heightAt: () => h,
    normalAt: (x, z, o) => o.set(0, 1, 0),
    resolveCollision: () => ({ hit: false, nx: 0, ny: 0, nz: 0 }),
    obstacleHeight: () => h,
  };
}

function setup(h = GREEN.elev) {
  const events = new Events();
  const log = [];
  for (const k of ['landed', 'takeoff', 'impact', 'transform']) events.on(k, (d) => log.push([k, d]));
  const f = new FlightModel(flatWorld(h), events);
  return { f, events, log };
}

function run(f, seconds, fill, ap = null) {
  const input = createInput();
  for (let i = 0; i < seconds / DT; i++) {
    Object.assign(input, createInput());
    fill?.(input, i * DT);
    ap?.update(DT, f, input);
    f.update(DT, input);
  }
}

describe('FlightModel', () => {
  it('fighter takes off from the runway with full throttle', () => {
    const { f, log } = setup();
    const [x, z] = airportToWorld(GREEN, -GREEN.runwayLength / 2 + 60, 0);
    f.spawn({ x, z, heading: -GREEN.yaw, mode: 'fighter', landed: true });
    const start = f.pos.clone();
    let rollDist = null;
    run(f, 25, (inp) => {
      inp.throttle = 1;
      if (!f.onGround && rollDist == null) rollDist = Math.hypot(f.pos.x - start.x, f.pos.z - start.z);
    });
    expect(log.some(([k]) => k === 'takeoff')).toBe(true);
    expect(rollDist).toBeLessThan(GREEN.runwayLength - 60);
    expect(f.onGround).toBe(false);
    expect(f.pos.y).toBeGreaterThan(GREEN.elev + 40);
  });

  it('reaches roughly vmax in level flight and afterburner adds speed', () => {
    const { f } = setup(0);
    f.spawn({ x: 0, z: 0, y: 1500, landed: false, speed: 200, mode: 'fighter' });
    run(f, 60, (inp) => { inp.throttleTarget = 1; inp.pitchTarget = 0; });
    expect(f.speed).toBeGreaterThan(MODE_PARAMS.fighter.vmax * 0.97);
    expect(f.speed).toBeLessThan(MODE_PARAMS.fighter.vmax * 1.02);
    const v0 = f.speed;
    run(f, 4, (inp) => { inp.throttleTarget = 1; inp.pitchTarget = 0; inp.ab = true; });
    expect(f.speed).toBeGreaterThan(v0 + 30);
    expect(f.energy).toBeLessThan(0.4);
  });

  it('a slow fighter sinks (stall) but never goes through the ground', () => {
    const { f, log } = setup(100);
    f.spawn({ x: 0, z: 0, y: 400, landed: false, speed: 15, mode: 'fighter' });
    let minClear = Infinity;
    run(f, 30, () => { minClear = Math.min(minClear, f.pos.y - f.groundOffset - 100); });
    expect(minClear).toBeGreaterThan(-0.01);
    expect(log.some(([k]) => k === 'impact' || k === 'landed')).toBe(true);
  });

  it('bounces off the ground in a steep dive and loses speed', () => {
    const { f, log } = setup(0);
    f.spawn({ x: 0, z: 0, y: 300, landed: false, speed: 250, mode: 'fighter' });
    f.pitch = -0.8;
    let minClear = Infinity;
    run(f, 6, (inp) => { inp.throttleTarget = 1; inp.pitchTarget = -0.8; minClear = Math.min(minClear, f.pos.y - f.groundOffset); });
    expect(minClear).toBeGreaterThan(-0.01);
    expect(log.some(([k]) => k === 'impact')).toBe(true);
  });

  it('lands when touching down gently', () => {
    const { f, log } = setup(0);
    f.spawn({ x: 0, z: 0, y: 8, landed: false, speed: 80, mode: 'fighter' });
    f.pitch = 0.03;
    run(f, 8, (inp) => { inp.throttleTarget = f.onGround ? 0 : 0.2; inp.pitchTarget = 0.03; inp.vertical = f.onGround ? 0 : -0.3; });
    expect(log.some(([k]) => k === 'landed')).toBe(true);
    expect(f.onGround).toBe(true);
    expect(f.pos.y).toBeCloseTo(f.groundOffset, 3);
  });

  it('hover forms hold altitude and stop with zero throttle', () => {
    for (const mode of ['hybrid', 'mech']) {
      const { f } = setup(0);
      f.spawn({ x: 0, z: 0, y: 500, landed: false, speed: 60, mode });
      const y0 = f.pos.y;
      run(f, 15);
      expect(Math.abs(f.pos.y - y0)).toBeLessThan(2);
      expect(f.speed).toBeLessThan(3);
      expect(f.status).toBe('hover');
    }
  });

  it('hover forms lift off vertically and land when descending with Z', () => {
    const { f, log } = setup(0);
    f.spawn({ x: 0, z: 0, mode: 'mech', landed: true });
    run(f, 3, (inp) => { inp.vertical = 1; });
    expect(f.onGround).toBe(false);
    expect(f.pos.y).toBeGreaterThan(30);
    run(f, 8, (inp) => { inp.vertical = -1; });
    expect(f.onGround).toBe(true);
    expect(log.some(([k]) => k === 'landed')).toBe(true);
    expect(log.some(([k]) => k === 'impact')).toBe(false);
  });

  it('banking right turns right', () => {
    const { f } = setup(0);
    f.spawn({ x: 0, z: 0, y: 1000, landed: false, speed: 200, mode: 'fighter' });
    run(f, 2, (inp) => { inp.throttleTarget = 0.5; inp.bank = 1; inp.pitchTarget = 0; });
    expect(f.bank).toBeLessThan(-0.5); // right wing down
    expect(f.heading).toBeLessThan(-0.3); // heading decreases = turning toward +X
  });

  it('dodge roll moves sideways and completes a full roll', () => {
    const { f } = setup(0);
    f.spawn({ x: 0, z: 0, y: 1000, landed: false, speed: 200, mode: 'fighter' });
    run(f, 0.1, (inp) => { inp.throttleTarget = 0.44; inp.pitchTarget = 0; });
    const x0 = f.pos.x;
    run(f, 1.5, (inp, t) => { inp.throttleTarget = 0.44; inp.pitchTarget = 0; if (t === 0) inp.roll = 1; });
    expect(f.pos.x - x0).toBeGreaterThan(15); // heading 0 → right is +X
    expect(f.roll).toBe(0);
    expect(f.rollT).toBe(1);
  });

  it('transforms through all three forms in order', () => {
    const { f, log } = setup(0);
    f.spawn({ x: 0, z: 0, y: 800, landed: false, speed: 100, mode: 'fighter' });
    const seen = [];
    for (let i = 0; i < 3; i++) {
      run(f, 1.3, (inp, t) => { inp.transform = t === 0; });
      seen.push(f.mode);
    }
    expect(seen).toEqual(['hybrid', 'mech', 'fighter']);
    expect(log.filter(([k]) => k === 'transform').length).toBe(3);
    expect(f.params.vmax).toBe(MODE_PARAMS.fighter.vmax);
  });

  it('keeps the hull on the ground while transforming on the runway', () => {
    const { f } = setup(50);
    f.setGroundOffsets({ fighter: 1.5, hybrid: 3.2, mech: 5.4 });
    f.spawn({ x: 0, z: 0, mode: 'fighter', landed: true });
    run(f, 1.3, (inp, t) => { inp.transform = t === 0; });
    expect(f.onGround).toBe(true);
    expect(f.pos.y).toBeCloseTo(50 + 3.2 + GROUND_PAD, 3);
  });
});

describe('Autopilot', () => {
  it('cruise holds altitude and heading', () => {
    const { f, events } = setup(0);
    const ap = new Autopilot(flatWorld(0), events);
    f.spawn({ x: 0, z: 0, y: 1200, landed: false, speed: 220, mode: 'fighter', throttle: 0.6 });
    f.heading = 0.7;
    ap.engageCruise(f);
    let maxErr = 0;
    run(f, 40, (inp, t) => { if (t > 5) maxErr = Math.max(maxErr, Math.abs(f.pos.y - 1200)); }, ap);
    expect(ap.mode).toBe('cruise');
    expect(maxErr).toBeLessThan(25);
    expect(Math.abs(f.heading - 0.7)).toBeLessThan(0.05);
    expect(Math.abs(f.speed - 250)).toBeLessThan(15);
  });

  it('fighter auto-lands on the nearest runway', () => {
    const { f, events, log } = setup(GREEN.elev);
    const ap = new Autopilot(flatWorld(GREEN.elev), events);
    for (const [ox, oz, hdg] of [[3000, 2000, 2.5], [-3000, -3500, 0], [500, 500, -1.2], [-1500, 2500, 1.6]]) {
      f.spawn({ x: GREEN.x + ox, z: GREEN.z + oz, y: GREEN.elev + 700, landed: false, speed: 200, mode: 'fighter', throttle: 0.5 });
      f.heading = hdg;
      ap.engageLand(f);
      let t = 0;
      while (ap.active && t < 300) { run(f, 1, null, ap); t += 1; }
      expect(ap.active).toBe(false);
      expect(f.onGround).toBe(true);
      expect(f.speed).toBeLessThan(2);
      // on the runway: local u within the strip, v near the centreline
      const dx = f.pos.x - GREEN.x, dz = f.pos.z - GREEN.z;
      const u = dx * GREEN.dirX + dz * GREEN.dirZ;
      const v = dx * GREEN.rightX + dz * GREEN.rightZ;
      expect(Math.abs(u)).toBeLessThan(GREEN.runwayLength / 2);
      expect(Math.abs(v)).toBeLessThan(GREEN.runwayWidth / 2);
    }
    expect(log.filter(([k, d]) => k === 'impact').length).toBe(0);
  });

  it('hover forms auto-land on the pad', () => {
    for (const mode of ['hybrid', 'mech']) {
      const { f, events, log } = setup(GREEN.elev);
      const ap = new Autopilot(flatWorld(GREEN.elev), events);
      GREEN.padWorld = airportToWorld(GREEN, GREEN.pad.u, GREEN.pad.v);
      f.spawn({ x: GREEN.x + 3000, z: GREEN.z - 2000, y: GREEN.elev + 400, landed: false, speed: 80, mode });
      ap.engageLand(f);
      let t = 0;
      while (ap.active && t < 200) { run(f, 1, null, ap); t += 1; }
      expect(ap.active).toBe(false);
      expect(f.onGround).toBe(true);
      const [px, pz] = GREEN.padWorld;
      expect(Math.hypot(f.pos.x - px, f.pos.z - pz)).toBeLessThan(GREEN.pad.r * 0.5);
      expect(log.filter(([k]) => k === 'impact').length).toBe(0);
    }
  });

  it('manual input cancels auto-land', () => {
    const { f, events } = setup(0);
    const ap = new Autopilot(flatWorld(0), events);
    f.spawn({ x: 0, z: 0, y: 800, landed: false, speed: 200, mode: 'fighter' });
    ap.engageLand(f);
    run(f, 0.5, (inp) => { inp.bank = 1; }, ap);
    expect(ap.active).toBe(false);
    expect(f.apMode).toBe(null);
  });

  it('moving the touch throttle slider cancels auto-land', () => {
    const { f, events } = setup(0);
    const reasons = [];
    events.on('autopilot', (d) => reasons.push(d.reason));
    const ap = new Autopilot(flatWorld(0), events);
    f.spawn({ x: 0, z: 0, y: 800, landed: false, speed: 200, mode: 'fighter' });
    ap.engageLand(f);
    run(f, 0.2, (inp) => { inp.throttleTarget = 0.8; inp.manualThrottle = true; }, ap);
    expect(ap.active).toBe(false);
    expect(reasons).toContain('manual');
  });

  it('the touch throttle slider sets the cruise speed', () => {
    const { f, events } = setup(0);
    const ap = new Autopilot(flatWorld(0), events);
    f.spawn({ x: 0, z: 0, y: 1200, landed: false, speed: 220, mode: 'fighter', throttle: 0.6 });
    ap.engageCruise(f);
    // slider at 36 % -> steady speed vmax * sqrt(0.36) = 180 m/s
    run(f, 0.5, (inp) => { inp.throttleTarget = 0.36; inp.manualThrottle = true; }, ap);
    run(f, 40, null, ap);
    expect(ap.mode).toBe('cruise');
    expect(Math.abs(f.speed - 180)).toBeLessThan(15);
  });
});

describe('Obstacles', () => {
  function pillarWorld() {
    const cs = new ColliderSet(500);
    cs.addCylinder({ x: 0, z: -600, r: 40, yMin: -10, yMax: 400, tag: 'pillar' });
    return {
      cs,
      groundAt: (x, z, y) => Math.max(0, cs.groundAt(x, z, y)),
      heightAt: () => 0,
      normalAt: (x, z, o) => o.set(0, 1, 0),
      resolveCollision: (p, r) => cs.resolveSphere(p, r),
      obstacleHeight: (x, z) => Math.max(0, cs.rootedTopAt(x, z)),
    };
  }

  it('bounces off a pillar without passing through it, even at afterburner speed', () => {
    for (const speed of [120, 300, 470]) {
      const w = pillarWorld();
      const events = new Events();
      const hits = [];
      events.on('impact', (d) => hits.push(d));
      const f = new FlightModel(w, events);
      f.spawn({ x: 0, z: 0, y: 200, landed: false, speed, mode: 'fighter', throttle: 1 });
      let minD = Infinity;
      run(f, 4, (inp) => { inp.throttleTarget = 1; inp.pitchTarget = 0; inp.ab = speed > 300; minD = Math.min(minD, Math.hypot(f.pos.x, f.pos.z + 600)); });
      expect(hits.length).toBeGreaterThan(0);
      expect(hits[0].tag).toBe('pillar');
      expect(minD).toBeGreaterThan(40 + MODE_PARAMS.fighter.radius - 0.5);
    }
  });

  it('can land on top of a pillar', () => {
    const w = pillarWorld();
    const f = new FlightModel(w, new Events());
    f.spawn({ x: 0, z: -600, y: 460, landed: false, speed: 0, mode: 'mech' });
    run(f, 6, (inp) => { inp.vertical = -1; });
    expect(f.onGround).toBe(true);
    expect(f.pos.y).toBeCloseTo(400 + f.groundOffset, 3);
  });

  it('cruise climbs over a pillar ahead', () => {
    const w = pillarWorld();
    const events = new Events();
    const hits = [];
    events.on('impact', (d) => hits.push(d));
    const f = new FlightModel(w, events);
    const ap = new Autopilot(w, events);
    f.spawn({ x: 0, z: 2500, y: 200, landed: false, speed: 200, mode: 'fighter', throttle: 0.5 });
    ap.engageCruise(f);
    run(f, 25, null, ap);
    expect(hits.length).toBe(0);
    expect(f.pos.z).toBeLessThan(-1000);
  });
});
