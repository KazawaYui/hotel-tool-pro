// Per-form flight parameters. Speeds in m/s, rates in rad/s, accelerations
// in m/s². The arcade model is described in FlightModel.js.

export const MODES = ['fighter', 'hybrid', 'mech'];

export const MODE_PARAMS = {
  // Fast jet: needs airspeed to fly, banks hard, stalls when slow.
  fighter: {
    vmax: 300, vab: 470, thrust: 26, stall: 55, rotate: 68,
    pitchRate: 1.15, maxPitch: 1.4, maxBank: 1.25, bankRate: 3.4,
    turnRate: 0, climbRate: 16, gravity: 0.6, linearDamp: 0,
    hover: 0, radius: 7, cruise: 250, landSink: 12, landSpeed: 140,
    groundOffset: 1.6,
  },
  // Half-transformed: slower, very stable, can hover and land vertically.
  hybrid: {
    vmax: 165, vab: 245, thrust: 18, stall: 0, rotate: 0,
    pitchRate: 0.9, maxPitch: 0.9, maxBank: 0.75, bankRate: 2.8,
    turnRate: 1.0, climbRate: 26, gravity: 0.3, linearDamp: 0.55,
    hover: 1, radius: 5.5, cruise: 140, landSink: 30, landSpeed: 90,
    groundOffset: 3.2,
  },
  // Humanoid: slowest, hovers, turns in place.
  mech: {
    vmax: 95, vab: 150, thrust: 14, stall: 0, rotate: 0,
    pitchRate: 0.7, maxPitch: 0.6, maxBank: 0.45, bankRate: 2.6,
    turnRate: 1.4, climbRate: 22, gravity: 0, linearDamp: 0.9,
    hover: 1, radius: 5.5, cruise: 80, landSink: 26, landSpeed: 60,
    groundOffset: 5.4,
  },
};

const KEYS = Object.keys(MODE_PARAMS.fighter);

// Blend two parameter sets (used while transforming).
export function blendParams(a, b, t, out = {}) {
  for (const k of KEYS) out[k] = a[k] + (b[k] - a[k]) * t;
  return out;
}

export function nextMode(mode) {
  return MODES[(MODES.indexOf(mode) + 1) % MODES.length];
}

// Fighter turn rate falls off with speed; hover forms turn at a fixed rate.
export function turnRateFor(p, speed) {
  const jet = 0.9 / (1 + (speed / 220) ** 2) + 0.2;
  return jet * (1 - p.hover) + p.turnRate * p.hover;
}
