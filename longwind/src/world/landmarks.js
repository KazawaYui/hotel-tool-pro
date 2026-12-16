// Named places for the HUD's "next landmark" (and later the map/missions).
// Positions come from constants.js so they match the world.
import { AIRPORTS, GATE, LAKE, CLOUD_PEAKS } from './constants.js';

// Compass bearing in degrees, clockwise from north (-Z), 0..360.
export function bearingDeg(dx, dz) {
  const b = (Math.atan2(dx, -dz) * 180) / Math.PI;
  return (b + 360) % 360;
}

// Signed smallest difference a − b in degrees, −180..180.
export function deltaDeg(a, b) {
  return ((((a - b) % 360) + 540) % 360) - 180;
}

const tallestPeak = CLOUD_PEAKS.reduce((a, b) => (b.h > a.h ? b : a));

// r: closer than this counts as "there" (an airfield is ~1.5 km across)
export const LANDMARKS = [
  ...AIRPORTS.map((ap) => ({ id: `airport-${ap.id}`, key: 'lm.airport', region: ap.id, x: ap.x, z: ap.z, r: 900 })),
  { id: 'gate', key: 'gate', x: GATE.x, z: GATE.z, r: 350 },
  { id: 'lake', key: 'lm.lake', x: LAKE.x, z: LAKE.z, r: LAKE.radius * 0.6 },
  { id: 'peak', key: 'lm.peak', x: tallestPeak.x, z: tallestPeak.z, r: 700 },
];

const ARRIVED = 350; // default arrival radius

function score(lm, x, z, hdg) {
  const dx = lm.x - x, dz = lm.z - z;
  const d = Math.hypot(dx, dz);
  if (d < (lm.r ?? ARRIVED)) return null;
  const bearing = bearingDeg(dx, dz);
  const off = Math.abs(deltaDeg(bearing, hdg));
  // places ahead win; one straight behind counts as 4x as far
  return { lm, d, bearing, score: d * (1 + off / 60) };
}

// The landmark the player is most likely heading for. `current` (an id)
// is kept unless another one is clearly better, so the HUD does not flicker.
export function pickNextLandmark(x, z, hdg, current = null, list = LANDMARKS) {
  let best = null, cur = null;
  for (const lm of list) {
    const s = score(lm, x, z, hdg);
    if (!s) continue;
    if (lm.id === current) cur = s;
    if (!best || s.score < best.score) best = s;
  }
  if (cur && best && best !== cur && best.score > cur.score * 0.8) return cur;
  return best;
}
