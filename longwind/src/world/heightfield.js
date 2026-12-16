// Pure, deterministic terrain height function. Imported by the heightmap
// workers and by the main thread (collisions, object placement).
import { createNoise2D, makeFbm, makeRidged } from '../core/noise.js';
import { smoothstep, clamp } from '../core/math.js';
import { WORLD, AIRPORTS, GATE, LAKE, CLOUD_PEAKS } from './constants.js';

export function airportSDF(ap, x, z) {
  const dx = x - ap.x, dz = z - ap.z;
  const u = dx * ap.dirX + dz * ap.dirZ;
  const v = dx * ap.rightX + dz * ap.rightZ;
  const qu = Math.abs(u) - ap.halfU;
  const qv = Math.max(ap.vMin - v, v - ap.vMax);
  const outside = Math.hypot(Math.max(qu, 0), Math.max(qv, 0));
  return outside > 0 ? outside : Math.max(qu, qv);
}

export function nearestAirportDistance(x, z) {
  let d = Infinity;
  for (const ap of AIRPORTS) d = Math.min(d, airportSDF(ap, x, z));
  return d;
}

export function createHeightfield(seed = WORLD.seed) {
  const nA = createNoise2D(seed);
  const nB = createNoise2D(seed + 101);
  const nC = createNoise2D(seed + 202);
  const nD = createNoise2D(seed + 303);
  const fbmA = makeFbm(nA), fbmB = makeFbm(nB), fbmC = makeFbm(nC);
  const ridgedA = makeRidged(nA), ridgedC = makeRidged(nC);

  const tmpW = [0, 0, 0, 0];

  // Region blend weights: NW snow, NE cloud, SE thunder, SW green.
  function regionWeights(x, z, out = tmpW) {
    const wx = nD(x * 0.00022, z * 0.00022) * 950;
    const wz = nD(x * 0.00022 + 31.7, z * 0.00022 - 12.3) * 950;
    const sx = smoothstep(-1100, 1100, x + wx);
    const sz = smoothstep(-1100, 1100, z + wz);
    out[0] = (1 - sx) * (1 - sz);
    out[1] = sx * (1 - sz);
    out[2] = sx * sz;
    out[3] = (1 - sx) * sz;
    return out;
  }

  // Tuyết Lĩnh – snowy plateau, mountain walls toward the NW rim.
  function heightSnow(x, z) {
    const base = 170 + 150 * fbmB(x / 2600, z / 2600, 4);
    const rim = smoothstep(4200, 8200, Math.max(-x, -z));
    const r = ridgedA(x / 1700, z / 1700, 5);
    return base + r * r * (260 + 1150 * rim) + 40 * fbmC(x / 300, z / 300, 3);
  }

  // Vân Châu – low islands under the cloud sea, peaks piercing it.
  function heightCloud(x, z) {
    let h = -30 + 90 * fbmA(x / 1600, z / 1600, 5) + 80 * Math.max(0, fbmB(x / 650, z / 650, 3));
    for (const p of CLOUD_PEAKS) {
      const dx = x - p.x, dz = z - p.z;
      const d2 = (dx * dx + dz * dz) / (p.r * p.r);
      if (d2 < 9) {
        const crag = 0.72 + 0.28 * ridgedC(x / 420, z / 420, 4);
        h += p.h * Math.exp(-d2 * 2.4) * crag;
      }
    }
    return h;
  }

  // Lôi Trì – dark jagged hills around a storm lake.
  function heightThunder(x, z) {
    const r = ridgedC(x / 950, z / 950, 4);
    const hills = 75 + 230 * fbmC(x / 1400, z / 1400, 5) + 260 * r * r * r;
    const dx = x - LAKE.x, dz = z - LAKE.z;
    const d = Math.hypot(dx, dz) + nB(x / 900, z / 900) * 380;
    const lake = smoothstep(LAKE.radius, LAKE.radius - 900, d);
    let h = hills + (LAKE.floor + 8 * fbmA(x / 500, z / 500, 2) - hills) * lake;
    for (const s of LAKE.spires) {
      const sx = x - s.x, sz = z - s.z;
      const d2 = (sx * sx + sz * sz) / (s.r * s.r);
      if (d2 < 6) h += (s.h - LAKE.floor) * Math.exp(-d2 * 1.6) * (0.85 + 0.15 * nA(x / 40, z / 40));
    }
    return h;
  }

  // Thanh Nhai – terraced green cliffs + the ridge carrying the stone gate.
  function heightGreen(x, z) {
    const base = 215 + 320 * fbmB(x / 2400 + 5.1, z / 2400, 5) + 60 * fbmA(x / 600, z / 600, 3);
    const step = 62;
    const t = base / step;
    const f = t - Math.floor(t);
    const terr = (Math.floor(t) + smoothstep(0.3, 0.7, f)) * step;
    let h = base + (terr - base) * 0.8;
    const gx = x - GATE.x, gz = z - GATE.z;
    const across = gx * GATE.axisX + gz * GATE.axisZ;
    const along = gx * GATE.ridgeX + gz * GATE.ridgeZ;
    const ridge = Math.exp(-((across / GATE.ridgeWidth) ** 2)) *
      smoothstep(GATE.ridgeLength, GATE.ridgeLength * 0.35, Math.abs(along));
    h += GATE.ridgeHeight * ridge;
    return h;
  }

  const fns = [heightSnow, heightCloud, heightThunder, heightGreen];
  const w = [0, 0, 0, 0];

  function rawHeight(x, z) {
    regionWeights(x, z, w);
    let h = 0;
    for (let i = 0; i < 4; i++) if (w[i] > 1e-3) h += w[i] * fns[i](x, z);
    // Coastline: the world rim sinks into the ocean.
    const rim = Math.max(Math.abs(x), Math.abs(z)) + nC(x / 1300, z / 1300) * 450;
    const land = 1 - smoothstep(8300, 9700, rim);
    return -70 + (h + 70) * land;
  }

  function height(x, z) {
    let h = rawHeight(x, z);
    for (const ap of AIRPORTS) {
      const d = airportSDF(ap, x, z);
      if (d < ap.blend) {
        const m = 1 - smoothstep(0, ap.blend, Math.max(d, 0));
        h += (ap.elev - h) * m;
      }
    }
    return h;
  }

  // Base forest density (0..1) before slope filtering.
  function forestBase(x, z, h) {
    if (h < 3) return 0;
    if (nearestAirportDistance(x, z) < 90) return 0;
    if (Math.hypot(x - GATE.x, z - GATE.z) < 260) return 0;
    regionWeights(x, z, w);
    const fn = nA(x / 900 + 40, z / 900) * 0.6 + nB(x / 260 + 17, z / 260 - 9) * 0.4;
    let f = 0;
    f += w[3] * smoothstep(-0.4, 0.1, fn);
    f += w[0] * 0.5 * smoothstep(-0.05, 0.4, fn) * (h < 800 ? 1 : 0);
    f += w[1] * 0.6 * smoothstep(-0.15, 0.35, fn) * (h < 470 ? 1 : 0);
    f += w[2] * 0.35 * smoothstep(0.05, 0.45, fn);
    return clamp(f, 0, 1);
  }

  return { height, rawHeight, regionWeights, forestBase };
}
