import { describe, it, expect } from 'vitest';
import { createHeightfield, airportSDF } from '../src/world/heightfield.js';
import { AIRPORTS, GATE, LAKE, CLOUD_SEA, REGION, airportToWorld } from '../src/world/constants.js';

const hf = createHeightfield();

describe('heightfield', () => {
  it('is deterministic for the same seed', () => {
    const other = createHeightfield();
    for (const [x, z] of [[0, 0], [-4321, 1234], [7777, -8888]]) {
      expect(other.height(x, z)).toBe(hf.height(x, z));
    }
  });

  it('region weights are a partition of unity', () => {
    for (let i = 0; i < 200; i++) {
      const x = -9500 + ((i * 7919) % 19000), z = -9500 + ((i * 104729) % 19000);
      const w = hf.regionWeights(x, z, [0, 0, 0, 0]);
      expect(w.reduce((a, b) => a + b, 0)).toBeCloseTo(1, 6);
      w.forEach((v) => expect(v).toBeGreaterThanOrEqual(0));
    }
  });

  it('places every airport inside its own region', () => {
    for (const ap of AIRPORTS) {
      const w = hf.regionWeights(ap.x, ap.z, [0, 0, 0, 0]);
      expect(w[ap.region]).toBeGreaterThan(0.95);
    }
  });

  it('flattens the whole runway and pad to the airport elevation', () => {
    for (const ap of AIRPORTS) {
      for (let u = -ap.runwayLength / 2; u <= ap.runwayLength / 2; u += 100) {
        for (const v of [-ap.runwayWidth / 2, 0, ap.runwayWidth / 2]) {
          const [x, z] = airportToWorld(ap, u, v);
          expect(Math.abs(hf.height(x, z) - ap.elev)).toBeLessThan(0.01);
        }
      }
      const [px, pz] = airportToWorld(ap, ap.pad.u, ap.pad.v);
      expect(Math.abs(hf.height(px, pz) - ap.elev)).toBeLessThan(0.01);
      expect(airportSDF(ap, px, pz)).toBeLessThan(0);
    }
  });

  it('keeps the Thunder airfield dry and the lake under water', () => {
    expect(hf.height(AIRPORTS[REGION.THUNDER].x, AIRPORTS[REGION.THUNDER].z)).toBeGreaterThan(5);
    expect(hf.height(LAKE.x + 900, LAKE.z - 700)).toBeLessThan(-10);
  });

  it('raises the cloud airfield above the cloud sea', () => {
    expect(AIRPORTS[REGION.CLOUD].elev).toBeGreaterThan(CLOUD_SEA.y + CLOUD_SEA.thickness);
  });

  it('puts the stone gate on a ridge above its surroundings', () => {
    const top = hf.height(GATE.x, GATE.z);
    const side = hf.height(GATE.x + GATE.axisX * 1200, GATE.z + GATE.axisZ * 1200);
    expect(top - side).toBeGreaterThan(120);
  });

  it('sinks the world rim into the ocean', () => {
    expect(hf.height(9900, 0)).toBeLessThan(0);
    expect(hf.height(0, -9900)).toBeLessThan(0);
  });
});
