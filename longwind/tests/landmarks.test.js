import { describe, it, expect } from 'vitest';
import { LANDMARKS, pickNextLandmark, bearingDeg, deltaDeg } from '../src/world/landmarks.js';
import { AIRPORTS, GATE } from '../src/world/constants.js';

describe('Landmarks', () => {
  it('bearings are clockwise from north (-Z)', () => {
    expect(bearingDeg(0, -1)).toBeCloseTo(0, 6);
    expect(bearingDeg(1, 0)).toBeCloseTo(90, 6);
    expect(bearingDeg(0, 1)).toBeCloseTo(180, 6);
    expect(bearingDeg(-1, 0)).toBeCloseTo(270, 6);
    expect(deltaDeg(10, 350)).toBeCloseTo(20, 6);
    expect(deltaDeg(350, 10)).toBeCloseTo(-20, 6);
  });

  it('every landmark is inside the world and ids are unique', () => {
    expect(new Set(LANDMARKS.map((l) => l.id)).size).toBe(LANDMARKS.length);
    for (const l of LANDMARKS) {
      expect(Math.abs(l.x)).toBeLessThan(10000);
      expect(Math.abs(l.z)).toBeLessThan(10000);
    }
  });

  it('from the Thanh Nhai runway facing the stone gate, the gate is next', () => {
    const ap = AIRPORTS[3];
    const hdg = bearingDeg(GATE.x - ap.x, GATE.z - ap.z);
    expect(pickNextLandmark(ap.x, ap.z, hdg).lm.id).toBe('gate');
  });

  it('never shows the airfield you are standing on, from either runway end', () => {
    for (const ap of AIRPORTS) {
      for (const u of [-530, 530]) {
        const x = ap.x + ap.dirX * u, z = ap.z + ap.dirZ * u;
        for (let hdg = 0; hdg < 360; hdg += 45) expect(pickNextLandmark(x, z, hdg).lm.id).not.toBe(`airport-${ap.id}`);
      }
    }
  });

  it('prefers a place ahead over a nearer one behind', () => {
    const list = [{ id: 'behind', x: 0, z: 1000 }, { id: 'ahead', x: 0, z: -2500 }];
    expect(pickNextLandmark(0, 0, 0, null, list).lm.id).toBe('ahead');
    expect(pickNextLandmark(0, 0, 180, null, list).lm.id).toBe('behind');
  });

  it('skips a place already reached and keeps the current pick unless clearly worse', () => {
    const list = [{ id: 'a', x: 0, z: -100 }, { id: 'b', x: 0, z: -3000 }, { id: 'c', x: 300, z: -2900 }];
    expect(pickNextLandmark(0, 0, 0, null, list).lm.id).toBe('b');
    // c is a little worse than b: staying on c
    expect(pickNextLandmark(0, 0, 0, 'c', list).lm.id).toBe('c');
  });
});
