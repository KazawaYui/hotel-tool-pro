import { describe, it, expect } from 'vitest';
import { ColliderSet } from '../src/world/colliders.js';

describe('ColliderSet', () => {
  it('pushes a sphere out of a cylinder sideways', () => {
    const cs = new ColliderSet();
    cs.addCylinder({ x: 0, z: 0, r: 50, yMin: 0, yMax: 500 });
    const p = { x: 45, y: 200, z: 0 };
    const r = cs.resolveSphere(p, 10);
    expect(r.hit).toBe(true);
    expect(p.x).toBeCloseTo(60, 5);
    expect(r.nx).toBeCloseTo(1, 5);
  });

  it('lands a sphere on top of a cylinder', () => {
    const cs = new ColliderSet();
    cs.addCylinder({ x: 0, z: 0, r: 50, yMin: 0, yMax: 500 });
    const p = { x: 5, y: 505, z: 5 };
    const r = cs.resolveSphere(p, 8);
    expect(r.ny).toBe(1);
    expect(p.y).toBeCloseTo(508, 5);
    expect(cs.groundAt(5, 5, 520)).toBe(500);
    expect(cs.groundAt(5, 5, 300)).toBe(-Infinity); // underneath the top
  });

  it('handles yawed boxes', () => {
    const cs = new ColliderSet();
    cs.addBox({ x: 100, z: 100, hx: 10, hz: 40, yaw: Math.PI / 2, yMin: 0, yMax: 50 });
    // rotated 90°: long axis now along world X
    const fp = ColliderSet.footprint(cs.list[0], 135, 100, {});
    expect(fp.d).toBeLessThan(0);
    const fp2 = ColliderSet.footprint(cs.list[0], 100, 125, {});
    expect(fp2.d).toBeCloseTo(15, 5);
  });

  it('ignores spheres that miss vertically', () => {
    const cs = new ColliderSet();
    cs.addCylinder({ x: 0, z: 0, r: 50, yMin: 100, yMax: 200 });
    const p = { x: 0, y: 50, z: 0 };
    expect(cs.resolveSphere(p, 10).hit).toBe(false);
  });

  it('finds colliders across grid cells', () => {
    const cs = new ColliderSet(100);
    cs.addCylinder({ x: 250, z: 250, r: 120, yMin: 0, yMax: 10 });
    expect(cs.near(140, 250).length).toBe(1);
    expect(cs.near(360, 360).length).toBe(1);
  });
});
