import { describe, it, expect } from 'vitest';
import { stickCurve, sliderValue } from '../src/ui/TouchControls.js';

describe('Touch controls', () => {
  it('stick curve has a dead zone, keeps the sign and reaches ±1', () => {
    expect(stickCurve(0)).toBe(0);
    expect(stickCurve(0.1)).toBe(0);
    expect(stickCurve(-0.1)).toBe(0);
    expect(stickCurve(1)).toBeCloseTo(1, 6);
    expect(stickCurve(-1)).toBeCloseTo(-1, 6);
    expect(stickCurve(2)).toBeCloseTo(1, 6);
    const half = stickCurve(0.5);
    expect(half).toBeGreaterThan(0.2);
    expect(half).toBeLessThan(0.5);
    let prev = 0;
    for (let v = 0.13; v <= 1; v += 0.05) {
      const c = stickCurve(v);
      expect(c).toBeGreaterThan(prev);
      prev = c;
    }
  });

  it('slider maps the top to full throttle and the bottom to zero', () => {
    expect(sliderValue(100, 100, 200)).toBe(1);
    expect(sliderValue(300, 100, 200)).toBe(0);
    expect(sliderValue(200, 100, 200)).toBeCloseTo(0.5, 6);
    expect(sliderValue(50, 100, 200)).toBe(1);
    expect(sliderValue(400, 100, 200)).toBe(0);
  });
});
